#!/usr/bin/env python3
# -*- coding: utf-8 -*-

# --- SELF-BOOTSTRAP: install missing deps, then re-exec ----------------------
import os, sys, subprocess, importlib, time
REQUIRED = {
    "requests": "requests>=2.31",
    "pandas": "pandas>=2.1",
    "openpyxl": "openpyxl>=3.1",
    "tqdm": "tqdm>=4.66",
    "bs4": "beautifulsoup4>=4.12",
}
def _have(mod):
    try: importlib.import_module(mod); return True
    except ImportError: return False
_missing_pkgs = [pkg for mod, pkg in REQUIRED.items() if not _have(mod)]
if _missing_pkgs and not os.environ.get("SELF_BOOTSTRAP_DONE"):
    try:
        import pip  # noqa: F401
    except Exception:
        try:
            import ensurepip
            ensurepip.bootstrap()
        except Exception:
            pass
    py = sys.executable
    try:
        subprocess.check_call([py, "-m", "pip", "install", *_missing_pkgs])
    except subprocess.CalledProcessError:
        subprocess.check_call([py, "-m", "pip", "install", "--user", *_missing_pkgs])
    os.environ["SELF_BOOTSTRAP_DONE"] = "1"
    time.sleep(0.5)
    os.execv(py, [py] + sys.argv)
# --- END SELF-BOOTSTRAP ------------------------------------------------------

import argparse
import re
import urllib.parse
import xml.etree.ElementTree as ET
from typing import Dict, Iterable, List, Optional, Tuple

import pandas as pd
import requests
from bs4 import BeautifulSoup
from tqdm import tqdm

NS = {"oai": "http://www.openarchives.org/OAI/2.0/"}

# ---------------- OAI: csak AZONOSÍTÓK felderítéséhez -----------------------

def list_identifiers(oai_url: str) -> Tuple[List[str], Optional[int]]:
    """OAI-PMH ListIdentifiers → numerikus eprint ID-k. Visszaadja (ids, total_est)."""
    sess = requests.Session()
    sess.headers.update({"User-Agent": "phd-rekordok/1.2"})
    params = {"verb": "ListIdentifiers", "metadataPrefix": "oai_dc"}
    token = None
    ids: List[str] = []
    total_est: Optional[int] = None

    while True:
        q = {"verb": "ListIdentifiers", "resumptionToken": token} if token else params
        r = sess.get(oai_url, params=q, timeout=60)
        if r.status_code == 503:
            # tiszteletben tartjuk a Retry-After-t
            try:
                import time as _t
                _t.sleep(int(r.headers.get("Retry-After", "5")))
            except Exception:
                pass
            r = sess.get(oai_url, params=q, timeout=60)
        r.raise_for_status()
        root = ET.fromstring(r.content)

        # completeListSize becslés
        tok_el = root.find(".//oai:resumptionToken", NS)
        if tok_el is not None and total_est is None:
            cls = tok_el.attrib.get("completeListSize")
            if cls and cls.isdigit():
                total_est = int(cls)

        for h in root.findall(".//oai:header", NS):
            status = h.attrib.get("status")
            if status == "deleted":
                continue
            ident_el = h.find("oai:identifier", NS)
            if ident_el is None or not ident_el.text:
                continue
            ident = ident_el.text.strip()  # pl. oai:phd.mater.uni-mate.hu:1234
            m = re.search(r":(\d+)$", ident)
            if m:
                ids.append(m.group(1))

        # következő oldal?
        if tok_el is None or not (tok_el.text or "").strip():
            break
        token = tok_el.text.strip()

    return ids, total_est

# ---------------- Export XML letöltés (NEM OAI-adat) ------------------------

def build_candidate_export_urls(base: str, eid: str) -> List[str]:
    """
    Több EPrints-ízű export-URL variációt legenerál.
    Minta: /cgi/export/eprint/<ID>/<FORMAT>/<PLUGIN> vagy /cgi/export/eprint/<ID>/<FORMAT>
    """
    base = base.rstrip("/")
    paths = []
    combos = [
        ("XML", "eprints"),
        ("XML", "XML"),
        ("METS", "METS"),
        ("MODS", "MODS"),
        ("DC", "DC"),
        ("DCQ", "DCQ"),
    ]
    # /FORMAT/PLUGIN
    for fmt, plug in combos:
        paths.append(f"{base}/cgi/export/eprint/{eid}/{fmt}/{plug}")
    # /FORMAT
    for fmt, _ in combos:
        paths.append(f"{base}/cgi/export/eprint/{eid}/{fmt}")
    return paths

def try_fetch_xml(sess: requests.Session, url: str) -> Optional[ET.Element]:
    try:
        r = sess.get(url, timeout=60)
        r.raise_for_status()
        return ET.fromstring(r.content)
    except Exception:
        return None

def find_export_link_on_item_page(sess: requests.Session, item_url: str) -> Optional[str]:
    """Ha kell, a rekordoldalról megpróbálunk export linket kigyűjteni."""
    try:
        r = sess.get(item_url, timeout=30)
        r.raise_for_status()
    except Exception:
        return None
    soup = BeautifulSoup(r.text, "html.parser")
    for a in soup.find_all("a", href=True):
        href = a["href"]
        if "/cgi/export/eprint/" in href and "/XML" in href:
            return urllib.parse.urljoin(item_url, href)
    return None

def flatten_xml_tree(root_elem: ET.Element) -> Dict[str, str]:
    """Bármilyen XML-t teljesen kilapít oszlopokká."""
    def localname(tag: str) -> str:
        return tag.split("}", 1)[1] if "}" in tag else tag

    def add_value(bucket: Dict[str, List[str]], key: str, value: str):
        v = (value or "").strip()
        if v:
            bucket.setdefault(key, []).append(v)

    def flatten(element: ET.Element, path: str, out: Dict[str, List[str]]):
        for k, v in element.attrib.items():
            add_value(out, f"{path}@{localname(k)}", v)
        if element.text and element.text.strip():
            add_value(out, path, element.text)
        for ch in list(element):
            flatten(ch, f"{path}.{localname(ch.tag)}" if path else localname(ch.tag), out)

    base = localname(root_elem.tag)
    out_lists: Dict[str, List[str]] = {}
    flatten(root_elem, base, out_lists)
    return {k: "; ".join(vs) for k, vs in out_lists.items()}

# ---------------- fő futás ---------------------------------------------------

def main():
    ap = argparse.ArgumentParser(
        description="EPrints rekordok Export (XML) → Excel | Kötelező: --url (OAI bázis)"
    )
    ap.add_argument("--url", required=True,
                    help="OAI-PMH bázis URL (pl. https://phd.mater.uni-mate.hu/cgi/oai2)")
    ap.add_argument("--out", help="Kimeneti Excel fájl (ha nincs megadva: host_alapú név)")
    ap.add_argument("--sheet", default="records", help="Munkalap neve")
    ap.add_argument("--no-progress", action="store_true", help="Folyamatjelző (tqdm) kikapcsolása")
    args = ap.parse_args()

    # Kimeneti fájlnév host alapján, ha nincs megadva
    host = urllib.parse.urlparse(args.url).netloc or "export"
    default_out = f"{host.replace('.', '_')}.xlsx"
    out_path = args.out or default_out

    # 1) Azonosítók begyűjtése (csak ID-k!)
    ids, total_est = list_identifiers(args.url)
    if not ids:
        print("[INFO] Az OAI nem adott vissza azonosítókat. Ellenőrizd az URL-t.")
        return

    # 2) Export XML kinyerése minden ID-hez
    records: List[Dict[str, str]] = []
    columns_seen: set = set()
    base_site = f"{urllib.parse.urlparse(args.url).scheme}://{urllib.parse.urlparse(args.url).netloc}"

    sess = requests.Session()
    sess.headers.update({"User-Agent": "phd-rekordok/1.2"})

    pbar = tqdm(total=len(ids), disable=args.no_progress, unit="rec",
                desc="Rekord XML export feldolgozás", dynamic_ncols=True)

    for eid in ids:
        used_url = None
        xml_root = None

        # (a) próbáljuk a tipikus export-URL variációkat
        for cand in build_candidate_export_urls(base_site, eid):
            xml_root = try_fetch_xml(sess, cand)
            if xml_root is not None:
                used_url = cand
                break

        # (b) ha nem jött be, próbáljunk rekordoldali linket
        if xml_root is None:
            # két lehetséges publikus rekord-URL minta
            item_urls = [
                f"{base_site}/id/eprint/{eid}/",
                f"{base_site}/{eid}/",
            ]
            for iu in item_urls:
                link = find_export_link_on_item_page(sess, iu)
                if link:
                    xml_root = try_fetch_xml(sess, link)
                    if xml_root is not None:
                        used_url = link
                        break

        if xml_root is not None:
            flat = flatten_xml_tree(xml_root)
            flat.setdefault("item.id", eid)
            flat.setdefault("export.url", used_url or "")
            # opcionális: publikuscím (ha sikerült)
            # flat.setdefault("item.url", item_urls[0])
            for k in flat.keys():
                columns_seen.add(k)
            records.append(flat)

        pbar.update(1)

    pbar.close()

    if not records:
        print("[INFO] Nem sikerült export XML adatot kinyerni.")
        return

    # 3) Excel mentése
    ordered = sorted(columns_seen)
    # tegyük előre a hasznos azonosítókat
    front = [c for c in ["item.id", "export.url"] if c in ordered]
    ordered = front + [c for c in ordered if c not in front]

    df = pd.DataFrame.from_records(records)
    for col in ordered:
        if col not in df.columns:
            df[col] = ""
    df = df[ordered]

    try:
        with pd.ExcelWriter(out_path, engine="openpyxl") as xw:
            df.to_excel(xw, index=False, sheet_name=args.sheet)
        print(f"[KÉSZ] {len(df)} rekord mentve ide: {out_path} (oszlopok: {len(ordered)})")
    except Exception as e:
        print(f"[HIBA] Excel mentés nem sikerült: {e}")

if __name__ == "__main__":
    main()
