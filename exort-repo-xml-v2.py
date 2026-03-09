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
_missing = [pkg for mod, pkg in REQUIRED.items() if not _have(mod)]
if _missing and not os.environ.get("SELF_BOOTSTRAP_DONE"):
    try:
        import pip  # noqa
    except Exception:
        try:
            import ensurepip; ensurepip.bootstrap()
        except Exception:
            pass
    py = sys.executable
    try:
        subprocess.check_call([py, "-m", "pip", "install", *_missing])
    except subprocess.CalledProcessError:
        subprocess.check_call([py, "-m", "pip", "install", "--user", *_missing])
    os.environ["SELF_BOOTSTRAP_DONE"] = "1"
    time.sleep(0.4)
    os.execv(py, [py] + sys.argv)
# --- END SELF-BOOTSTRAP ------------------------------------------------------

import argparse
import re
import urllib.parse
import xml.etree.ElementTree as ET
from typing import Dict, Iterable, List, Optional, Set, Tuple

import pandas as pd
import requests
from bs4 import BeautifulSoup
from tqdm import tqdm

NS = {"oai": "http://www.openarchives.org/OAI/2.0/",
      "oai_dc":"http://www.openarchives.org/OAI/2.0/oai_dc/",
      "dc":"http://purl.org/dc/elements/1.1/"}
UA = "oai-discover-xml-export/1.1 (+python-requests)"

# -------------------- util --------------------

def normalize_oai_url(s: str) -> str:
    """Domainból/bázisból szabványos OAI URL-t csinál. Pl. 'phd.mater.uni-mate.hu' -> 'https://phd.mater.uni-mate.hu/cgi/oai2'."""
    s = (s or "").strip()
    if not s:
        return s
    if "://" not in s:
        s = "https://" + s  # ha nincs séma, tegyünk https-t
    p = urllib.parse.urlparse(s)
    # ha nincs útvonal vagy csak '/', egészítsük ki
    if (not p.path) or p.path == "/":
        return f"{p.scheme}://{p.netloc}/cgi/oai2"
    # ha már oai2, hagyjuk
    if p.path.rstrip("/").endswith("/cgi/oai2") or p.path.rstrip("/").endswith("oai2"):
        return f"{p.scheme}://{p.netloc}{p.path.rstrip('/')}"
    # különben hagyjuk meg, amit megadtak (haladó esetek)
    return s.rstrip("/")

def site_base_from_oai(oai_url: str) -> str:
    p = urllib.parse.urlparse(oai_url)
    return f"{p.scheme}://{p.netloc}"

def parse_id_from_oai_identifier(ident: str) -> Optional[str]:
    m = re.search(r":(\d+)$", ident)
    return m.group(1) if m else None

def parse_id_from_url(url: str) -> Optional[str]:
    for pat in (r"/id/eprint/(\d+)/?", r"/(\d+)/?$"):
        m = re.search(pat, url)
        if m:
            return m.group(1)
    return None

def build_export_candidates(site_base: str, eid: str) -> List[str]:
    site_base = site_base.rstrip("/")
    combos = [
        ("XML", "eprints"), ("XML", "XML"),
        ("METS", "METS"), ("MODS", "MODS"),
        ("DC", "DC"), ("DCQ", "DCQ"),
    ]
    urls = [f"{site_base}/cgi/export/eprint/{eid}/{fmt}/{plug}" for fmt, plug in combos]
    urls += [f"{site_base}/cgi/export/eprint/{eid}/{fmt}" for fmt, _ in combos]
    return urls

def flatten_xml_tree(root: ET.Element) -> Dict[str, str]:
    def local(tag:str)->str: return tag.split("}",1)[1] if "}" in tag else tag
    out: Dict[str, List[str]] = {}
    def add(k,v):
        v=(v or "").strip()
        if v: out.setdefault(k,[]).append(v)
    def walk(el:ET.Element, path:str):
        for k,v in el.attrib.items(): add(f"{path}@{local(k)}", v)
        if el.text and el.text.strip(): add(path, el.text)
        for ch in list(el):
            walk(ch, f"{path}.{local(ch.tag)}" if path else local(ch.tag))
    walk(root, local(root.tag))
    return {k:"; ".join(vs) for k,vs in out.items()}

# -------------------- network helpers --------------------

def make_session() -> requests.Session:
    s = requests.Session()
    s.headers.update({"User-Agent": UA})
    return s

def fetch_xml(sess: requests.Session, url: str, timeout:int=60) -> Optional[ET.Element]:
    try:
        r = sess.get(url, timeout=timeout, allow_redirects=True)
        r.raise_for_status()
        return ET.fromstring(r.content)
    except Exception:
        return None

def fetch_html(sess: requests.Session, url: str, timeout:int=30) -> Optional[str]:
    try:
        r = sess.get(url, timeout=timeout, allow_redirects=True)
        r.raise_for_status()
        return r.text
    except Exception:
        return None

def find_export_link_on_record_page(html: str, page_url: str) -> Optional[str]:
    soup = BeautifulSoup(html, "html.parser")
    for a in soup.find_all("a", href=True):
        href = a["href"]
        if "/cgi/export/eprint/" in href and "/XML" in href:
            return urllib.parse.urljoin(page_url, href)
    return None

# -------------------- OAI discovery --------------------

def oai_list_ids_and_urls(oai_url: str) -> Tuple[List[str], List[str], Optional[int]]:
    sess = make_session()
    ids: List[str] = []
    urls: List[str] = []
    total_est: Optional[int] = None

    # 1) ListIdentifiers
    token = None
    while True:
        params = {"verb":"ListIdentifiers","metadataPrefix":"oai_dc"} if not token else {"verb":"ListIdentifiers","resumptionToken":token}
        r = sess.get(oai_url, params=params, timeout=60)
        if r.status_code == 503:
            try:
                import time as _t; _t.sleep(int(r.headers.get("Retry-After","5")))
            except Exception: pass
            r = sess.get(oai_url, params=params, timeout=60)
        r.raise_for_status()
        root = ET.fromstring(r.content)

        tok = root.find(".//oai:resumptionToken", NS)
        if tok is not None and total_est is None:
            cls = tok.attrib.get("completeListSize")
            if cls and cls.isdigit(): total_est = int(cls)

        for h in root.findall(".//oai:header", NS):
            if h.attrib.get("status") == "deleted": continue
            ident_el = h.find("oai:identifier", NS)
            if ident_el is not None and ident_el.text:
                eid = parse_id_from_oai_identifier(ident_el.text.strip())
                if eid: ids.append(eid)

        if tok is None or not (tok.text or "").strip(): break
        token = tok.text.strip()

    # 2) ha nincs elég ID, egészítsük ki ListRecords(oai_dc)-ből (URL + ID)
    if not ids:
        token = None
        while True:
            params = {"verb":"ListRecords","metadataPrefix":"oai_dc"} if not token else {"verb":"ListRecords","resumptionToken":token}
            r = sess.get(oai_url, params=params, timeout=60)
            if r.status_code == 503:
                try:
                    import time as _t; _t.sleep(int(r.headers.get("Retry-After","5")))
                except Exception: pass
                r = sess.get(oai_url, params=params, timeout=60)
            r.raise_for_status()
            root = ET.fromstring(r.content)

            for rec in root.findall(".//oai:record", NS):
                if rec.find("oai:header", NS).attrib.get("status") == "deleted": continue
                dc = rec.find(".//oai_dc:dc", NS)
                if dc is None: continue
                for ident in dc.findall("dc:identifier", NS):
                    val = (ident.text or "").strip()
                    if val.startswith(("http://","https://")):
                        urls.append(val if val.endswith("/") else val + "/")
                        eid = parse_id_from_url(val)
                        if eid: ids.append(eid)
                        break

            tok = root.find(".//oai:resumptionToken", NS)
            if tok is None or not (tok.text or "").strip(): break
            token = tok.text.strip()

    ids = sorted(set(ids), key=lambda x: int(x))
    urls = sorted(set(urls))
    return ids, urls, total_est

# -------------------- main --------------------

def main():
    ap = argparse.ArgumentParser(description="OAI-ból felfedez → Export(XML)-ből feldolgoz → Excel")
    ap.add_argument("--url", help="OAI-PMH bázis vagy domain (pl. phd.mater.uni-mate.hu vagy https://…/cgi/oai2)")
    ap.add_argument("--out", help="Kimeneti Excel fájl (alap: <host>.xlsx)")
    ap.add_argument("--sheet", default="records", help="Munkalap neve")
    ap.add_argument("--no-progress", action="store_true", help="Folyamatjelző kikapcsolása")
    args = ap.parse_args()

    # Ha nincs URL paraméter: kérdezzük be
    if not args.url:
        try:
            entered = input("Add meg az OAI vagy domain címet (pl. phd.mater.uni-mate.hu): ").strip()
        except EOFError:
            print("HIBA: Nincs megadva URL és nem interaktív a környezet.")
            return
        args.url = entered

    # Normalizálás: domain → https://<domain>/cgi/oai2
    args.url = normalize_oai_url(args.url)
    if not args.url:
        print("HIBA: Üres URL.")
        return

    host = urllib.parse.urlparse(args.url).netloc or "export"
    out_path = args.out or f"{host.replace('.', '_')}.xlsx"
    site_base = site_base_from_oai(args.url)
    sess = make_session()

    # 1) Rekordlista OAI-ból
    ids, item_urls, total_est = oai_list_ids_and_urls(args.url)
    if not ids and not item_urls:
        print("[INFO] Az OAI nem adott vissza rekordokat.")
        return

    # 2) Export XML feldolgozás
    rows: List[Dict[str, str]] = []
    columns_seen: Set[str] = set()
    all_eids: List[str] = ids[:]
    for u in item_urls:
        eid = parse_id_from_url(u)
        if eid: all_eids.append(eid)
    all_eids = sorted(set(all_eids), key=lambda x: int(x))

    pbar = tqdm(total=len(all_eids), disable=args.no_progress, unit="rec",
                desc="Export XML letöltés", dynamic_ncols=True)

    for eid in all_eids:
        used_url = None
        root = None
        # (a) tipikus export végpontok
        for cand in build_export_candidates(site_base, eid):
            root = fetch_xml(sess, cand, timeout=60)
            if root is not None:
                used_url = cand
                break
        # (b) ha nem megy, rekordoldalról link keresése
        if used_url is None:
            for rec_url in (f"{site_base}/id/eprint/{eid}/", f"{site_base}/{eid}/"):
                html = fetch_html(sess, rec_url, timeout=25)
                if not html: continue
                link = find_export_link_on_record_page(html, rec_url)
                if link:
                    root = fetch_xml(sess, link, timeout=60)
                    if root is not None:
                        used_url = link
                        break
        if used_url and root is not None:
            flat = flatten_xml_tree(root)
            flat.setdefault("item.id", eid)
            flat.setdefault("export.url", used_url)
            flat.setdefault("item.url", f"{site_base}/id/eprint/{eid}/")
            for k in flat.keys(): columns_seen.add(k)
            rows.append(flat)
        pbar.update(1)

    pbar.close()

    if not rows:
        print("[INFO] Nem sikerült export XML adatot kinyerni egy rekordhoz sem. Lehet, hogy az export csak belépve érhető el.")
        return

    # 3) Excel mentés
    ordered = sorted(columns_seen)
    front = [c for c in ["item.id", "item.url", "export.url"] if c in ordered]
    ordered = front + [c for c in ordered if c not in front]

    df = pd.DataFrame.from_records(rows)
    for col in ordered:
        if col not in df.columns: df[col] = ""
    df = df[ordered]

    try:
        with pd.ExcelWriter(out_path, engine="openpyxl") as xw:
            df.to_excel(xw, index=False, sheet_name=args.sheet)
        print(f"[KÉSZ] {len(df)} rekord mentve ide: {out_path} (oszlopok: {len(ordered)})")
    except Exception as e:
        print(f"[HIBA] Excel mentés nem sikerült: {e}")

if __name__ == "__main__":
    main()
