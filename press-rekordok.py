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
import time
import urllib.parse
import xml.etree.ElementTree as ET
from typing import Dict, Iterable, List, Optional, Tuple

import pandas as pd
import requests
from bs4 import BeautifulSoup
from tqdm import tqdm

NS = {
    "oai": "http://www.openarchives.org/OAI/2.0/",
    "oai_dc": "http://www.openarchives.org/OAI/2.0/oai_dc/",
    "dc": "http://purl.org/dc/elements/1.1/",
}

# ----------------------- általános segédek -----------------------------------

def localname(tag: str) -> str:
    if "}" in tag:
        return tag.split("}", 1)[1]
    return tag

def add_value(bucket: Dict[str, List[str]], key: str, value: str):
    v = (value or "").strip()
    if v:
        bucket.setdefault(key, []).append(v)

def flatten_xml(element: ET.Element, base_path: str, out: Dict[str, List[str]]):
    # attribútumok
    for attr_name, attr_val in element.attrib.items():
        add_value(out, f"{base_path}@{localname(attr_name)}", attr_val)
    # közvetlen szöveg
    if element.text and element.text.strip():
        add_value(out, base_path, element.text)
    # gyerekek
    for child in list(element):
        child_name = localname(child.tag)
        child_path = f"{base_path}.{child_name}" if base_path else child_name
        flatten_xml(child, child_path, out)

def xml_to_row(root_elem: ET.Element, root_label: Optional[str] = None) -> Dict[str, str]:
    """
    Bármilyen XML fát kilapít dict-be. A gyökér elérési út prefixe a root_label,
    ha meg van adva.
    """
    out_lists: Dict[str, List[str]] = {}
    base = root_label or localname(root_elem.tag)
    flatten_xml(root_elem, base, out_lists)
    return {k: "; ".join(vs) for k, vs in out_lists.items()}

def guess_site_base_from_oai_url(oai_url: str) -> str:
    """
    https://host.tld/cgi/oai2  ->  https://host.tld/
    """
    p = urllib.parse.urlparse(oai_url)
    return f"{p.scheme}://{p.netloc}/"

# ----------------------- OAI-PMH lekérés -------------------------------------

def try_metadata_prefix(base_url: str,
                        preferred_prefix: str,
                        fallback_prefix: str = "oai_dc") -> str:
    sess = requests.Session()
    sess.headers.update({"User-Agent": "repo-to-excel/1.0"})
    for prefix in (preferred_prefix, fallback_prefix):
        try:
            r = sess.get(base_url, params={"verb": "ListRecords", "metadataPrefix": prefix}, timeout=30)
            if r.status_code == 503:
                time.sleep(int(r.headers.get("Retry-After", "2")))
                r = sess.get(base_url, params={"verb": "ListRecords", "metadataPrefix": prefix}, timeout=30)
            r.raise_for_status()
            root = ET.fromstring(r.content)
            err = root.find(".//oai:error", NS)
            if err is not None and err.attrib.get("code") == "cannotDisseminateFormat":
                continue
            return prefix
        except Exception:
            continue
    return preferred_prefix

def fetch_oai_listrecords(base_url: str,
                          metadata_prefix: str,
                          from_date: Optional[str],
                          until_date: Optional[str]) -> Iterable[ET.Element]:
    sess = requests.Session()
    sess.headers.update({"User-Agent": "repo-to-excel/1.0"})
    params = {"verb": "ListRecords", "metadataPrefix": metadata_prefix}
    if from_date: params["from"] = from_date
    if until_date: params["until"] = until_date
    token = None
    while True:
        if token:
            r = sess.get(base_url, params={"verb": "ListRecords", "resumptionToken": token}, timeout=60)
        else:
            r = sess.get(base_url, params=params, timeout=60)
        if r.status_code == 503:
            time.sleep(int(r.headers.get("Retry-After", "5")))
            if token:
                r = sess.get(base_url, params={"verb": "ListRecords", "resumptionToken": token}, timeout=60)
            else:
                r = sess.get(base_url, params=params, timeout=60)
        r.raise_for_status()
        root = ET.fromstring(r.content)
        err = root.find(".//oai:error", NS)
        if err is not None:
            code = err.attrib.get("code", "n/a")
            msg = (err.text or "").strip()
            raise RuntimeError(f"OAI error ({code}): {msg}")
        for rec in root.findall(".//oai:ListRecords/oai:record", NS):
            header = rec.find("oai:header", NS)
            if header is not None and header.attrib.get("status") == "deleted":
                continue
            yield rec
        tok_el = root.find(".//oai:ListRecords/oai:resumptionToken", NS)
        if tok_el is None or not (tok_el.text or "").strip():
            break
        token = tok_el.text.strip()

def oai_record_to_row(oai_record: ET.Element) -> Dict[str, str]:
    row: Dict[str, str] = {}
    header = oai_record.find("oai:header", NS)
    if header is not None:
        id_el = header.find("oai:identifier", NS)
        ds_el = header.find("oai:datestamp", NS)
        sets = [s.text.strip() for s in header.findall("oai:setSpec", NS) if s.text and s.text.strip()]
        row["oai.identifier"] = (id_el.text.strip() if id_el is not None and id_el.text else "")
        row["oai.datestamp"] = (ds_el.text.strip() if ds_el is not None and ds_el.text else "")
        row["oai.setSpec"] = "; ".join(sets)
    md = oai_record.find("oai:metadata", NS)
    if md is not None:
        children = list(md)
        if children:
            payload_root = children[0]
            row.update(xml_to_row(payload_root, root_label=localname(payload_root.tag)))
    return row

# ----------------------- XML (rekordoldal export) ----------------------------

ID_RE = re.compile(r"/(\d+)/?$")

def discover_item_urls_via_oai(base_url: str,
                               from_date: Optional[str],
                               until_date: Optional[str]) -> List[str]:
    """
    OAI-DC azonosítók alapján URL-ek kinyerése (dc:identifier http(s) linkek).
    """
    urls: List[str] = []
    for rec in fetch_oai_listrecords(base_url, "oai_dc", from_date, until_date):
        md = rec.find("oai:metadata", NS)
        if md is None:
            continue
        dc = md.find("oai_dc:dc", NS)
        if dc is None:
            continue
        for ident in dc.findall("dc:identifier", NS):
            val = (ident.text or "").strip()
            if val.startswith("http://") or val.startswith("https://"):
                if val.endswith("/"):
                    urls.append(val)
                else:
                    urls.append(val + "/")
                break  # elég egy publikus URL/rekord
    return urls

def extract_id_from_item_url(item_url: str) -> Optional[str]:
    m = ID_RE.search(item_url)
    return m.group(1) if m else None

def find_export_xml_url_for_item(sess: requests.Session, item_url: str) -> Optional[str]:
    """
    Megnyitja a rekordoldalt és megkeresi a /cgi/export/eprint/<ID>/XML/... linket.
    Ha nem találja, tippel az ismert mintára: /cgi/export/eprint/<ID>/XML/eprints
    """
    try:
        r = sess.get(item_url, timeout=30)
        r.raise_for_status()
    except Exception:
        return None
    soup = BeautifulSoup(r.text, "html.parser")
    candidates: List[str] = []
    for a in soup.find_all("a", href=True):
        href = a["href"]
        if "/cgi/export/eprint/" in href and "/XML/" in href:
            candidates.append(urllib.parse.urljoin(item_url, href))
    # preferáljuk az 'eprints' plugint
    for u in candidates:
        if re.search(r"/XML/.*eprints", u, flags=re.I):
            return u
    if candidates:
        return candidates[0]
    # tipp a mintára
    rec_id = extract_id_from_item_url(item_url)
    if rec_id:
        base = "{uri.scheme}://{uri.netloc}/".format(uri=urllib.parse.urlparse(item_url))
        return urllib.parse.urljoin(base, f"/cgi/export/eprint/{rec_id}/XML/eprints")
    return None

def fetch_and_parse_export_xml(sess: requests.Session, export_url: str) -> Optional[Dict[str, str]]:
    try:
        r = sess.get(export_url, timeout=60)
        r.raise_for_status()
        root = ET.fromstring(r.content)
    except Exception:
        return None
    # A gyökér valószínűleg <eprints> vagy <eprint>. Ha <eprints> és több <eprint> van, fűzzük őket.
    if localname(root.tag) == "eprints":
        rows = []
        for e in root.findall(".//"):
            if localname(e.tag) == "eprint":
                rows.append(xml_to_row(e, root_label="eprint"))
        if rows:
            # ha több is lenne, merge-eljük (ritka)
            merged: Dict[str, str] = {}
            for row in rows:
                for k, v in row.items():
                    if k in merged and v and v not in merged[k]:
                        merged[k] = merged[k] + "; " + v
                    else:
                        merged[k] = v
            return merged
        # ha nincs <eprint>, essen vissza teljes fára
    return xml_to_row(root, root_label=localname(root.tag))

# ----------------------- fő futás --------------------------------------------

def main():
    ap = argparse.ArgumentParser(description="EPrints repo -> Excel (OAI-PMH VAGY rekord XML export)")
    mode_group = ap.add_mutually_exclusive_group()
    mode_group.add_argument("-oai", dest="mode_oai", action="store_true", help="OAI-PMH mód")
    mode_group.add_argument("-xml", dest="mode_xml", action="store_true", help="Rekordoldali XML export mód")
    ap.add_argument("--base-url", default="https://press.mater.uni-mate.hu/cgi/oai2", help="OAI-PMH bázis URL")
    ap.add_argument("--from", dest="from_date", help="Kezdő dátum (YYYY-MM-DD vagy teljes ISO)")
    ap.add_argument("--until", dest="until_date", help="Záró dátum (YYYY-MM-DD vagy teljes ISO)")
    ap.add_argument("--metadata-prefix", default="eprints", help="(OAI mód) metadataPrefix, pl. eprints | oai_dc")
    ap.add_argument("--out", default="repo_export.xlsx", help="Kimeneti Excel fájl")
    ap.add_argument("--sheet", default="records", help="Munkalap neve")
    ap.add_argument("--no-progress", action="store_true", help="Folyamatjelző (tqdm) kikapcsolása")
    args = ap.parse_args()

    # MÓD kiválasztása
    mode: str
    if args.mode_oai:
        mode = "oai"
    elif args.mode_xml:
        mode = "xml"
    else:
        # interaktív kérdés (ha nincs TTY, legyen OAI)
        try:
            choice = input("Forrás mód [oai/xml] (alapértelmezés: oai): ").strip().lower()
            mode = "xml" if choice == "xml" else "oai"
        except Exception:
            mode = "oai"

    records: List[Dict[str, str]] = []
    columns_seen: set = set()

    if mode == "oai":
        # metadataPrefix próba + fallback
        chosen_prefix = try_metadata_prefix(args.base_url, args.metadata_prefix, fallback_prefix="oai_dc")
        # teljes elemszám becslése
        total_est: Optional[int] = None
        try:
            sess = requests.Session()
            r = sess.get(args.base_url, params={"verb": "ListRecords", "metadataPrefix": chosen_prefix}, timeout=30)
            r.raise_for_status()
            root = ET.fromstring(r.content)
            tok = root.find(".//oai:ListRecords/oai:resumptionToken", NS)
            if tok is not None:
                cls = tok.attrib.get("completeListSize")
                if cls and cls.isdigit(): total_est = int(cls)
        except Exception:
            pass

        pbar = tqdm(total=total_est, disable=args.no_progress, unit="rec", desc="OAI rekordok", dynamic_ncols=True)
        processed = 0
        try:
            for rec in fetch_oai_listrecords(args.base_url, chosen_prefix, args.from_date, args.until_date):
                row = oai_record_to_row(rec)
                for k in row.keys(): columns_seen.add(k)
                records.append(row)
                processed += 1
                pbar.update(1)
                if processed % 100 == 0:
                    pbar.set_postfix_str(f"{processed} kész, oszlopok: {len(columns_seen)}")
        finally:
            pbar.close()

    else:  # mode == "xml"
        site_base = guess_site_base_from_oai_url(args.base_url)
        # 1) rekord URL-ek felderítése OAI-DC alapján
        urls = discover_item_urls_via_oai(args.base_url, args.from_date, args.until_date)
        pbar = tqdm(total=len(urls), disable=args.no_progress, unit="rec", desc="Rekord XML export", dynamic_ncols=True)
        sess = requests.Session()
        sess.headers.update({"User-Agent": "repo-to-excel/1.0"})
        for u in urls:
            export_url = find_export_xml_url_for_item(sess, u)
            row: Optional[Dict[str, str]] = None
            if export_url:
                row = fetch_and_parse_export_xml(sess, export_url)
            # ha nem talált linket, próbáljuk tipp alapján (id → /cgi/export/eprint/<id>/XML/eprints)
            if row is None:
                rid = extract_id_from_item_url(u)
                if rid:
                    fallback_url = urllib.parse.urljoin(site_base, f"/cgi/export/eprint/{rid}/XML/eprints")
                    row = fetch_and_parse_export_xml(sess, fallback_url)
            # ha továbbra sincs, akkor üres sort is írhatnánk – inkább kihagyjuk
            if row:
                # adjunk hozzá hasznos azonosítókat is:
                row.setdefault("item.url", u)
                rec_id = extract_id_from_item_url(u) or ""
                row.setdefault("item.id", rec_id)
                for k in row.keys(): columns_seen.add(k)
                records.append(row)
            pbar.update(1)
        pbar.close()

    if not records:
        print("[INFO] Nincs exportálható rekord.")
        return

    # oszlopok rendezése: gyakori azonosítók előre
    ordered = sorted(columns_seen)
    front = [c for c in ["oai.identifier", "oai.datestamp", "oai.setSpec", "item.id", "item.url"] if c in ordered]
    ordered = front + [c for c in ordered if c not in front]

    df = pd.DataFrame.from_records(records)
    for col in ordered:
        if col not in df.columns:
            df[col] = ""
    df = df[ordered]

    try:
        with pd.ExcelWriter(args.out, engine="openpyxl") as xw:
            df.to_excel(xw, index=False, sheet_name=args.sheet)
        print(f"[KÉSZ] {len(df)} rekord mentve ide: {args.out} (oszlopok: {len(ordered)})")
    except Exception as e:
        print(f"[HIBA] Excel mentés nem sikerült: {e}")

if __name__ == "__main__":
    main()
