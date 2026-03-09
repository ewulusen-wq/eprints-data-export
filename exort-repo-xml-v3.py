#!/usr/bin/env python3
# exort-repo-xml-v3.py
# EPrints repóból: OAI-PMH -> ID-k -> teljes XML -> minden adat XLSX-be
# Szerző: ChatGPT (Gábor kérésére)
#
# Függőségek:
#   pip install requests openpyxl
#
# Használat:
#   python exort-repo-xml-v3.py --url https://phd.mater.uni-mate.hu
#   # vagy
#   python exort-repo-xml-v3.py
#     (ekkor indulás után rákérdez az URL-re, domain esetén automatikusan hozzáteszi a /cgi/oai2-t)

import argparse
import sys
import re
import time
import json
import math
import logging
from datetime import datetime
from urllib.parse import urlparse, urlunparse, urlsplit, urlunsplit, urlencode, parse_qs

try:
    import requests
except ImportError:
    print("[HIBA] A 'requests' csomag hiányzik. Telepítsd: pip install requests", file=sys.stderr)
    sys.exit(1)

try:
    import xml.etree.ElementTree as ET
except Exception as e:
    print(f"[HIBA] XML feldolgozó indítási hiba: {e}", file=sys.stderr)
    sys.exit(1)

# XLSX íráshoz elsődlegesen openpyxl
OPENPYXL_AVAILABLE = True
try:
    from openpyxl import Workbook
except Exception:
    OPENPYXL_AVAILABLE = False

def setup_logging():
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s [%(levelname)s] %(message)s",
        datefmt="%H:%M:%S"
    )

def prompt_url_if_needed(url_arg: str | None) -> str:
    if url_arg and url_arg.strip():
        return url_arg.strip()
    print("Add meg a repo URL-jét (domain vagy OAI-PMH végpont).")
    print("Példák:")
    print("  https://phd.mater.uni-mate.hu")
    print("  https://phd.mater.uni-mate.hu/cgi/oai2")
    u = input("URL: ").strip()
    return u

def normalize_oai_base(url_in: str) -> tuple[str, str]:
    """
    Bemenet lehet puszta domain vagy már OAI végpont.
    Visszaadjuk:
      - base_oai: pl. https://phd.mater.uni-mate.hu/cgi/oai2
      - root:     pl. https://phd.mater.uni-mate.hu    (XML export próbákhoz)
    Szabály: ha csak domain, automatikusan hozzáfűzzük a /cgi/oai2-t.
    """
    # Ha a felhasználó közvetlenül GetRecord vagy Identify URL-t ad, vágjuk vissza a base-ig.
    parsed = urlsplit(url_in)
    if not parsed.scheme or not parsed.netloc:
        raise ValueError("Érvénytelen URL. Adj meg teljes https://... címet.")

    root = f"{parsed.scheme}://{parsed.netloc}"

    # Ha látszik, hogy már oai végpont:
    path_lower = parsed.path.lower()
    if "oai" in path_lower:  # oai, oai2, oai.cgi stb.
        base = f"{root}{parsed.path}"
        return base.rstrip("?"), root

    # Egyébként domain – egészítsük ki
    base = f"{root}/cgi/oai2"
    return base, root

def http_get(url, params=None, timeout=30, max_retries=3, backoff=2.0, accept_xml=True):
    attempt = 0
    while True:
        try:
            hdrs = {"User-Agent": "exort-repo-xml-v3/1.0 (+https://example.invalid)"}
            if accept_xml:
                hdrs["Accept"] = "application/xml,text/xml;q=0.9,*/*;q=0.8"
            resp = requests.get(url, params=params, timeout=timeout, headers=hdrs)
            if resp.status_code == 200:
                return resp
            else:
                raise requests.HTTPError(f"HTTP {resp.status_code} {resp.reason}")
        except Exception as e:
            attempt += 1
            if attempt >= max_retries:
                raise
            sleep_s = backoff ** (attempt - 1)
            logging.warning(f"[Figyelem] Hiba GET közben ({e}). Újrapróbálás {sleep_s:.1f} mp múlva...")
            time.sleep(sleep_s)

def strip_ns(tag: str) -> str:
    # Eltávolítja az {namespace} előtagot
    if tag.startswith("{"):
        return tag.split("}", 1)[1]
    return tag

def list_identifiers(oai_base: str, metadata_prefix="oai_dc") -> list[dict]:
    """
    OAI-PMH ListIdentifiers lekérés, resumptionToken kezeléssel.
    Visszatérés: listája a dict-eknek: {"identifier": str, "datestamp": str|None, "status": "deleted"|None}
    """
    logging.info("OAI-PMH azonosítók lekérése (ListIdentifiers) indul...")
    ids = []
    token = None
    page = 0
    while True:
        page += 1
        if token:
            params = {"verb": "ListIdentifiers", "resumptionToken": token}
        else:
            params = {"verb": "ListIdentifiers", "metadataPrefix": metadata_prefix}

        resp = http_get(oai_base, params=params)
        try:
            root = ET.fromstring(resp.content)
        except ET.ParseError as e:
            raise RuntimeError(f"Nem értelmezhető OAI XML (ListIdentifiers): {e}")

        ns = {"oai": "http://www.openarchives.org/OAI/2.0/"}
        headers = root.findall(".//oai:header", ns)
        batch_count = 0
        for h in headers:
            ident_el = h.find("oai:identifier", ns)
            date_el = h.find("oai:datestamp", ns)
            status = h.attrib.get("status")
            ident = ident_el.text.strip() if ident_el is not None and ident_el.text else None
            if not ident:
                continue
            ids.append({
                "identifier": ident,
                "datestamp": (date_el.text.strip() if date_el is not None and date_el.text else None),
                "status": status
            })
            batch_count += 1

        logging.info(f"  {page}. oldal: {batch_count} rekord azonosító")

        # resumptionToken
        rt = root.find(".//oai:resumptionToken", ns)
        if rt is not None and rt.text and rt.text.strip():
            token = rt.text.strip()
            # Opcionálisan totalRecords attribútumot kiolvashatjuk, ha van
            total = rt.attrib.get("completeListSize")
            if total:
                logging.info(f"  Eddig összesen: {len(ids)}/{total} (resumptionToken folytatás)")
            else:
                logging.info(f"  Eddig összesen: {len(ids)} (resumptionToken folytatás)")
            # udvariassági pihenő a szerver felé
            time.sleep(0.3)
            continue
        else:
            break

    logging.info(f"Kész. Összes OAI azonosító: {len(ids)}")
    return ids

def extract_numeric_eprintid(oai_identifier: str) -> int | None:
    """
    Tipikus EPrints OAI azonosító: oai:HOST:12345
    Megpróbáljuk a végéről kinyerni az egész szám azonosítót.
    """
    # gyakori minta: oai:phd.mater.uni-mate.hu:1234
    m = re.search(r":(\d+)$", oai_identifier.strip())
    if m:
        try:
            return int(m.group(1))
        except ValueError:
            return None
    return None

def try_fetch_full_xml(root: str, oai_base: str, oai_identifier: str, eprintid: int | None) -> tuple[str | None, str]:
    """
    Megpróbálunk TELJES EPrints XML-t szerezni:
     1) /id/eprint/{id}.xml
     2) /cgi/export/eprint/{id}/XML/eprints
     3) /cgi/export/eprint/{id}/XML
     4) OAI-PMH GetRecord (eprints → epdcx → oai_dc)
    Vissza: (xml_szöveg | None, "módszer leírása")
    """
    # 1) /id/eprint/{id}.xml
    if eprintid is not None:
        candidates = [
            (f"{root}/id/eprint/{eprintid}.xml", "id/eprint XML"),
            (f"{root}/cgi/export/eprint/{eprintid}/XML/eprints", "cgi/export XML (eprints)"),
            (f"{root}/cgi/export/eprint/{eprintid}/XML", "cgi/export XML"),
        ]
        for url, label in candidates:
            try:
                r = http_get(url, timeout=30, max_retries=2)
                txt = r.text.strip()
                # Gyors sanity check: legyen XML-nek kinéző
                if txt.startswith("<"):
                    return txt, label
            except Exception:
                pass  # próbálkozunk tovább

    # 4) OAI-PMH GetRecord fallback
    # inkább az 'eprints' prefix a leggazdagabb; ha nem megy, epdcx, majd oai_dc
    for prefix in ("eprints", "epdcx", "oai_dc"):
        try:
            params = {"verb": "GetRecord", "identifier": oai_identifier, "metadataPrefix": prefix}
            r = http_get(oai_base, params=params, timeout=30, max_retries=2)
            txt = r.text.strip()
            if txt.startswith("<"):
                return txt, f"OAI GetRecord ({prefix})"
        except Exception:
            continue

    return None, "sikertelen"

def flatten_xml(xml_text: str) -> dict:
    """
    Az egész XML fát bejárja, minden elem szövegét és attribútumát laposítja.
    Kulcsok: path__child__field, attribútumok: ...__@attr
    Többször előforduló kulcsok értékeit ' | ' jellel fűzzük össze.
    """
    try:
        root = ET.fromstring(xml_text)
    except ET.ParseError:
        # utolsó esély: távolítsuk el esetleges BOM-ot és próbáljuk újra
        xml_text2 = xml_text.encode("utf-8", "ignore").decode("utf-8", "ignore")
        root = ET.fromstring(xml_text2)

    out = {}

    def add_value(key: str, val: str):
        val = val.strip()
        if not val:
            return
        if key in out:
            if val not in out[key].split(" | "):  # duplázódás elkerülése
                out[key] = out[key] + " | " + val
        else:
            out[key] = val

    def walk(elem: ET.Element, path: str):
        tag = strip_ns(elem.tag)
        here = f"{path}__{tag}" if path else tag

        # attribútumok
        for a_k, a_v in elem.attrib.items():
            a_key = f"{here}__@{a_k}"
            add_value(a_key, str(a_v))

        # szöveg
        if elem.text and elem.text.strip():
            add_value(here, elem.text.strip())

        # gyermekek
        for child in list(elem):
            walk(child, here)

        # tail (ritkán releváns, de ne vesszen el)
        if elem.tail and elem.tail.strip():
            add_value(f"{here}__tail", elem.tail.strip())

    walk(root, "")
    return out

def write_xlsx(rows: list[dict], outfile: str):
    if not OPENPYXL_AVAILABLE:
        raise RuntimeError(
            "Az openpyxl nincs telepítve, így nem tudok XLSX-et írni.\n"
            "Telepítsd: pip install openpyxl"
        )
    logging.info(f"XLSX írása: {outfile}")
    # Oszlopnevek: minden kulcs uniója
    all_keys = set()
    for r in rows:
        all_keys.update(r.keys())
    # Tedd az alap kulcsokat előre
    preferred = [
        "oai_identifier",
        "eprintid",
        "xml_source",
        "source_url",
        "oai_datestamp",
    ]
    # Rendezés: preferáltak, aztán abc
    remaining = sorted([k for k in all_keys if k not in preferred])
    header = preferred + remaining

    wb = Workbook(write_only=True)
    ws = wb.create_sheet(title="eprints_export")
    # fejléc
    ws.append(header)
    # sorok
    for r in rows:
        ws.append([r.get(k, "") for k in header])
    # az implicit üres első sheet törlése, ha van
    try:
        default_sheet = wb["Sheet"]
        wb.remove(default_sheet)
    except Exception:
        pass
    wb.save(outfile)
    logging.info("XLSX mentve.")

def main():
    setup_logging()
    ap = argparse.ArgumentParser(description="EPrints teljes rekord export XLSX-be (OAI listázás + XML feldolgozás)")
    ap.add_argument("--url", help="Repo domain vagy OAI-PMH végpont (ha nincs megadva, indulás után bekéri)")
    ap.add_argument("--pause", type=float, default=0.2, help="Udvariassági várakozás a kérések között (mp)")
    ap.add_argument("--list-prefix", default="oai_dc", help="OAI ListIdentifiers metadataPrefix (alapértelmezés: oai_dc)")
    args = ap.parse_args()

    try:
        url_in = prompt_url_if_needed(args.url)
        oai_base, root = normalize_oai_base(url_in)
    except Exception as e:
        logging.error(f"URL feldolgozás hiba: {e}")
        sys.exit(2)

    logging.info(f"OAI végpont: {oai_base}")
    logging.info(f"Root (XML export próbákhoz): {root}")

    # Identify (opcionális, státuszra jó)
    try:
        r_ident = http_get(oai_base, params={"verb": "Identify"})
        logging.info("Kapcsolat OK (Identify sikeres).")
    except Exception as e:
        logging.warning(f"Identify nem sikerült (folytatom azért): {e}")

    # 1) OAI azonosítók beszerzése
    try:
        id_list = list_identifiers(oai_base, metadata_prefix=args.list_prefix)
    except Exception as e:
        logging.error(f"Azonosítók lekérése sikertelen: {e}")
        sys.exit(3)

    total = len(id_list)
    if total == 0:
        logging.error("Nem találtam egyetlen azonosítót sem a repóban.")
        sys.exit(4)

    # 2) Rekordonként teljes XML -> flatten -> sor
    rows = []
    started = time.time()
    last_log = started

    for idx, item in enumerate(id_list, start=1):
        oai_id = item["identifier"]
        datestamp = item.get("datestamp")
        status = item.get("status")
        if status == "deleted":
            logging.info(f"[{idx}/{total}] Törölt rekord (OAI) -> kihagyva: {oai_id}")
            continue

        eprintid = extract_numeric_eprintid(oai_id)
        logging.info(f"[{idx}/{total}] Feldolgozás: {oai_id} (eprintid={eprintid if eprintid is not None else 'n/a'})")

        xml_text, source_label = try_fetch_full_xml(root, oai_base, oai_id, eprintid)
        if not xml_text:
            logging.warning(f"    [Figyelem] Nem sikerült XML-t szerezni ehhez: {oai_id}")
            continue

        # flatten
        flat = {}
        try:
            flat = flatten_xml(xml_text)
        except Exception as e:
            logging.warning(f"    [Figyelem] XML laposítási hiba ({e}). Tovább a következőre.")
            continue

        # kiegészítő mezők
        flat["oai_identifier"] = oai_id
        flat["oai_datestamp"] = datestamp or ""
        flat["xml_source"] = source_label
        flat["eprintid"] = str(eprintid) if eprintid is not None else ""
        # visszakereshető forrás URL (ha volt direkt)
        if source_label.startswith("id/eprint"):
            flat["source_url"] = f"{root}/id/eprint/{eprintid}.xml" if eprintid is not None else ""
        elif source_label.startswith("cgi/export"):
            if eprintid is not None:
                if "eprints" in source_label:
                    flat["source_url"] = f"{root}/cgi/export/eprint/{eprintid}/XML/eprints"
                else:
                    flat["source_url"] = f"{root}/cgi/export/eprint/{eprintid}/XML"
            else:
                flat["source_url"] = ""
        elif source_label.startswith("OAI GetRecord"):
            # csak reprodukálhatóság kedvéért
            prefix = source_label[source_label.find("(")+1:source_label.find(")")] if "(" in source_label else "oai_dc"
            q = urlencode({"verb": "GetRecord", "identifier": oai_id, "metadataPrefix": prefix})
            flat["source_url"] = f"{oai_base}?{q}"
        else:
            flat["source_url"] = ""

        rows.append(flat)

        # státusz soronként
        now = time.time()
        elapsed = now - started
        pct = (idx / total) * 100.0
        eta = (elapsed / idx) * (total - idx) if idx > 0 else 0
        logging.info(f"    Haladás: {idx}/{total} ({pct:.1f}%), eltelt: {elapsed/60:.1f} perc, becsült hátra: {eta/60:.1f} perc")

        # szerver kímélése
        time.sleep(args.pause)

    if not rows:
        logging.error("Egy rekordot sem sikerült sikeresen kinyerni.")
        sys.exit(5)

    # 3) XLSX mentés
    ts = datetime.now().strftime("%Y%m%d-%H%M")
    host = urlsplit(root).netloc.replace(":", "_")
    outfile = f"export-{host}-{ts}.xlsx"

    try:
        write_xlsx(rows, outfile)
    except Exception as e:
        logging.error(f"XLSX írási hiba: {e}")
        logging.error("Ellenőrizd, hogy az 'openpyxl' telepítve van-e: pip install openpyxl")
        sys.exit(6)

    logging.info("Minden kész! 🎉")
    logging.info(f"Kimeneti fájl: {outfile}")

if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        print("\n[MEGSZAKÍTVA] Felhasználó megszakította a futást.", file=sys.stderr)
        sys.exit(130)
