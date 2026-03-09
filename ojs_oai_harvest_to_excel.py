# -*- coding: utf-8 -*-
"""
MATE OJS → OAI-PMH betakarító egy Excelbe.
- Minden megadott folyóirat összes elérhető cikkét kigyűjti.
- Az első oszlop a folyóirat címe.
- A DOI külön oszlopban szerepel.
- Kinyer cikk- és (ha lelhető) PDF-URL-t is.

Használat:
    python ojs_oai_harvest_to_excel.py

Kimenet:
    mate_ojs_oai_export.xlsx

Előfeltételek:
    pip install requests pandas openpyxl beautifulsoup4 lxml
"""

import re
import sys
import time
import html
from urllib.parse import urljoin
import requests
from bs4 import BeautifulSoup
import pandas as pd
from xml.etree import ElementTree as ET

# --- Beállítások -------------------------------------------------------------

JOURNAL_URLS = [
    "https://journal.uni-mate.hu/index.php/4D/en",
    "https://journal.uni-mate.hu/index.php/aak/en",
    "https://journal.uni-mate.hu/index.php/acr/en",
    "https://journal.uni-mate.hu/index.php/arr/en",
    "https://journal.uni-mate.hu/index.php/asc/en",
    "https://journal.uni-mate.hu/index.php/aweth/en",
    "https://journal.uni-mate.hu/index.php/akk/en",
    "https://journal.uni-mate.hu/index.php/artcadia/en",
    "https://journal.uni-mate.hu/index.php/columella",
    "https://journal.uni-mate.hu/index.php/cie/en",
    "https://journal.uni-mate.hu/index.php/etm/en",
    "https://journal.uni-mate.hu/index.php/ett/en",
    "https://journal.uni-mate.hu/index.php/gfa/en",
    "https://journal.uni-mate.hu/index.php/hus/en",
    "https://journal.uni-mate.hu/index.php/jcegi/en",
    "https://journal.uni-mate.hu/index.php/trainingandpractice/en",
    "https://journal.uni-mate.hu/index.php/rbs",
    "https://journal.uni-mate.hu/index.php/stm/en",
    "https://journal.uni-mate.hu/index.php/szsz/en",
    "https://journal.uni-mate.hu/index.php/tl/en",
]

# Kérések közti rövid pihenő a kiszolgáló kímélése érdekében (másodperc)
REQUEST_SLEEP = 0.2

# DOI felismerő: 10.<prefix>/<suffix> ill. doi.org-os linkekből is kinyer
DOI_REGEX = re.compile(
    r"(10\.\d{4,9}/[^\s\"<>]+)", re.IGNORECASE
)

HTTP_TIMEOUT = 30


# --- Segédfüggvények ---------------------------------------------------------

def clean_base(url: str) -> str:
    url = url.strip()
    # eltávolítjuk a nyelvi suffixet (/en, /hu, stb.), ha a végén van
    if url.endswith("/en") or url.endswith("/hu"):
        url = url.rsplit("/", 1)[0]
    # gondoskodunk az utolsó "/"-ról
    if not url.endswith("/"):
        url += "/"
    return url


def guess_oai_base(journal_url: str) -> str:
    base = clean_base(journal_url)
    # OJS általában <journal>/oai
    return urljoin(base, "oai")


def fetch_journal_title(journal_url: str) -> str:
    """
    Megpróbálja kiolvasni a folyóirat címét a HTML-ből (og:site_name vagy <title>).
    Ha nem sikerül, visszatér a path utolsó szegmensével.
    """
    try:
        resp = requests.get(journal_url, timeout=HTTP_TIMEOUT, headers={"User-Agent": "oai-harvester/1.0"})
        if resp.ok:
            soup = BeautifulSoup(resp.text, "lxml")
            og = soup.find("meta", attrs={"property": "og:site_name"})
            if og and og.get("content"):
                return og["content"].strip()
            title = soup.find("title")
            if title and title.text:
                return title.text.strip()
    except Exception:
        pass
    # fallback: utolsó path elem
    tail = journal_url.strip("/").split("/")[-1]
    return tail


def get_texts(elem, tag, ns):
    return [t.strip() for t in elem.findall(f".//{ns}{tag}") if (t.text or "").strip()]


def extract_doi(strings):
    """
    Végigmegy több szövegmezőn (identifier, relation, description, stb.),
    és visszaadja az első felismerhető DOI-t normalizált formában (prefix nélkül).
    """
    for s in strings:
        if not s:
            continue
        s_unesc = html.unescape(s)
        # Ha doi.org/linkből jön:
        m = DOI_REGEX.search(s_unesc)
        if m:
            doi = m.group(1)
            # vágjuk le a zárójeleket/pontokat a végéről (gyakran előfordul)
            doi = doi.rstrip(").,;]")
            return doi
    return ""


def extract_urls(identifiers):
    """
    A dc:identifier mezőkből megpróbál cikk URL-t és PDF URL-t kiválasztani.
    - PDF: ami .pdf-re végződik, vagy 'view'/'download' + '.pdf'
    - Cikk: ami http(s) és journal.uni-mate.hu-s, preferálva az /article/ vagy /view/ linkeket
    """
    article_url = ""
    pdf_url = ""

    http_ids = [i for i in identifiers if i and i.startswith("http")]
    # PDF
    for i in http_ids:
        low = i.lower()
        if low.endswith(".pdf") or ".pdf?" in low:
            pdf_url = i
            break
        if ("/download/" in low or "/view/" in low) and (".pdf" in low):
            pdf_url = i
            break

    # Cikk URL preferencia
    preferred = [i for i in http_ids if ("/article/" in i.lower() or "/view/" in i.lower())]
    if preferred:
        article_url = preferred[0]
    elif http_ids:
        article_url = http_ids[0]

    return article_url, pdf_url


def oai_list_records(base_url: str, metadata_prefix: str = "oai_dc"):
    """
    Generator: végigmegy az összes rekordot a ListRecords hívással.
    Kezeli a resumptionToken-t.
    """
    params = {"verb": "ListRecords", "metadataPrefix": metadata_prefix}
    session = requests.Session()
    session.headers.update({"User-Agent": "oai-harvester/1.0"})

    while True:
        r = session.get(base_url, params=params, timeout=HTTP_TIMEOUT)
        r.raise_for_status()
        xml = r.text
        root = ET.fromstring(xml)

        # Névterek
        ns_oai = "{http://www.openarchives.org/OAI/2.0/}"
        ns_dc = "{http://purl.org/dc/elements/1.1/}"

        # Hibák?
        error = root.find(f".//{ns_oai}error")
        if error is not None:
            code = error.attrib.get("code", "")
            msg = (error.text or "").strip()
            raise RuntimeError(f"OAI error: {code} - {msg}")

        for rec in root.findall(f".//{ns_oai}record"):
            header = rec.find(f"{ns_oai}header")
            if header is None or header.find(f"{ns_oai}identifier") is None:
                continue
            oai_id = (header.find(f"{ns_oai}identifier").text or "").strip()
            datestamp = (header.find(f"{ns_oai}datestamp").text or "").strip()
            set_specs = [s.text.strip() for s in header.findall(f"{ns_oai}setSpec") if s.text]

            md = rec.find(f"{ns_oai}metadata")
            dc = md.find(f".//{ns_dc}dc") if md is not None else None
            if dc is None:
                # nincs metadata, de adjuk vissza a fejléccel
                yield {
                    "oai_identifier": oai_id,
                    "datestamp": datestamp,
                    "setSpecs": set_specs,
                    "dc": None
                }
                continue

            # DC mezők
            def texts(tag):
                return [t.strip() for t in dc.findall(f"{ns_dc}{tag}") if (t.text or "").strip()]

            titles = texts("title")
            creators = texts("creator")
            contributors = texts("contributor")
            publisher = texts("publisher")
            source = texts("source")
            date = texts("date")
            typ = texts("type")
            fmt = texts("format")
            lang = texts("language")
            rights = texts("rights")
            subject = texts("subject")
            description = texts("description")
            identifiers = texts("identifier")
            relations = texts("relation")

            doi = extract_doi(identifiers + relations + description)
            article_url, pdf_url = extract_urls(identifiers)

            yield {
                "oai_identifier": oai_id,
                "datestamp": datestamp,
                "setSpecs": set_specs,
                "titles": titles,
                "creators": creators,
                "contributors": contributors,
                "publisher": publisher,
                "source": source,
                "date": date,
                "type": typ,
                "format": fmt,
                "language": lang,
                "rights": rights,
                "subject": subject,
                "description": description,
                "identifiers": identifiers,
                "relations": relations,
                "doi": doi,
                "article_url": article_url,
                "pdf_url": pdf_url,
            }

        # resumptionToken?
        rt = root.find(f".//{ns_oai}resumptionToken")
        if rt is not None and (rt.text or "").strip():
            params = {"verb": "ListRecords", "resumptionToken": rt.text.strip()}
            time.sleep(REQUEST_SLEEP)
            continue
        break


# --- Fő futás ----------------------------------------------------------------

def main():
    rows = []

    for j_url in JOURNAL_URLS:
        base_page = clean_base(j_url)
        oai_base = guess_oai_base(j_url)
        journal_title = fetch_journal_title(base_page)

        print(f"[INFO] Folyóirat: {journal_title}  |  OAI: {oai_base}")
        try:
            for rec in oai_list_records(oai_base, metadata_prefix="oai_dc"):
                # Többértékű DC mezőket pontosvesszővel ill. sortöréssel egyesítünk
                def join_list(v):
                    if not v:
                        return ""
                    return "; ".join(v)

                rows.append({
                    "Folyóirat címe": journal_title,
                    "Folyóirat URL": base_page.rstrip("/"),
                    "OAI bázis": oai_base,
                    "OAI azonosító": rec.get("oai_identifier", ""),
                    "Datestamp": rec.get("datestamp", ""),
                    "SetSpecs": "; ".join(rec.get("setSpecs", []) or []),
                    "Cím": join_list(rec.get("titles")),
                    "Szerzők": join_list(rec.get("creators")),
                    "Közreműködők": join_list(rec.get("contributors")),
                    "Kiadó": join_list(rec.get("publisher")),
                    "Forrás": join_list(rec.get("source")),
                    "Dátum": join_list(rec.get("date")),
                    "Típus": join_list(rec.get("type")),
                    "Formátum": join_list(rec.get("format")),
                    "Nyelv": join_list(rec.get("language")),
                    "Jogok": join_list(rec.get("rights")),
                    "Tárgyszavak": join_list(rec.get("subject")),
                    "Leírás": join_list(rec.get("description")),
                    "Azonosítók (DC)": join_list(rec.get("identifiers")),
                    "Kapcsolatok (DC)": join_list(rec.get("relations")),
                    "DOI": rec.get("doi", ""),
                    "Cikk URL": rec.get("article_url", ""),
                    "PDF URL": rec.get("pdf_url", ""),
                })
            time.sleep(REQUEST_SLEEP)
        except requests.HTTPError as e:
            print(f"[HIBA] HTTP hiba: {e} @ {oai_base}", file=sys.stderr)
        except Exception as e:
            print(f"[HIBA] {e} @ {oai_base}", file=sys.stderr)

    if not rows:
        print("[FIGYELEM] Nem találtam rekordokat.")
        return

    df = pd.DataFrame(rows)

    # Oszlop sorrend fixálása: a folyóirat címe legyen az első
    desired_order = [
        "Folyóirat címe", "Folyóirat URL", "OAI bázis",
        "OAI azonosító", "Datestamp", "SetSpecs",
        "Cím", "Szerzők", "Közreműködők", "Kiadó",
        "Forrás", "Dátum", "Típus", "Formátum", "Nyelv",
        "Jogok", "Tárgyszavak", "Leírás",
        "Azonosítók (DC)", "Kapcsolatok (DC)",
        "DOI", "Cikk URL", "PDF URL"
    ]
    # Ha valami hiányozna (hibatűrés):
    cols = [c for c in desired_order if c in df.columns] + [c for c in df.columns if c not in desired_order]
    df = df[cols]

    out_path = "mate_ojs_oai_export.xlsx"
    df.to_excel(out_path, index=False)
    print(f"[OK] Mentve: {out_path}  (rekordok: {len(df)})")


if __name__ == "__main__":
    main()
