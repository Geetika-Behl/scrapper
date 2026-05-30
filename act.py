import requests
from bs4 import BeautifulSoup
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

import json
import time
import re
import os

EXCEL_FILE = "IT_Section_2025_Links.xlsx"
SHEET_NAME = "Sheet1 (1)"
LINK_COLUMN = 4

CHECKPOINT_FILE = "checkpoint_selenium.json"
DELAY_SECONDS = 0.5

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/120.0.0.0 Safari/537.36"
    ),
    "Accept": "text/html,application/xhtml+xml",
    "Accept-Language": "en-US,en;q=0.9",
}

METADATA_TABLE_KEYWORDS = {"section number", "chapter", "act", "year"}


def clean_full_text(text: str) -> str:
    text = re.sub(r"\s+", " ", text).strip()

    match = re.search(
        r'(?<!\()(?<!\w)(\d{1,4})\.\s+[\u201c\u2018\"\(A-Z]',
        text,
    )
    if match:
        text = text[match.start():]

    return text.strip()


def extract_full_content(url: str) -> dict:
    full_data = {
        "full_text":  "",
        "subsections": [],
        "tables": [],
        "footnotes": "",
        "chapter": "",
        "title": "",
    }

    try:
        resp = requests.get(url, headers=HEADERS, timeout=20)
        resp.raise_for_status()
        soup = BeautifulSoup(resp.text, "html.parser")

        for tag in soup(["script", "style", "nav", "footer"]):
            tag.decompose()

        site_headers = soup.find_all("header")
        if site_headers:
            site_headers[0].decompose()   

        main = (
            soup.find(id="main-content")
            or soup.find("main")
            or soup.find(class_="portlet-body")
            or soup.find("article")
            or soup.body
        )

        if not main:
            full_data["full_text"] = "[Error: no main content found]"
            return full_data

        for table in main.find_all("table"):
            cells_text = [
                td.get_text(strip=True).lower()
                for td in table.find_all(["td", "th"])
            ]
            joined = " ".join(cells_text)
            has_all_meta = all(kw in joined for kw in METADATA_TABLE_KEYWORDS)
            if has_all_meta and len(cells_text) <= 20:
                table.decompose()
                break  
        chapter_tag = main.find(
            string=re.compile(r"CHAPTER\s+[IVX\d]+", re.I)
        )
        if chapter_tag:
            full_data["chapter"] = chapter_tag.strip()

        h1 = main.find("h1")
        if h1:
            full_data["title"] = h1.get_text(strip=True)

        if full_data["title"]:
            title_key = re.sub(r"\s+", " ", full_data["title"]).strip().lower()
            count = 0
            for tag in main.find_all(["h1", "h2", "h3"]):
                t = re.sub(r"\s+", " ", tag.get_text(strip=True)).strip().lower()
                if t == title_key:
                    count += 1
                    if count > 1:       # keep first, remove subsequent copies
                        tag.decompose()

        for bc in main.find_all(class_=re.compile(r"breadcrumb", re.I)):
            bc.decompose()

        raw_text = main.get_text(separator="\n", strip=True)
        full_text = clean_full_text(raw_text)
        full_data["full_text"] = full_text

        sub_pattern = re.compile(
            r"(?<!\w)"
            r"(\(\d+[A-Za-z]?\)|\([a-z]{1,4}\)|\([ivxIVX]+\))"
            r"\s+(.+?)(?=(?:\(\d+[A-Za-z]?\)|\([a-z]{1,4}\)|\([ivxIVX]+\))|\Z)",
            re.DOTALL,
        )
        subsections = []
        for m in sub_pattern.finditer(full_text):
            sub_id   = m.group(1).strip()
            sub_text = re.sub(r"\s+", " ", m.group(2).strip())
            if sub_text and len(sub_text) > 5:
                subsections.append({"id": sub_id, "text": sub_text})
        full_data["subsections"] = subsections

        for table in main.find_all("table"):
            rows = []
            for tr in table.find_all("tr"):
                cells = [
                    td.get_text(strip=True)
                    for td in tr.find_all(["td", "th"])
                ]
                if any(cells):
                    rows.append(cells)
            if rows:
                full_data["tables"].append(rows)

        fn = (
            soup.find(id=re.compile(r"footnote", re.I))
            or soup.find(class_=re.compile(r"footnote", re.I))
        )
        if fn:
            full_data["footnotes"] = fn.get_text(" ", strip=True)

    except requests.HTTPError as e:
        full_data["full_text"] = f"[HTTP Error: {e.response.status_code}]"
    except Exception as e:
        full_data["full_text"] = f"[Error: {e}]"

    return full_data

def load_checkpoint() -> dict:
    if os.path.exists(CHECKPOINT_FILE):
        try:
            with open(CHECKPOINT_FILE, "r", encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            pass
    return {}

def save_checkpoint(data: dict):
    with open(CHECKPOINT_FILE, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)

def main():
    checkpoint = load_checkpoint()
    print(f"Opening Excel: {EXCEL_FILE}")
    wb = load_workbook(EXCEL_FILE)
    ws = wb[SHEET_NAME]

    header_row = 1
    json_col   = 5
    last_col   = ws.max_column

    for col in range(1, last_col + 1):
        if ws.cell(header_row, col).value == "Scraped Data (JSON)":
            json_col = col
            break

    if json_col is None:
        json_col = last_col + 1
        header_cell = ws.cell(header_row, json_col, "Scraped Data (JSON)")
        header_cell.font = Font(name="Arial", bold=True, size=11)
        header_cell.fill = PatternFill("solid", fgColor="1F4E79")
        header_cell.alignment = Alignment(horizontal="center", vertical="top")
        ws.column_dimensions[get_column_letter(json_col)].width = 80
        print(f"Created column 'Scraped Data (JSON)' at {get_column_letter(json_col)}")
    else:
        print(f"Found existing 'Scraped Data (JSON)' at {get_column_letter(json_col)}")

    total_rows = ws.max_row - 1
    done    = 0
    skipped = 0

    for row in range(2, ws.max_row + 1):
        url = ws.cell(row, LINK_COLUMN).value

        if not url or not str(url).startswith("http"):
            print(f"  [Row {row}] No valid URL — skipping")
            skipped += 1
            continue

        url = str(url).strip()

        existing = ws.cell(row, json_col).value
        if existing and (str(existing).startswith("[") or str(existing).startswith("{")):
            print(f"  [Row {row}] Already scraped — skipping")
            skipped += 1
            continue

        if url in checkpoint:
            print(f"  [Row {row}] From checkpoint cache")
            ws.cell(row, json_col).value = json.dumps(
                checkpoint[url], ensure_ascii=False
            )
            done += 1
            continue

        section_name = ws.cell(row, 1).value or f"Row {row}"
        print(f" [{row}/{ws.max_row}] {section_name} → {url} ... ", end="", flush=True)

        full = extract_full_content(url)

        record = {
            "title": full["title"],
            "chapter": full["chapter"],
            "full_text": full["full_text"],
            "subsections": full["subsections"],
            "tables": full["tables"],
        }

        cell           = ws.cell(row, json_col)
        cell.value     = json.dumps(record, ensure_ascii=False)
        cell.font      = Font(name="Courier New", size=9)
        cell.alignment = Alignment(wrap_text=True, vertical="top")

        checkpoint[url] = record
        done += 1
        print(f"✓  ({len(full['full_text'])} chars)")

        if done % 10 == 0:
            wb.save(EXCEL_FILE)
            save_checkpoint(checkpoint)
            print(f"  [Saved — {done} done, {skipped} skipped]")

        time.sleep(DELAY_SECONDS)

    wb.save(EXCEL_FILE)
    save_checkpoint(checkpoint)

    print(f"Done!")
    print(f"Excel updated  → {EXCEL_FILE}")
    print(f"Rows scraped: {done}")
    print(f"Rows skipped: {skipped}")
    print(f"Total rows: {total_rows}")


if __name__ == "__main__":
    main()