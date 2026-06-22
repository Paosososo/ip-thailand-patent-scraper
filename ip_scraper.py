"""
Scraper for IP Thailand's patent/petty-patent publication search:
https://patentpub.ipthailand.go.th/_AppPublic/PublicDocument.aspx

The page is an ASP.NET WebForms UpdatePanel. Searching and paging both happen
via async postbacks that return a partial ("delta") response instead of a
full HTML page. This script drives that protocol directly with `requests`
(no browser needed) and writes the results table to an Excel file.

Usage:
    python ip_scraper.py --from 01/01/2025 --to 31/12/2025 -o result.xlsx
    python ip_scraper.py --from 01/06/2025 --to 30/06/2025 --type design -o designs.xlsx
    python ip_scraper.py --help
"""
import argparse
import re
import sys
import time
from datetime import datetime

import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.utils import get_column_letter

BASE_URL = "https://patentpub.ipthailand.go.th/_AppPublic/PublicDocument.aspx"
SEARCH_TARGET = "ctl00$contentMain$lnbSearch"
NEXT_TARGET = "ctl00$contentMain$gvMain$ctl01$ctl05"
UPDATE_PANEL = "ctl00$contentMain$updMain"
PATTYPE_MAP = {"patent": "rdoPat", "design": "rdoDes", "petty": "rdoPep"}

COLUMNS = [
    ("no", "ลำดับ"),
    ("app_no", "เลขที่คำขอ"),
    ("app_date", "วันที่ยื่นคำขอ"),
    ("public_no", "เลขที่ประกาศ"),
    ("public_date", "วันที่ประกาศ"),
    ("title", "ชื่อการประดิษฐ์"),
    ("book_year", "เล่ม/ปีที่ประกาศ"),
    ("applicant", "ผู้ขอ"),
    ("doc_url", "ลิงก์เอกสาร"),
]


def to_thai_date(ddmmyyyy: str) -> str:
    """Convert a Gregorian dd/mm/yyyy string to the site's 'dd / mm / yyyy'
    Buddhist-era format used by its date pickers."""
    d = datetime.strptime(ddmmyyyy.strip(), "%d/%m/%Y")
    return f"{d.day:02d} / {d.month:02d} / {d.year + 543}"


def get_hidden(name: str, text: str):
    m = re.search(re.escape(name) + r"\|([^|]*)\|", text)
    return m.group(1) if m else None


def extract_initial(name: str, html: str) -> str:
    m = re.search(r'id="%s"[^>]*value="([^"]*)"' % re.escape(name), html)
    return m.group(1) if m else ""


class PatentPubSession:
    def __init__(self, delay: float = 1.0, retries: int = 3):
        self.session = requests.Session()
        self.session.headers.update({
            "User-Agent": (
                "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
                "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0 Safari/537.36"
            )
        })
        self.delay = delay
        self.retries = retries
        self.viewstate = ""
        self.viewstategen = ""
        self.eventvalidation = ""

    def load(self):
        r = self.session.get(BASE_URL, timeout=30)
        r.raise_for_status()
        html = r.text
        self.viewstate = extract_initial("__VIEWSTATE", html)
        self.viewstategen = extract_initial("__VIEWSTATEGENERATOR", html)
        self.eventvalidation = extract_initial("__EVENTVALIDATION", html)

    def _postback(self, event_target: str, extra_fields: dict) -> str:
        data = dict(extra_fields)
        data.update({
            "ctl00$scriptMain": f"{UPDATE_PANEL}|{event_target}",
            "__EVENTTARGET": event_target,
            "__EVENTARGUMENT": "",
            "__VIEWSTATE": self.viewstate,
            "__VIEWSTATEGENERATOR": self.viewstategen,
            "__EVENTVALIDATION": self.eventvalidation,
            "__ASYNCPOST": "true",
        })
        headers = {
            "X-MicrosoftAjax": "Delta=true",
            "X-Requested-With": "XMLHttpRequest",
            "Referer": BASE_URL,
            "Content-Type": "application/x-www-form-urlencoded; charset=UTF-8",
        }

        last_err = None
        for attempt in range(1, self.retries + 1):
            try:
                r = self.session.post(BASE_URL, data=data, headers=headers, timeout=30)
                r.raise_for_status()
                text = r.text
                vs = get_hidden("__VIEWSTATE", text)
                vsg = get_hidden("__VIEWSTATEGENERATOR", text)
                ev = get_hidden("__EVENTVALIDATION", text)
                if vs is None or ev is None:
                    raise RuntimeError("Could not find updated viewstate/eventvalidation in response")
                self.viewstate, self.viewstategen, self.eventvalidation = vs, vsg, ev

                si = text.find("updatePanel|contentMain_updMain|")
                if si == -1:
                    raise RuntimeError("updatePanel content not found in response")
                si += len("updatePanel|contentMain_updMain|")
                ei = text.find("|0|hiddenField|__EVENTTARGET|")
                if ei == -1:
                    ei = len(text)
                return text[si:ei]
            except (requests.RequestException, RuntimeError) as e:
                last_err = e
                if attempt < self.retries:
                    time.sleep(self.delay * attempt)
        raise RuntimeError(f"Postback to {event_target} failed after {self.retries} attempts: {last_err}")

    def search(self, filters: dict) -> str:
        return self._postback(SEARCH_TARGET, filters)

    def next_page(self, filters: dict) -> str:
        return self._postback(NEXT_TARGET, filters)


def parse_page(content: str):
    """Returns (rows, total_count, has_next)."""
    soup = BeautifulSoup(content, "lxml")
    table = soup.find("table", id="contentMain_gvMain")
    if table is None:
        return [], 0, False

    total = 0
    m = re.search(r"of\s+(\d+)\s*<", content)
    if m:
        total = int(m.group(1))

    tbody = table.find("tbody")
    rows = []
    if tbody:
        for tr in tbody.find_all("tr"):
            tds = tr.find_all("td")
            if len(tds) < 9:
                continue
            link = tds[8].find("a")
            doc_url = ""
            if link and link.get("href"):
                doc_url = requests.compat.urljoin(BASE_URL, link["href"])
            rows.append({
                "no": tds[0].get_text(strip=True),
                "app_no": tds[1].get_text(strip=True),
                "app_date": tds[2].get_text(strip=True),
                "public_no": tds[3].get_text(strip=True),
                "public_date": tds[4].get_text(strip=True),
                "title": tds[5].get_text(" ", strip=True),
                "book_year": tds[6].get_text(strip=True),
                "applicant": tds[7].get_text(" ", strip=True),
                "doc_url": doc_url,
            })

    has_next = False
    tfoot = table.find("tfoot")
    if tfoot:
        for a in tfoot.find_all("a"):
            if "doPostBack" in (a.get("href") or "") and "ctl05" in a["href"]:
                has_next = True
                break

    return rows, total, has_next


def build_filters(args) -> dict:
    return {
        "ctl00$contentMain$PATTAG": "rdoPublic",
        "ctl00$contentMain$PATTYPE": PATTYPE_MAP[args.type],
        "ctl00$contentMain$tdmSPublicFrom$txtDate": to_thai_date(args.date_from),
        "ctl00$contentMain$tdmSPublicTo$txtDate": to_thai_date(args.date_to),
        "ctl00$contentMain$tdmSSubmitFrom$txtDate": "",
        "ctl00$contentMain$tdmSSubmitTo$txtDate": "",
        "ctl00$contentMain$txtSBookNo": args.book_no or "",
        "ctl00$contentMain$txtSYearNo": args.year_no or "",
        "ctl00$contentMain$txtSAppNo": args.app_no or "",
        "ctl00$contentMain$txtSPublicNo": args.public_no or "",
        "ctl00$contentMain$txtSApplicant": args.applicant or "",
        "ctl00$contentMain$txtSAgent": args.agent or "",
        "ctl00$contentMain$txtSName": args.name or "",
        "ctl00$contentMain$hdfCatId": "",
    }


def save_excel(rows, output_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Results"
    ws.append([label for _, label in COLUMNS])
    for row in rows:
        ws.append([row.get(key, "") for key, _ in COLUMNS])
    for i, (key, label) in enumerate(COLUMNS, start=1):
        width = max(12, min(60, max([len(label)] + [len(str(r.get(key, ""))) for r in rows], default=12) + 2))
        ws.column_dimensions[get_column_letter(i)].width = width
    ws.freeze_panes = "A2"
    wb.save(output_path)


def main():
    parser = argparse.ArgumentParser(
        description="Scrape patent/petty-patent publication announcements from IP Thailand into an Excel file."
    )
    parser.add_argument("--from", dest="date_from", required=True, help="ช่วงวันที่ประกาศโฆษณา เริ่มต้น (dd/mm/yyyy, ค.ศ.)")
    parser.add_argument("--to", dest="date_to", required=True, help="ช่วงวันที่ประกาศโฆษณา สิ้นสุด (dd/mm/yyyy, ค.ศ.)")
    parser.add_argument("--type", choices=["patent", "design", "petty"], default="patent",
                         help="ประเภท: patent=สิทธิบัตรการประดิษฐ์ (default), design=สิทธิบัตรการออกแบบ, petty=อนุสิทธิบัตร")
    parser.add_argument("--applicant", help="ชื่อผู้ขอ (filter)")
    parser.add_argument("--agent", help="ชื่อตัวแทน (filter)")
    parser.add_argument("--name", help="ชื่อการประดิษฐ์ (filter)")
    parser.add_argument("--book-no", help="เล่มที่ (filter)")
    parser.add_argument("--year-no", help="ปีที่ (filter)")
    parser.add_argument("--app-no", help="เลขที่คำขอ (filter)")
    parser.add_argument("--public-no", help="เลขที่ประกาศ (filter)")
    parser.add_argument("-o", "--output", default="patent_results.xlsx", help="ไฟล์ Excel ปลายทาง")
    parser.add_argument("--max-pages", type=int, default=0, help="จำกัดจำนวนหน้า (0 = ไม่จำกัด)")
    parser.add_argument("--delay", type=float, default=1.0, help="หน่วงเวลาระหว่างคำขอ (วินาที)")
    args = parser.parse_args()

    filters = build_filters(args)

    sess = PatentPubSession(delay=args.delay)
    print("Loading search page...")
    sess.load()

    print(f"Searching: {args.date_from} - {args.date_to} (type={args.type})...")
    content = sess.search(filters)
    rows, total, has_next = parse_page(content)

    all_rows = list(rows)
    print(f"Total records reported by site: {total or 'unknown'}")
    print(f"Page 1: {len(rows)} rows (running total: {len(all_rows)})")

    page = 1
    while has_next:
        if args.max_pages and page >= args.max_pages:
            print(f"Reached --max-pages limit ({args.max_pages}); stopping.")
            break
        time.sleep(args.delay)
        page += 1
        content = sess.next_page(filters)
        rows, _, has_next = parse_page(content)
        if not rows:
            break
        all_rows.extend(rows)
        print(f"Page {page}: {len(rows)} rows (running total: {len(all_rows)})")

    if not all_rows:
        print("No results found for the given criteria.")
        sys.exit(0)

    save_excel(all_rows, args.output)
    print(f"Saved {len(all_rows)} rows to {args.output}")


if __name__ == "__main__":
    main()
