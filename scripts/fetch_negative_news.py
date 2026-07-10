#!/usr/bin/env python3

import argparse
import csv
import json
import re
import sys
import zipfile
from datetime import date, datetime, timedelta
from typing import Any, Optional
from urllib.error import HTTPError, URLError
from urllib.parse import quote_plus
from urllib.request import Request, urlopen

API_URL = "https://165dashboard.tw/CIB_DWS_API/api/CaseSummary/GetCaseSummaryList"
DEFAULT_KEYWORDS = ["洗錢", "吸金", "人頭戶", "貸款代辦", "詐貸", "代辦業者"]
OUTPUT_HEADERS = ["發布日期", "標題", "關鍵字", "地區", "原文摘要", "來源網址"]


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Fetch 165 dashboard keyword search results.")
    parser.add_argument("--keyword", help="Single keyword to fetch.")
    parser.add_argument("--keywords", help="Comma-separated keyword list. Overrides defaults.")
    parser.add_argument("--output", default="每週負面新聞_打詐儀表板_明細.xlsx", help="XLSX output path.")
    parser.add_argument("--page-size", type=int, default=100, help="Page size for API pagination.")
    parser.add_argument("--limit", type=int, help="Limit the total number of output rows.")
    parser.add_argument("--start-date", help="Inclusive start date in YYYY-MM-DD. Defaults to 30 days ago.")
    parser.add_argument("--end-date", help="Inclusive end date in YYYY-MM-DD. Defaults to today.")
    return parser.parse_args()


def iso_date(value: str) -> str:
    try:
        dt = datetime.fromisoformat(value.replace("Z", "+00:00"))
    except ValueError:
        return ""
    return f"{dt.year:04d}-{dt.month:02d}-{dt.day:02d}"


def roc_date(value: str) -> str:
    try:
        dt = datetime.fromisoformat(value.replace("Z", "+00:00"))
    except ValueError:
        return ""
    return f"{dt.year - 1911:03d}-{dt.month:02d}-{dt.day:02d}"


def default_date_range() -> tuple[str, str]:
    end = date.today()
    start = end - timedelta(days=30)
    return start.isoformat(), end.isoformat()


def post_json(url: str, payload: dict[str, Any]) -> dict[str, Any]:
    data = json.dumps(payload).encode("utf-8")
    req = Request(url, data=data, headers={"Content-Type": "application/json", "Accept": "application/json"}, method="POST")
    with urlopen(req, timeout=60) as resp:
        return json.load(resp)


def fetch_page(keyword: str, page_index: int, page_size: int) -> dict[str, Any]:
    payload = {
        "UsingPaging": True,
        "NumberOfPerPage": page_size,
        "SortOrderInfos": [{"SortField": "CaseDate", "SortOrder": "DESC"}],
        "CityId": None,
        "CaseDate": None,
        "SearchTermInfos": [],
        "Keyword": keyword,
        "PageIndex": page_index,
    }
    return post_json(API_URL, payload)


def build_row(item: dict[str, Any], keyword: str) -> dict[str, str]:
    return {
        "發布日期": roc_date(item.get("CaseDate") or ""),
        "標題": item.get("CaseTitle") or "",
        "關鍵字": keyword,
        "地區": item.get("CityName") or "",
        "原文摘要": item.get("Summary") or "",
        "來源網址": f"https://165dashboard.tw/key-word-search?keyWord={quote_plus(keyword)}&type=CityCase&typeArr=CityCase",
    }


def fetch_all(keyword: str, page_size: int, start_date: str, end_date: str, limit: Optional[int] = None) -> list[dict[str, str]]:
    rows: list[dict[str, str]] = []
    page_index = 1
    while True:
        result = fetch_page(keyword, page_index, page_size)
        detail = result.get("body", {}).get("Detail", []) or []
        for item in detail:
            case_date = iso_date(item.get("CaseDate") or "")
            if case_date and not (start_date <= case_date <= end_date):
                continue
            row = build_row(item, keyword)
            if row:
                rows.append(row)
            if limit is not None and len(rows) >= limit:
                return rows[:limit]
        if not detail or len(detail) < page_size:
            break
        page_index += 1
    return rows


def write_xlsx(path: str, rows: list[dict[str, str]]) -> None:
    def esc(text: str) -> str:
        return (
            text.replace("&", "&amp;")
            .replace("<", "&lt;")
            .replace(">", "&gt;")
            .replace('"', "&quot;")
            .replace("'", "&apos;")
        )

    def cell(ref: str, value: str) -> str:
        return f'<c r="{ref}" t="inlineStr"><is><t>{esc(value)}</t></is></c>'

    def col_name(n: int) -> str:
        name = ""
        while n:
            n, rem = divmod(n - 1, 26)
            name = chr(65 + rem) + name
        return name

    sheet_rows = []
    all_values = [OUTPUT_HEADERS] + [[row.get(h, "") for h in OUTPUT_HEADERS] for row in rows]
    for row_idx, values in enumerate(all_values, start=1):
        cells = [cell(f"{col_name(col_idx)}{row_idx}", str(value)) for col_idx, value in enumerate(values, start=1)]
        sheet_rows.append(f'<row r="{row_idx}">{"".join(cells)}</row>')

    worksheet_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        f"<sheetData>{''.join(sheet_rows)}</sheetData>"
        "</worksheet>"
    )
    workbook_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        '<sheets><sheet name="165" sheetId="1" r:id="rId1"/></sheets>'
        "</workbook>"
    )
    workbook_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
        'Target="worksheets/sheet1.xml"/>'
        '<Relationship Id="rId2" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" '
        'Target="styles.xml"/>'
        "</Relationships>"
    )
    root_rels_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
        'Target="xl/workbook.xml"/>'
        "</Relationships>"
    )
    content_types_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/worksheets/sheet1.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '<Override PartName="/xl/styles.xml" '
        'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
        "</Types>"
    )
    styles_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<fonts count="1"><font><sz val="11"/><color theme="1"/><name val="Calibri"/>'
        '<family val="2"/><scheme val="minor"/></font></fonts>'
        '<fills count="1"><fill><patternFill patternType="none"/></fill></fills>'
        '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>'
        '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
        "</styleSheet>"
    )

    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types_xml)
        zf.writestr("_rels/.rels", root_rels_xml)
        zf.writestr("xl/workbook.xml", workbook_xml)
        zf.writestr("xl/_rels/workbook.xml.rels", workbook_rels_xml)
        zf.writestr("xl/worksheets/sheet1.xml", worksheet_xml)
        zf.writestr("xl/styles.xml", styles_xml)


def main() -> int:
    args = parse_args()
    default_start, default_end = default_date_range()
    start_date = args.start_date or default_start
    end_date = args.end_date or default_end
    keywords = [args.keyword] if args.keyword else [k.strip() for k in args.keywords.split(",")] if args.keywords else DEFAULT_KEYWORDS
    keywords = [k for k in keywords if k]
    all_rows: list[dict[str, str]] = []
    for keyword in keywords:
        rows = fetch_all(keyword, args.page_size, start_date, end_date, args.limit)
        all_rows.extend(rows)
        print(f'Fetched {len(rows)} rows for keyword "{keyword}".', file=sys.stderr)
        if args.limit is not None and len(all_rows) >= args.limit:
            all_rows = all_rows[:args.limit]
            break
    write_xlsx(args.output, all_rows)
    print(f"Wrote {len(all_rows)} rows to {args.output}.", file=sys.stderr)
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except HTTPError as e:
        print(f"HTTPError: {e.code} {e.reason}", file=sys.stderr)
        raise SystemExit(1)
    except URLError as e:
        print(f"URLError: {e.reason}", file=sys.stderr)
        raise SystemExit(1)
