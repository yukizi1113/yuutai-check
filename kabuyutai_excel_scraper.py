#!/usr/bin/env python3
"""Scrape kabuyutai monthly benefit details into an Excel sheet.

Designed to run on Google Colab or a local Python environment.

Example:
    python kabuyutai_excel_scraper.py \
        --input-path "C:\\Users\\hp\\Documents\\Investment\\優待\\example.xlsx" \
        --output-path "C:\\Users\\hp\\Documents\\Investment\\優待\\example_3月_output.xlsx" \
        --month 3 \
        --url https://www.kabuyutai.com/yutai/march_taishaku.html
"""

from __future__ import annotations

import argparse
import math
import re
import shutil
from dataclasses import dataclass
from pathlib import Path
from typing import Iterable, Optional
from urllib.parse import urljoin, urlparse

import requests
from bs4 import BeautifulSoup, Tag
from openpyxl import load_workbook
from openpyxl.worksheet.worksheet import Worksheet


USER_AGENT = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
    "AppleWebKit/537.36 (KHTML, like Gecko) "
    "Chrome/134.0.0.0 Safari/537.36"
)
HEADER_ROW = ["コード", "貸借", "上場", "銘柄名", "優待内容", "株価", "制限", "必要株数", "価値", "長期", "月"]

CODE_RE = re.compile(r"[（(]([0-9A-Z]+)[)）]")
MONTH_RE = re.compile(r"(\d{1,2})\s*月")
NUMBER_RE = re.compile(r"\d[\d,]*(?:\.\d+)?")
YEN_RE = re.compile(r"(\d[\d,]*(?:\.\d+)?)\s*円")
POINT_RE = re.compile(r"(\d[\d,]*(?:\.\d+)?)\s*(?:ポイント|point|pt)", re.IGNORECASE)
DEFAULT_MARCH_URL = "https://www.kabuyutai.com/yutai/march_taishaku.html"
DEFAULT_DATA_DIR = Path(r"C:\Users\hp\Documents\Investment\優待")


@dataclass
class BenefitRow:
    shares: Optional[int]
    value: Optional[float]
    long_term: Optional[int]


class KabuyutaiScraper:
    def __init__(self, timeout: int = 30) -> None:
        self.timeout = timeout
        self._sitemap_detail_urls: Optional[list[str]] = None
        self.session = requests.Session()
        self.session.headers.update(
            {
                "User-Agent": USER_AGENT,
                "Accept-Language": "ja,en-US;q=0.9,en;q=0.8",
            }
        )

    def fetch_text(self, url: str) -> str:
        response = self.session.get(url, timeout=self.timeout)
        response.raise_for_status()
        return response.content.decode("utf-8-sig", errors="replace")

    def collect_listing_map(self, root_url: str) -> dict[str, str]:
        page_urls = self._collect_listing_pages(root_url)
        code_to_url: dict[str, str] = {}
        for page_url in page_urls:
            html = self.fetch_text(page_url)
            soup = BeautifulSoup(html, "html.parser")
            for card in soup.select("div.yutai_list div.table_tr"):
                anchor = card.find("a", href=lambda href: isinstance(href, str) and "/kobetu/" in href)
                if not anchor:
                    continue
                card_text = normalize_space(card.get_text(" ", strip=True))
                code = extract_code_from_text(card_text)
                if not code:
                    continue
                code_to_url.setdefault(code, urljoin(page_url, anchor["href"]))
        return code_to_url

    def resolve_missing_detail_urls(self, codes: set[str]) -> dict[str, str]:
        unresolved = {normalize_code(code) for code in codes}
        resolved: dict[str, str] = {}
        if not unresolved:
            return resolved

        for detail_url in self._get_sitemap_detail_urls():
            if not unresolved:
                break
            try:
                html = self.fetch_text(detail_url)
            except Exception:
                continue
            title_match = re.search(r"<title>(.*?)</title>", html, flags=re.IGNORECASE | re.DOTALL)
            title_text = normalize_space(title_match.group(1)) if title_match else ""
            code = extract_code_from_text(title_text)
            if code and code in unresolved:
                resolved[code] = detail_url
                unresolved.remove(code)

        return resolved

    def _collect_listing_pages(self, root_url: str) -> list[str]:
        html = self.fetch_text(root_url)
        soup = BeautifulSoup(html, "html.parser")
        parsed = urlparse(root_url)
        stem = Path(parsed.path).name
        match = re.fullmatch(r"(.+?)(\d+)?\.html", stem)
        if not match:
            return [root_url]
        prefix = match.group(1)
        page_to_url: dict[int, str] = {1: root_url}
        for anchor in soup.find_all("a", href=True):
            href = anchor["href"]
            name = Path(urlparse(urljoin(root_url, href)).path).name
            match = re.fullmatch(rf"{re.escape(prefix)}(\d+)?\.html", name)
            if not match:
                continue
            page_no = int(match.group(1) or "1")
            page_to_url[page_no] = urljoin(root_url, href)
        return [page_to_url[page_no] for page_no in sorted(page_to_url)]

    def _get_sitemap_detail_urls(self) -> list[str]:
        if self._sitemap_detail_urls is not None:
            return self._sitemap_detail_urls

        xml_text = self.fetch_text("https://www.kabuyutai.com/sitemap.xml")
        detail_urls = []
        for url in re.findall(r"<loc>(.*?)</loc>", xml_text, flags=re.IGNORECASE | re.DOTALL):
            url = normalize_space(url)
            if "/kobetu/" in url and url.endswith(".html"):
                detail_urls.append(url)
        self._sitemap_detail_urls = detail_urls
        return detail_urls

    def parse_detail(self, detail_url: str, target_month: int) -> list[BenefitRow]:
        html = self.fetch_text(detail_url)
        soup = BeautifulSoup(html, "html.parser")
        container = soup.select_one("#yutai_detail > div")
        if not container:
            return [BenefitRow(None, None, None)]

        rows: list[BenefitRow] = []
        placeholder_long_flags: list[int] = []
        started = False

        for child in container.find_all(recursive=False):
            if not isinstance(child, Tag):
                continue
            if child.name == "div" and "line" in child.get("class", []):
                if started:
                    break
                continue
            if child.name != "section":
                continue
            started = True
            section_rows, section_long_flags = self._parse_section(child, target_month)
            rows.extend(section_rows)
            placeholder_long_flags.extend(section_long_flags)

        if rows:
            return rows
        if placeholder_long_flags:
            return [BenefitRow(None, None, placeholder_long_flags[0])]
        return [BenefitRow(None, None, None)]

    def _parse_section(self, section: Tag, target_month: int) -> tuple[list[BenefitRow], list[int]]:
        section_text = normalize_space(section.get_text(" ", strip=True))
        has_web_bonus = "10％増量" in section_text or "10%増量" in section_text
        unrestricted_rows: list[BenefitRow] = []
        unrestricted_placeholder = False
        restricted_rows_by_term: dict[int, list[BenefitRow]] = {}
        restricted_additive_by_term: dict[int, bool] = {}
        restricted_relevant_terms: set[int] = set()
        current_term_months = 0
        pending_additive = False

        for child in section.find_all(recursive=False):
            if not isinstance(child, Tag):
                continue
            if child.name == "div" and "stit" in child.get("class", []):
                stit_text = normalize_space(child.get_text(" ", strip=True))
                current_term_months = extract_holding_term_months(stit_text) or 0
                if current_term_months > 0:
                    restricted_additive_by_term.setdefault(current_term_months, pending_additive)
                continue
            if child.name in {"p", "div", "ul", "ol"} and child.name != "table":
                child_text = normalize_space(child.get_text(" ", strip=True))
                if looks_additive_notice(child_text):
                    pending_additive = True
                continue
            if child.name != "table":
                continue

            long_term_flag = 1 if current_term_months > 0 else 0
            table_rows, table_relevant = self._parse_table(
                table=child,
                target_month=target_month,
                long_term=long_term_flag,
                has_web_bonus=has_web_bonus,
            )

            if current_term_months > 0:
                restricted_rows_by_term.setdefault(current_term_months, []).extend(table_rows)
                if table_relevant:
                    restricted_relevant_terms.add(current_term_months)
            else:
                unrestricted_rows.extend(table_rows)
                if table_relevant and not table_rows:
                    unrestricted_placeholder = True

        rows: list[BenefitRow] = []
        placeholder_long_flags: list[int] = []

        if unrestricted_rows:
            rows.extend(unrestricted_rows)
        elif unrestricted_placeholder:
            placeholder_long_flags.append(0)

        if restricted_relevant_terms:
            longest_term = max(restricted_relevant_terms)
            longest_rows = restricted_rows_by_term.get(longest_term, [])
            if restricted_additive_by_term.get(longest_term):
                longest_rows = merge_benefit_rows(unrestricted_rows, longest_rows)
            if longest_rows:
                rows.extend(longest_rows)
            else:
                placeholder_long_flags.append(1)

        return rows, placeholder_long_flags

    def _parse_table(
        self,
        table: Tag,
        target_month: int,
        long_term: int,
        has_web_bonus: bool,
    ) -> tuple[list[BenefitRow], bool]:
        rows: list[BenefitRow] = []
        active_months: Optional[list[int]] = None
        saw_month_header = False
        relevant = False

        for tr in table.find_all("tr"):
            cells = tr.find_all(["th", "td"])
            if not cells:
                continue

            row_text = normalize_space(tr.get_text(" ", strip=True))
            row_months = extract_months(row_text)
            if len(cells) == 1 and row_months:
                active_months = row_months
                saw_month_header = True
                continue

            if len(cells) < 2:
                continue

            if saw_month_header:
                if not active_months or target_month not in active_months:
                    continue

            relevant = True
            shares = extract_shares(normalize_space(cells[0].get_text(" ", strip=True)))
            value = extract_value(
                normalize_space(cells[1].get_text(" ", strip=True)),
                apply_web_bonus=has_web_bonus and long_term == 1,
            )

            if shares is None and value is None:
                continue
            if value is None:
                continue
            rows.append(BenefitRow(shares, value, long_term))

        return rows, relevant


def normalize_space(text: str) -> str:
    return " ".join(text.replace("\u3000", " ").replace("\xa0", " ").split())


def normalize_code(value: object) -> str:
    return str(value).strip().upper()


def extract_code_from_text(text: str) -> Optional[str]:
    candidates = [match.group(1) for match in CODE_RE.finditer(text)]
    digit_candidates = [candidate for candidate in candidates if any(ch.isdigit() for ch in candidate)]
    if digit_candidates:
        return normalize_code(digit_candidates[-1])
    if candidates:
        return normalize_code(candidates[-1])
    return None


def extract_months(text: str) -> list[int]:
    months: list[int] = []
    for match in MONTH_RE.finditer(text):
        month = int(match.group(1))
        if 1 <= month <= 12 and month not in months:
            months.append(month)
    return months


def extract_shares(text: str) -> Optional[int]:
    if "株" not in text:
        return None
    match = NUMBER_RE.search(text)
    if not match:
        return None
    return int(match.group(0).replace(",", ""))


def extract_holding_term_months(text: str) -> Optional[int]:
    if "継続保有" not in text and "長期" not in text:
        return None
    total_months = 0
    year_match = re.search(r"(\d+)\s*年", text)
    month_match = re.search(r"(\d+)\s*(?:か月|ヶ月|ヵ月|カ月)", text)
    if year_match:
        total_months += int(year_match.group(1)) * 12
    if month_match:
        total_months += int(month_match.group(1))
    return total_months or None


def looks_additive_notice(text: str) -> bool:
    return any(token in text for token in ("追加贈呈", "上記に加えて", "追加進呈", "追加で贈呈"))


def merge_benefit_rows(base_rows: list[BenefitRow], extra_rows: list[BenefitRow]) -> list[BenefitRow]:
    merged: list[BenefitRow] = []
    extra_by_shares = {row.shares: row for row in extra_rows if row.shares is not None}
    used_shares: set[int] = set()

    for base_row in base_rows:
        if base_row.shares is None:
            continue
        extra_row = extra_by_shares.get(base_row.shares)
        if extra_row and base_row.value is not None and extra_row.value is not None:
            value = finalize_number(base_row.value + extra_row.value)
        elif extra_row and extra_row.value is not None:
            value = extra_row.value
        else:
            value = base_row.value
        merged.append(BenefitRow(base_row.shares, value, 1))
        used_shares.add(base_row.shares)

    for extra_row in extra_rows:
        if extra_row.shares is None or extra_row.shares in used_shares:
            continue
        merged.append(BenefitRow(extra_row.shares, extra_row.value, 1))

    return merged


def looks_like_selection(text: str) -> bool:
    return any(token in text for token in ("選択", "1点を選択", "いずれか1点", "下記から1点", "うち1点"))


def extract_choice_value(text: str) -> Optional[float]:
    normalized = text.replace("＋", "+").replace("：", ":")

    alpha_blocks = [
        block.strip()
        for block in re.split(r"(?=[A-ZＡ-Ｚ]\s*:)", normalized)
        if re.match(r"^[A-ZＡ-Ｚ]\s*:", block.strip())
    ]
    if alpha_blocks:
        option_totals = [sum(extract_numeric_values(block)) for block in alpha_blocks if extract_numeric_values(block)]
        if option_totals:
            return finalize_number(max(option_totals))

    numbered_blocks = [
        block.strip()
        for block in re.split(r"(?=（\d+）)", normalized)
        if block.strip().startswith("（")
    ]
    if numbered_blocks:
        option_totals = [sum(extract_numeric_values(block)) for block in numbered_blocks if extract_numeric_values(block)]
        if option_totals:
            return finalize_number(max(option_totals))

    values = extract_numeric_values(normalized)
    if values:
        return finalize_number(max(values))
    return None


def extract_numeric_values(text: str) -> list[float]:
    yen_values = [to_number(match.group(1)) for match in YEN_RE.finditer(text)]
    point_values = [to_number(match.group(1)) for match in POINT_RE.finditer(text)]
    return yen_values or point_values


def extract_value(text: str, apply_web_bonus: bool = False) -> Optional[float]:
    if not text:
        return None
    values = extract_numeric_values(text)
    if not values:
        return None

    if looks_like_selection(text):
        value = extract_choice_value(text)
        if value is None:
            return None
    elif any(token in text for token in ("＋", "+", "合計")) and len(values) >= 2:
        value = sum(values)
    elif any(token in text for token in ("最大", "いずれか", "または", "抽選")) and len(values) >= 2:
        value = max(values)
    else:
        value = values[0]

    if apply_web_bonus:
        value = value * 1.1

    return finalize_number(value)


def to_number(text: str) -> float:
    return float(text.replace(",", ""))


def finalize_number(value: float) -> float | int:
    if math.isclose(value, round(value), rel_tol=0, abs_tol=1e-9):
        return int(round(value))
    return value


def find_sheet_name(sheet_names: Iterable[str], month: int, suffix: str) -> str:
    exact = f"{month}月_{suffix}"
    for name in sheet_names:
        if name == exact:
            return name
    for name in sheet_names:
        if name.startswith(f"{month}") and name.endswith(f"_{suffix}"):
            return name
    raise KeyError(f"{month}月_{suffix} sheet was not found.")


def load_base_rows(sheet: Worksheet) -> list[list[object]]:
    base_rows: list[list[object]] = []
    last_signature: Optional[tuple[object, ...]] = None
    for row_idx in range(2, sheet.max_row + 1):
        row_values = [sheet.cell(row_idx, col_idx).value for col_idx in range(1, 8)]
        if row_values[0] is None:
            continue
        signature = tuple(row_values)
        if signature == last_signature:
            continue
        base_rows.append(row_values)
        last_signature = signature
    return base_rows


def choose_source_sheet(workbook, month: int) -> Worksheet:
    input_sheet_name = find_sheet_name(workbook.sheetnames, month, "input")
    output_sheet_name = find_sheet_name(workbook.sheetnames, month, "output")
    input_sheet = workbook[input_sheet_name]
    output_sheet = workbook[output_sheet_name]

    input_rows = load_base_rows(input_sheet)
    if input_rows:
        return input_sheet
    return output_sheet


def build_output_rows(
    base_rows: list[list[object]],
    code_to_url: dict[str, str],
    scraper: KabuyutaiScraper,
    month: int,
) -> tuple[list[list[object]], list[str]]:
    month_label = f"{month}月"
    output_rows: list[list[object]] = []
    warnings: list[str] = []

    for base_row in base_rows:
        code = normalize_code(base_row[0])
        detail_url = code_to_url.get(code)
        if not detail_url:
            warnings.append(f"{code}: 詳細URLが一覧ページから見つかりませんでした。")
            benefits = [BenefitRow(None, None, None)]
        else:
            benefits = scraper.parse_detail(detail_url, month)
        for benefit in benefits:
            output_rows.append(
                base_row
                + [
                    benefit.shares,
                    benefit.value,
                    benefit.long_term,
                    month_label,
                ]
            )

    return output_rows, warnings


def write_output_sheet(sheet: Worksheet, rows: list[list[object]]) -> None:
    max_existing = max(sheet.max_row, len(rows) + 1)
    for col_idx, value in enumerate(HEADER_ROW, start=1):
        sheet.cell(1, col_idx).value = value

    for row_idx, row in enumerate(rows, start=2):
        for col_idx, value in enumerate(row, start=1):
            sheet.cell(row_idx, col_idx).value = value

    for row_idx in range(len(rows) + 2, max_existing + 1):
        for col_idx in range(1, len(HEADER_ROW) + 1):
            sheet.cell(row_idx, col_idx).value = None


def process_workbook(input_path: Path, output_path: Path, month: int, url: str) -> list[str]:
    if input_path.resolve() == output_path.resolve():
        raise ValueError("input_path and output_path must be different.")
    output_path.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(input_path, output_path)

    workbook = load_workbook(output_path)
    source_sheet = choose_source_sheet(workbook, month)
    output_sheet_name = find_sheet_name(workbook.sheetnames, month, "output")
    output_sheet = workbook[output_sheet_name]
    base_rows = load_base_rows(source_sheet)

    scraper = KabuyutaiScraper()
    code_to_url = scraper.collect_listing_map(url)
    requested_codes = {normalize_code(row[0]) for row in base_rows}
    missing_codes = requested_codes - set(code_to_url)
    if missing_codes:
        code_to_url.update(scraper.resolve_missing_detail_urls(missing_codes))
    rows, warnings = build_output_rows(base_rows, code_to_url, scraper, month)
    write_output_sheet(output_sheet, rows)
    workbook.save(output_path)
    return warnings


def detect_default_input_path() -> str:
    candidates = [
        DEFAULT_DATA_DIR / "example.xlsx",
        Path("/content/example.xlsx"),
        Path("example.xlsx"),
    ]
    for candidate in candidates:
        if candidate.exists():
            return str(candidate)
    return str(candidates[0])


def derive_default_output_path(input_path: Path, month: int) -> str:
    return str(input_path.with_name(f"{input_path.stem}_{month}月_output{input_path.suffix}"))


def parse_args(argv: Optional[list[str]] = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Fill a kabuyutai monthly output sheet.")
    parser.add_argument(
        "--input-path",
        default=detect_default_input_path(),
        help="Path to the input workbook",
    )
    parser.add_argument(
        "--output-path",
        default=None,
        help="Path to the output workbook. Defaults to a separate file in the same folder.",
    )
    parser.add_argument(
        "--month",
        default=3,
        type=int,
        help="Target month number, e.g. 3",
    )
    parser.add_argument(
        "--url",
        default=DEFAULT_MARCH_URL,
        help="kabuyutai monthly taishaku URL",
    )
    args, _unknown = parser.parse_known_args(argv)
    if args.output_path is None:
        args.output_path = derive_default_output_path(Path(args.input_path), args.month)
    return args


def main(argv: Optional[list[str]] = None) -> int:
    args = parse_args(argv)
    warnings = process_workbook(Path(args.input_path), Path(args.output_path), args.month, args.url)
    print(f"Created {args.output_path} from {args.input_path} for {args.month}月.")
    if warnings:
        print("Warnings:")
        for warning in warnings:
            print(f"- {warning}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
