"""세종대 산학협력단 지출결의서 PDF → 엑셀 자동 정리 핵심 엔진.

Streamlit 웹 앱(pages/1_구매추출기.py)과 로컬 실행기(local_tools/구매부서_유틸리티/main.py)가
공통으로 사용하는 PDF 지급명세서·카드매출전표 파싱 및 엑셀 양식 출력 모듈입니다.
"""

from __future__ import annotations

from copy import copy
from dataclasses import dataclass, field
from difflib import SequenceMatcher
from io import BytesIO
from pathlib import Path
import re
import sys
from typing import BinaryIO, Iterable, Optional, Union

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.worksheet import Worksheet
import pdfplumber

DEFAULT_TEMPLATE_FILENAME = (
    "기관공통비용 지출내역 양식 - 부서운영비, 복리후생비, 지급수수료.xlsx"
)

# 기본 비목코드 매핑 (엑셀 '비목코드 정리' 시트에서 동적으로 읽되, 누락 시 폴백으로 사용)
DEFAULT_BUDGET_SPECS: dict[int, tuple[str, str, str]] = {
    300003: (
        "복리후생비",
        "붙임 1. 경영지원과 지출내역 (복리후생비 일반지출)",
        "지출항목: 기타공통지원경비 / 복리후생비 \n(예산비목코드 : 300003)",
    ),
    300006: (
        "소모품비",
        "붙임 1. 경영지원과 지출내역 (소모품비 일반지출)",
        "지출항목: 기타공통지원경비 / 소모품비\n(예산비목코드 : 300006)",
    ),
    300009: (
        "지급수수료",
        "붙임 1. 경영지원과 지출내역 (지급수수료 일반지출)",
        "지출항목: 기타공통지원경비 / 지급수수료 \n(예산비목코드 : 300009)",
    ),
    300015: (
        "부서운영비",
        "붙임 1. 경영지원과 지출내역 (부서운영비 일반지출)",
        "지출항목: 기타공통지원경비 / 부서운영비 \n(예산비목코드 : 300015)",
    ),
}

DEFAULT_TOTAL_FORMULA = '=IFERROR(SUM(INDEX(C:C,3):INDEX(C:C,ROW()-1)),"")'
DEFAULT_DATE_FORMAT = r"####\-##\-##"

PathOrBuffer = Union[str, Path, BinaryIO, BytesIO]


@dataclass
class ExpenseItem:
    """지급명세서 개별 지출 항목."""

    seq: int
    date: int  # YYYYMMDD 정수
    amount: int
    desc: str
    vendor: str
    person: str
    raw_vendor: str = ""
    vendor_source: str = "cleaned"  # "card_slip" | "cleaned" | "raw"
    category_name: str = ""

    def to_dict(self) -> dict:
        return {
            "seq": self.seq,
            "date": self.date,
            "amount": self.amount,
            "desc": self.desc,
            "vendor": self.vendor,
            "raw_vendor": self.raw_vendor or self.vendor,
            "vendor_source": self.vendor_source,
            "person": self.person,
            "category_name": self.category_name,
        }


@dataclass
class CardSlip:
    """뒷장 카드매출전표에서 추출한 가맹점/거래 정보."""

    page_number: int
    merchant_name: str
    date: Optional[int] = None  # YYYYMMDD 정수
    amount: Optional[int] = None
    desc: str = ""
    category_name: str = ""


@dataclass
class ParsedExpensePDF:
    """단일 지출결의서 PDF 파싱 결과."""

    source_name: str
    budget_code: Optional[int]
    items: list[ExpenseItem]
    pdf_total: int
    budget_code_source: str = "unknown"  # "bracket_code" | "category_fallback" | "unknown"
    card_slips: list[CardSlip] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)

    @property
    def calc_total(self) -> int:
        return sum(item.amount for item in self.items)

    @property
    def is_total_matched(self) -> bool:
        return self.calc_total == self.pdf_total

    @property
    def budget_name(self) -> str:
        if self.budget_code in DEFAULT_BUDGET_SPECS:
            return DEFAULT_BUDGET_SPECS[self.budget_code][0]
        return "미분류"


def build_default_template_workbook(*, num_blank_rows: int = 1) -> openpyxl.Workbook:
    """첨부된 양식 구조와 동일한 기본 Workbook('지출내역', '비목코드 정리')을 생성합니다."""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "지출내역"

    thin = Side(style="thin", color="FF000000")
    border_all = Border(left=thin, right=thin, top=thin, bottom=thin)

    font_title = Font(name="맑은 고딕", size=14, bold=True)
    font_header = Font(name="맑은 고딕", size=10, bold=True)
    font_data = Font(name="맑은 고딕", size=10)
    font_total = Font(name="맑은 고딕", size=10, bold=True)
    font_footer = Font(name="맑은 고딕", size=9, bold=True)

    fill_header = PatternFill(start_color="FFD1D1D1", end_color="FFD1D1D1", fill_type="solid")
    fill_total = PatternFill(start_color="FFAEAEAE", end_color="FFAEAEAE", fill_type="solid")

    # 1행: 제목 (A1:H1 병합)
    ws["A1"] = "붙임 1. 경영지원과 지출내역 (복리후생비 일반지출)"
    ws["A1"].font = font_title
    ws["A1"].alignment = Alignment(horizontal="left", vertical="center")
    ws.merge_cells("A1:H1")
    ws.row_dimensions[1].height = 30

    # 2행: 헤더
    headers = ["순번", "증빙일자", "사용금액", "품목", "사용처", "사용인", "지출인", "비고"]
    ws.row_dimensions[2].height = 24
    for c, h in enumerate(headers, start=1):
        cell = ws.cell(2, c, h)
        cell.font = font_header
        cell.fill = fill_header
        cell.border = border_all
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws["B2"].number_format = "YYYY/MM/DD;@"

    # 3행 ~ 데이터 행
    sample_vals = [1, 20261110, 18000, "특근식대(최욱창)", "스시온기", "최욱창", "최욱창", None]
    alignments = [
        Alignment(horizontal="center", vertical="center"),
        Alignment(horizontal="center", vertical="center"),
        Alignment(horizontal="right", vertical="center"),
        Alignment(horizontal="left", vertical="center", wrap_text=True),
        Alignment(horizontal="left", vertical="center", wrap_text=True),
        Alignment(horizontal="center", vertical="center"),
        Alignment(horizontal="center", vertical="center"),
        Alignment(horizontal="left", vertical="center", wrap_text=True),
    ]

    num_rows = max(1, num_blank_rows)
    for offset in range(num_rows):
        r = 3 + offset
        ws.row_dimensions[r].height = 22
        vals = sample_vals if offset == 0 else [None] * 8
        for c in range(1, 9):
            cell = ws.cell(r, c, vals[c - 1])
            cell.font = font_data
            cell.border = border_all
            cell.alignment = alignments[c - 1]
            if c == 2:
                cell.number_format = DEFAULT_DATE_FORMAT
            elif c == 3:
                cell.number_format = '_-* #,##0_-;-* #,##0_-;_-* "-"_-;_-@_-'

    # 마지막 행: 합계 행 (A{tot}:B{tot} 병합, C열 수식 유지)
    tot_r = 3 + num_rows
    ws.row_dimensions[tot_r].height = 34
    for c in range(1, 9):
        cell = ws.cell(tot_r, c)
        cell.border = border_all
        if c in (1, 2, 3, 4):
            cell.fill = fill_total

    ws.cell(tot_r, 1, "합계")
    ws.cell(tot_r, 1).font = font_total
    ws.cell(tot_r, 1).alignment = Alignment(horizontal="center", vertical="center")
    ws.cell(tot_r, 2).font = font_total
    ws.cell(tot_r, 2).alignment = Alignment(horizontal="center", vertical="center")
    ws.merge_cells(start_row=tot_r, start_column=1, end_row=tot_r, end_column=2)

    tot_amt_cell = ws.cell(tot_r, 3, DEFAULT_TOTAL_FORMULA)
    tot_amt_cell.font = font_total
    tot_amt_cell.alignment = Alignment(horizontal="right", vertical="center")
    tot_amt_cell.number_format = '#,##0"원"'

    footer_cell = ws.cell(
        tot_r, 4, "지출항목: 기타공통지원경비 / 복리후생비 \n(예산비목코드 : 300003)"
    )
    footer_cell.font = font_footer
    footer_cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    col_widths = {"A": 8, "B": 14, "C": 15, "D": 42, "E": 22, "F": 11, "G": 11, "H": 14}
    for col_letter, width in col_widths.items():
        ws.column_dimensions[col_letter].width = width

    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0

    # 시트 2: 비목코드 정리
    ws_code = wb.create_sheet(title="비목코드 정리")
    ws_code.cell(1, 1, "비목")
    ws_code.cell(1, 2, "비목코드")
    for c in (1, 2):
        cell = ws_code.cell(1, c)
        cell.font = font_header
        cell.fill = fill_header
        cell.border = border_all
        cell.alignment = Alignment(horizontal="center", vertical="center")

    code_rows = [
        (
            "복리후생비",
            300003,
            "붙임 1. 경영지원과 지출내역 (복리후생비 일반지출)",
            "지출항목: 기타공통지원경비 / 복리후생비 \n(예산비목코드 : 300003)",
        ),
        (
            "지급수수료",
            300009,
            "붙임 1. 경영지원과 지출내역 (지급수수료 일반지출)",
            "지출항목: 기타공통지원경비 / 지급수수료 \n(예산비목코드 : 300009)",
        ),
        (
            "부서운영비",
            300015,
            "붙임 1. 경영지원과 지출내역 (부서운영비 일반지출)",
            "지출항목: 기타공통지원경비 / 부서운영비 \n(예산비목코드 : 300015)",
        ),
        (
            "소모품비",
            300006,
            "붙임 1. 경영지원과 지출내역 (소모품비 일반지출)",
            "지출항목: 기타공통지원경비 / 소모품비\n(예산비목코드 : 300006)",
        ),
    ]

    for idx, row_data in enumerate(code_rows, start=2):
        ws_code.row_dimensions[idx].height = 30
        for c, val in enumerate(row_data, start=1):
            cell = ws_code.cell(idx, c, val)
            cell.font = font_data
            cell.border = border_all
            if c in (1, 2):
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            if c == 4:
                cell.fill = fill_total

    ws_code.column_dimensions["A"].width = 16
    ws_code.column_dimensions["B"].width = 12
    ws_code.column_dimensions["C"].width = 50
    ws_code.column_dimensions["D"].width = 48
    return wb


def create_default_template(output_path: Union[str, Path], *, num_blank_rows: int = 1) -> Path:
    """기본 엑셀 양식 파일을 지정 경로에 저장합니다."""
    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb = build_default_template_workbook(num_blank_rows=num_blank_rows)
    wb.save(out)
    return out


def create_default_template_bytes(*, num_blank_rows: int = 1) -> bytes:
    """기본 엑셀 양식을 메모리 바이트(.xlsx)로 생성합니다."""
    buf = BytesIO()
    wb = build_default_template_workbook(num_blank_rows=num_blank_rows)
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


def find_existing_template_path(search_dirs: Optional[Iterable[Union[str, Path]]] = None) -> Optional[Path]:
    """지정 폴더·프로젝트 루트·templates·PyInstaller 번들 경로에서 기존 엑셀 양식을 탐색합니다."""
    dirs: list[Path] = []
    if search_dirs:
        dirs.extend(Path(d) for d in search_dirs if d)

    mod_dir = Path(__file__).resolve().parent
    dirs.extend([mod_dir / "templates", mod_dir])

    if getattr(sys, "frozen", False):
        exe_dir = Path(sys.executable).resolve().parent
        dirs.extend([exe_dir, exe_dir / "templates"])
        meipass = getattr(sys, "_MEIPASS", None)
        if meipass:
            dirs.extend([Path(meipass) / "templates", Path(meipass)])

    seen: set[Path] = set()
    for d in dirs:
        try:
            rd = d.resolve()
        except Exception:
            continue
        if rd in seen or not rd.is_dir():
            continue
        seen.add(rd)

        exact = rd / DEFAULT_TEMPLATE_FILENAME
        if exact.is_file():
            return exact
        for cand in sorted(rd.glob("*지출내역*양식*.xlsx")):
            if cand.is_file() and not cand.name.startswith("~$"):
                return cand
    return None


def resolve_template_bytes(
    template_path: Optional[Union[str, Path]] = None,
    *,
    search_dirs: Optional[Iterable[Union[str, Path]]] = None,
) -> tuple[bytes, str]:
    """사용할 엑셀 양식 바이트와 표시 라벨을 반환합니다 (미지정 시 자동 탐색 → 내장 기본양식 폴백)."""
    if template_path:
        p = Path(template_path)
        if p.is_file():
            return p.read_bytes(), p.name

    found = find_existing_template_path(search_dirs=search_dirs)
    if found is not None:
        return found.read_bytes(), found.name

    return create_default_template_bytes(), "내장 기본 양식"


def _nospace(text: Optional[str]) -> str:
    if not text:
        return ""
    return re.sub(r"\s+", "", str(text))


def _norm_vendor(text: Optional[str]) -> str:
    """거래처명 비교용 정규화 (공백·특수기호·주식회사 표기 제거)."""
    if not text:
        return ""
    s = str(text)
    s = re.sub(r"\(주\)|\(유\)|㈜|주식회사", "", s)
    s = re.sub(r"[\s\(\)\[\]·\.\-_/,]", "", s)
    return s.lower()


def clean_wrapped_text(raw: Optional[str], *, prefer_join: bool = False) -> str:
    """PDF 표의 좁은 셀 줄바꿈으로 인해 생긴 불필요한 띄어쓰기를 정제합니다."""
    if not raw:
        return ""
    text = str(raw).replace("\r\n", "\n").replace("\r", "\n")
    raw_lines = text.split("\n")
    non_empty = [ln for ln in raw_lines if ln.strip()]
    if not non_empty:
        return ""
    if len(non_empty) == 1:
        return re.sub(r"[ \t]+", " ", non_empty[0]).strip()

    result = non_empty[0].strip()
    prev_raw = non_empty[0]

    for curr_raw in non_empty[1:]:
        curr = curr_raw.strip()
        if not curr:
            continue

        explicit_space = prev_raw.endswith(" ") or curr_raw.startswith(" ")
        last_ch = result[-1]
        first_ch = curr[0]

        is_last_kor = bool(re.match(r"[가-힣]", last_ch))
        is_first_kor = bool(re.match(r"[가-힣]", first_ch))
        is_last_ascii_word = bool(re.match(r"[A-Za-z0-9]", last_ch))
        is_first_ascii_word = bool(re.match(r"[A-Za-z0-9]", first_ch))
        is_bracket_or_sym = last_ch in "([㈜-·/&" or first_ch in ")]-·/&"

        if explicit_space:
            sep = " "
        elif prefer_join:
            if (
                is_last_ascii_word
                and is_first_ascii_word
                and re.fullmatch(r"[A-Za-z]+", result.split()[-1])
                and re.fullmatch(r"[A-Za-z]+", curr.split()[0])
            ):
                sep = " "
            else:
                sep = ""
        else:
            if (is_last_kor and is_first_kor) or is_bracket_or_sym:
                sep = ""
            else:
                sep = " "

        result = f"{result}{sep}{curr}"
        prev_raw = curr_raw

    return re.sub(r"[ \t]+", " ", result).strip()


def clean_person_name(raw: Optional[str]) -> str:
    """예금주 이름 정제 (한글 성명 중간 줄바꿈/공백 제거)."""
    if not raw:
        return ""
    cleaned = clean_wrapped_text(raw, prefer_join=True)
    if re.fullmatch(r"[가-힣\s]+", cleaned) and len(cleaned.replace(" ", "")) <= 5:
        return cleaned.replace(" ", "")
    return cleaned


def parse_date_to_int(raw: Optional[str]) -> Optional[int]:
    """'2026-11-20', '2026.11.20', '20261120' 등의 날짜를 정수 YYYYMMDD로 변환."""
    if not raw:
        return None
    compact = _nospace(raw)
    m = re.search(r"(\d{4})[-./](\d{1,2})[-./](\d{1,2})", compact)
    if m:
        y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if 1 <= mo <= 12 and 1 <= d <= 31:
            return y * 10000 + mo * 100 + d
    m8 = re.search(r"(20\d{2})(\d{2})(\d{2})", compact)
    if m8:
        y, mo, d = int(m8.group(1)), int(m8.group(2)), int(m8.group(3))
        if 1 <= mo <= 12 and 1 <= d <= 31:
            return y * 10000 + mo * 100 + d
    return None


def parse_amount_to_int(raw: Optional[str]) -> Optional[int]:
    """'31,600', '31,600원', '-5,000' 등을 정수 금액으로 변환."""
    if raw is None:
        return None
    compact = _nospace(str(raw)).replace(",", "").replace("원", "")
    if re.fullmatch(r"-?\d+", compact):
        return int(compact)
    return None


def _detect_header_columns(rows: list[list[Optional[str]]]) -> dict[str, int]:
    """지급명세서 표의 상단 헤더(1~3행)에서 각 열의 인덱스를 자동 감지."""
    col_map: dict[str, int] = {}
    for row in rows[:3]:
        for idx, cell in enumerate(row):
            h = _nospace(cell)
            if not h:
                continue
            if h == "순번":
                col_map["seq"] = idx
            elif h == "비목":
                col_map["category"] = idx
            elif "거래처명" in h:
                col_map["vendor"] = idx
            elif "예금주" in h:
                col_map["person"] = idx
            elif "증빙작성일" in h or "작성일" in h:
                col_map["date"] = idx
            elif "합계금액" in h:
                col_map["amount"] = idx
            elif "세부내역" in h:
                col_map["desc"] = idx
    return col_map


def _is_total_row(row: list[Optional[str]]) -> bool:
    for cell in row[:4]:
        if _nospace(cell) == "합계":
            return True
    return False


def _extract_total_from_row(row: list[Optional[str]], col_map: dict[str, int]) -> Optional[int]:
    amt_idx = col_map.get("amount")
    if amt_idx is not None and amt_idx < len(row):
        val = parse_amount_to_int(row[amt_idx])
        if val is not None:
            return val

    nums: list[int] = []
    for cell in row:
        val = parse_amount_to_int(cell)
        if val is not None:
            nums.append(val)
    if nums:
        return nums[-1]
    return None


def _extract_card_slip_from_page(page, page_number: int) -> Optional[CardSlip]:
    """'카드매출전표' 페이지에서 가맹점명, 거래일자, 합계금액, 사용내역을 추출."""
    text = page.extract_text() or ""
    if "카드매출전표" not in _nospace(text):
        return None

    merchant_name = ""
    slip_date: Optional[int] = None
    slip_amount: Optional[int] = None
    desc = ""
    category_name = ""

    tables = page.extract_tables() or []
    for table in tables:
        for r_idx, row in enumerate(table):
            for c_idx, cell in enumerate(row):
                label = _nospace(cell)
                if not label:
                    continue

                if label == "사용내역" and not desc:
                    for nxt in row[c_idx + 1 :]:
                        if nxt and nxt.strip():
                            desc = clean_wrapped_text(nxt)
                            break

                elif label == "지출비목" and not category_name:
                    for nxt in row[c_idx + 1 :]:
                        if nxt and nxt.strip():
                            category_name = clean_wrapped_text(nxt, prefer_join=True)
                            break

                elif label == "가맹점명" and not merchant_name:
                    if r_idx + 1 < len(table) and c_idx < len(table[r_idx + 1]):
                        below = table[r_idx + 1][c_idx]
                        if below and _nospace(below) not in {"대표자", "사업자등록번호", "가맹점주소"}:
                            merchant_name = clean_wrapped_text(below, prefer_join=True)
                    if not merchant_name:
                        for nxt in row[c_idx + 1 :]:
                            if nxt and nxt.strip() and "과세유형" not in _nospace(nxt):
                                merchant_name = clean_wrapped_text(nxt, prefer_join=True)
                                break

                elif label == "거래일시" and slip_date is None:
                    if r_idx + 1 < len(table) and c_idx < len(table[r_idx + 1]):
                        slip_date = parse_date_to_int(table[r_idx + 1][c_idx])
                    if slip_date is None:
                        for nxt in row[c_idx + 1 :]:
                            d = parse_date_to_int(nxt)
                            if d is not None:
                                slip_date = d
                                break

                elif label == "합계" and slip_amount is None:
                    for nxt in row[c_idx + 1 :]:
                        amt = parse_amount_to_int(nxt)
                        if amt is not None:
                            slip_amount = amt
                            break

    lines = [ln.strip() for ln in text.splitlines() if ln.strip()]
    for i, ln in enumerate(lines):
        compact_ln = _nospace(ln)
        if not desc and compact_ln.startswith("사용내역"):
            m = re.match(r"사용\s*내역\s+(.+)", ln)
            if m:
                desc = m.group(1).strip()
        if not category_name and "지출비목" in compact_ln:
            m = re.search(r"지출\s*비목\s+(.+)", ln)
            if m:
                category_name = m.group(1).strip()
        if slip_date is None and ("거래일시" in compact_ln or re.search(r"\d{4}-\d{2}-\d{2}\s+\d{2}:\d{2}", ln)):
            d = parse_date_to_int(ln)
            if d is None and i + 1 < len(lines):
                d = parse_date_to_int(lines[i + 1])
            if d is not None:
                slip_date = d
        if slip_amount is None and re.search(r"합\s*계\s+[-?\d,]+", ln):
            m = re.search(r"합\s*계\s+(-?[\d,]+)", ln)
            if m:
                slip_amount = parse_amount_to_int(m.group(1))
        if not merchant_name and compact_ln.startswith("가맹점명") and i + 1 < len(lines):
            candidate = lines[i + 1].strip()
            candidate = re.sub(
                r"\s+(?:일반과세자|간이과세자|면세사업자|비영리법인|법인사업자|휴업자|폐업자).*$",
                "",
                candidate,
            ).strip()
            if candidate and not _nospace(candidate).startswith(("대표자", "사업자등록번호", "승인번호")):
                merchant_name = candidate

    if not merchant_name and slip_amount is None and slip_date is None:
        return None

    return CardSlip(
        page_number=page_number,
        merchant_name=merchant_name,
        date=slip_date,
        amount=slip_amount,
        desc=desc,
        category_name=category_name,
    )


def _reconcile_vendors_with_slips(
    items: list[ExpenseItem],
    card_slips: list[CardSlip],
) -> list[str]:
    """지급명세서 거래처명을 뒷장 카드매출전표 가맹점명과 대조·보정합니다."""
    warnings: list[str] = []
    if not card_slips:
        return warnings

    used_slip_indices: set[int] = set()

    for item in items:
        best_idx: Optional[int] = None
        best_score = -1

        item_nospace = _nospace(item.vendor).lower()
        item_norm = _norm_vendor(item.vendor)
        item_desc_nospace = _nospace(item.desc).lower()

        for s_idx, slip in enumerate(card_slips):
            if s_idx in used_slip_indices or not slip.merchant_name:
                continue

            if slip.amount is not None and slip.amount != item.amount:
                continue
            if slip.date is not None and slip.date != item.date:
                continue

            slip_nospace = _nospace(slip.merchant_name).lower()
            slip_norm = _norm_vendor(slip.merchant_name)
            slip_desc_nospace = _nospace(slip.desc).lower()

            score = 0
            if slip_nospace == item_nospace:
                score += 100
            elif slip_norm and slip_norm == item_norm:
                score += 80
            elif slip_norm and item_norm and (slip_norm in item_norm or item_norm in slip_norm):
                score += 50
            else:
                ratio = SequenceMatcher(None, item_norm, slip_norm).ratio()
                if ratio >= 0.6:
                    score += int(ratio * 60)

            if slip_desc_nospace and item_desc_nospace:
                if slip_desc_nospace == item_desc_nospace:
                    score += 40
                elif slip_desc_nospace in item_desc_nospace or item_desc_nospace in slip_desc_nospace:
                    score += 20

            if score > best_score:
                best_score = score
                best_idx = s_idx

        if best_idx is not None and best_score >= 40:
            matched_slip = card_slips[best_idx]
            used_slip_indices.add(best_idx)
            if _nospace(matched_slip.merchant_name) != _nospace(item.vendor):
                if _norm_vendor(matched_slip.merchant_name) != _norm_vendor(item.vendor):
                    warnings.append(
                        f"순번 {item.seq}: 지급명세서 거래처('{item.vendor}')와 "
                        f"카드전표 가맹점('{matched_slip.merchant_name}') 상이 → 가맹점명 반영"
                    )
            item.vendor = matched_slip.merchant_name.strip()
            item.vendor_source = "card_slip"

    return warnings


def infer_budget_code_from_text(
    texts: Iterable[str],
    name_to_code: Optional[dict[str, int]] = None,
) -> tuple[Optional[int], str]:
    """텍스트 목록에서 [300xxx] 비목코드 또는 비목명을 추출합니다."""
    joined = "\n".join(t for t in texts if t)

    m = re.search(r"\[\s*(300\d{3})\s*\]", joined)
    if m:
        return int(m.group(1)), "bracket_code"

    m2 = re.search(r"예산비목코드\s*[:：]?\s*(300\d{3})", joined)
    if m2:
        return int(m2.group(1)), "bracket_code"

    lookup: dict[str, int] = {
        spec[0]: code for code, spec in DEFAULT_BUDGET_SPECS.items()
    }
    if name_to_code:
        lookup.update(name_to_code)

    compact = _nospace(joined)
    for name, code in lookup.items():
        if f"({name})" in compact:
            return code, "category_fallback"
    for name, code in lookup.items():
        if name in compact:
            return code, "category_fallback"

    return None, "unknown"


def parse_exp_pdf_detailed(
    pdf_source: PathOrBuffer,
    *,
    source_name: Optional[str] = None,
    name_to_code: Optional[dict[str, int]] = None,
) -> ParsedExpensePDF:
    """지출결의서 PDF에서 비목코드, 지급명세서 항목, 합계, 카드매출전표를 상세 추출합니다."""
    if isinstance(pdf_source, (str, Path)):
        src_name = source_name or Path(pdf_source).name
    else:
        src_name = source_name or getattr(pdf_source, "name", "uploaded.pdf")
        if hasattr(pdf_source, "seek"):
            pdf_source.seek(0)

    items: list[ExpenseItem] = []
    card_slips: list[CardSlip] = []
    warnings: list[str] = []
    page_texts: list[str] = []
    pdf_total: Optional[int] = None

    in_statement = False
    statement_done = False
    active_col_map: dict[str, int] = {}

    with pdfplumber.open(pdf_source) as pdf:
        for page_idx, page in enumerate(pdf.pages):
            text = page.extract_text() or ""
            page_texts.append(text)
            compact_text = _nospace(text)

            if "카드매출전표" in compact_text:
                slip = _extract_card_slip_from_page(page, page_number=page_idx + 1)
                if slip:
                    card_slips.append(slip)
                continue

            if statement_done:
                continue

            if "지급명세서" in compact_text:
                in_statement = True

            tables = page.extract_tables() or []
            if not tables:
                continue

            for table in tables:
                if not table:
                    continue

                detected = _detect_header_columns(table)
                if detected.get("seq") is not None and (
                    detected.get("amount") is not None or detected.get("vendor") is not None
                ):
                    in_statement = True
                    active_col_map.update(detected)

                if not in_statement:
                    continue

                for row in table:
                    if not row:
                        continue
                    if _is_total_row(row):
                        extracted_tot = _extract_total_from_row(row, active_col_map)
                        if extracted_tot is not None:
                            pdf_total = extracted_tot
                        statement_done = True
                        break

                    seq_idx = active_col_map.get("seq", 0)
                    seq_raw = _nospace(row[seq_idx]) if seq_idx < len(row) else ""
                    if not seq_raw.isdigit():
                        continue

                    cat_idx = active_col_map.get("category", 2 if len(row) > 2 else None)
                    vendor_idx = active_col_map.get("vendor", 3)
                    person_idx = active_col_map.get("person", 6)
                    date_idx = active_col_map.get("date", len(row) - 5)
                    amount_idx = active_col_map.get("amount", len(row) - 2)
                    desc_idx = active_col_map.get("desc", len(row) - 1)

                    raw_vendor = (row[vendor_idx] or "") if 0 <= vendor_idx < len(row) else ""
                    raw_person = (row[person_idx] or "") if 0 <= person_idx < len(row) else ""
                    raw_date = (row[date_idx] or "") if 0 <= date_idx < len(row) else ""
                    raw_amount = (row[amount_idx] or "") if 0 <= amount_idx < len(row) else ""
                    raw_desc = (row[desc_idx] or "") if 0 <= desc_idx < len(row) else ""
                    raw_cat = (
                        (row[cat_idx] or "")
                        if (cat_idx is not None and 0 <= cat_idx < len(row))
                        else ""
                    )

                    date_int = parse_date_to_int(raw_date)
                    amount_int = parse_amount_to_int(raw_amount)
                    if date_int is None or amount_int is None:
                        warnings.append(
                            f"페이지 {page_idx + 1} 순번 {seq_raw}: 날짜('{raw_date}') 또는 "
                            f"금액('{raw_amount}') 파싱 실패로 건너뜀"
                        )
                        continue

                    cleaned_vendor = clean_wrapped_text(raw_vendor, prefer_join=True)
                    cleaned_desc = clean_wrapped_text(raw_desc, prefer_join=False)
                    cleaned_person = clean_person_name(raw_person)
                    cleaned_cat = clean_wrapped_text(raw_cat, prefer_join=True)

                    items.append(
                        ExpenseItem(
                            seq=int(seq_raw),
                            date=date_int,
                            amount=amount_int,
                            desc=cleaned_desc,
                            vendor=cleaned_vendor,
                            person=cleaned_person,
                            raw_vendor=re.sub(r"\s+", " ", raw_vendor).strip(),
                            vendor_source="cleaned",
                            category_name=cleaned_cat,
                        )
                    )

                if statement_done:
                    break

    warnings.extend(_reconcile_vendors_with_slips(items, card_slips))

    category_hints = [it.category_name for it in items if it.category_name] + [
        s.category_name for s in card_slips if s.category_name
    ]
    budget_code, code_source = infer_budget_code_from_text(
        page_texts + category_hints, name_to_code=name_to_code
    )
    if code_source == "category_fallback":
        warnings.append(
            f"PDF에 [300xxx] 코드가 없어 비목명에서 코드({budget_code})를 자동 추론했습니다."
        )
    elif budget_code is None:
        warnings.append("PDF에서 비목코드([300xxx])를 찾지 못했습니다.")

    if not items:
        warnings.append("지급명세서 내역을 추출하지 못했습니다.")

    if pdf_total is None:
        warnings.append("지급명세서 '합계' 행을 찾지 못했습니다.")
        resolved_total = 0
    else:
        resolved_total = pdf_total

    return ParsedExpensePDF(
        source_name=src_name,
        budget_code=budget_code,
        items=items,
        pdf_total=resolved_total,
        budget_code_source=code_source,
        card_slips=card_slips,
        warnings=warnings,
    )


def parse_exp_pdf(pdf_path: PathOrBuffer) -> tuple[Optional[int], list[dict], int]:
    """기본 베이스 코드 호환용 파싱 함수."""
    parsed = parse_exp_pdf_detailed(pdf_path)
    return parsed.budget_code, [item.to_dict() for item in parsed.items], parsed.pdf_total


def load_budget_code_map(
    wb: openpyxl.Workbook,
) -> tuple[dict[int, tuple[str, str]], dict[str, int]]:
    """엑셀 '비목코드 정리' 시트에서 {비목코드: (상단제목, 하단문구)} 및 {비목명: 코드} 로드."""
    code_map: dict[int, tuple[str, str]] = {
        code: (spec[1], spec[2]) for code, spec in DEFAULT_BUDGET_SPECS.items()
    }
    name_to_code: dict[str, int] = {
        spec[0]: code for code, spec in DEFAULT_BUDGET_SPECS.items()
    }

    if "비목코드 정리" in wb.sheetnames:
        ws_code = wb["비목코드 정리"]
        for r in range(2, ws_code.max_row + 1):
            name_val = ws_code.cell(r, 1).value
            code_val = ws_code.cell(r, 2).value
            title_val = ws_code.cell(r, 3).value
            footer_val = ws_code.cell(r, 4).value
            if code_val is not None:
                try:
                    code_int = int(str(code_val).strip())
                except ValueError:
                    continue
                if title_val is not None and footer_val is not None:
                    code_map[code_int] = (str(title_val), str(footer_val))
                if name_val:
                    name_to_code[str(name_val).strip()] = code_int

    return code_map, name_to_code


def _find_total_row(ws: Worksheet) -> int:
    for r in range(3, ws.max_row + 1):
        val = ws.cell(r, 1).value
        if _nospace(str(val or "")) == "합계":
            return r
    return ws.max_row


def _update_print_area_last_row(ws: Worksheet, new_last_row: int) -> None:
    print_area = ws.print_area
    if not print_area:
        return
    if isinstance(print_area, list):
        area_str = str(print_area[0]) if print_area else ""
    else:
        area_str = str(print_area)
    if not area_str:
        return

    updated = re.sub(
        r"(\$?[A-Z]+\$?\d+:\$?[A-Z]+\$?)(\d+)",
        lambda m: f"{m.group(1)}{new_last_row}",
        area_str,
    )
    ws.print_area = updated


def write_items_to_workbook(
    template_source: PathOrBuffer,
    budget_code: Optional[int],
    items: list[Union[ExpenseItem, dict]],
    *,
    expected_total: Optional[int] = None,
    verify_total: bool = True,
) -> openpyxl.Workbook:
    """추출된 항목 리스트를 기존 엑셀 양식에 서식·병합·수식을 유지해 채워 Workbook을 반환합니다."""
    if not items:
        raise ValueError("엑셀로 저장할 지출내역 항목이 없습니다.")

    normalized_items: list[ExpenseItem] = []
    for idx, raw_item in enumerate(items, start=1):
        if isinstance(raw_item, ExpenseItem):
            normalized_items.append(raw_item)
        else:
            normalized_items.append(
                ExpenseItem(
                    seq=int(raw_item.get("seq", idx)),
                    date=int(raw_item["date"]),
                    amount=int(raw_item["amount"]),
                    desc=str(raw_item.get("desc", "")),
                    vendor=str(raw_item.get("vendor", "")),
                    person=str(raw_item.get("person", "")),
                    category_name=str(raw_item.get("category_name", "")),
                )
            )

    calc_total = sum(x.amount for x in normalized_items)
    if verify_total and expected_total is not None:
        assert (
            calc_total == expected_total
        ), f"합계 불일치! PDF:{expected_total:,} vs 추출:{calc_total:,}"

    if not isinstance(template_source, (str, Path)) and hasattr(template_source, "seek"):
        template_source.seek(0)

    wb = openpyxl.load_workbook(template_source)
    if "지출내역" not in wb.sheetnames:
        raise ValueError("엑셀 양식에 '지출내역' 시트가 없습니다.")

    ws = wb["지출내역"]
    code_map, name_to_code = load_budget_code_map(wb)

    resolved_code = budget_code
    if resolved_code is None:
        cat_hints = [it.category_name for it in normalized_items if it.category_name]
        resolved_code, _ = infer_budget_code_from_text(cat_hints, name_to_code=name_to_code)

    orig_max_row = ws.max_row
    orig_total_row = _find_total_row(ws)

    data_style = []
    for c in range(1, 9):
        cell = ws.cell(3, c)
        num_fmt = cell.number_format
        if c == 2 and (not num_fmt or num_fmt == "General"):
            num_fmt = DEFAULT_DATE_FORMAT
        data_style.append(
            {
                "font": copy(cell.font),
                "fill": copy(cell.fill),
                "border": copy(cell.border),
                "alignment": copy(cell.alignment),
                "num_fmt": num_fmt,
            }
        )

    total_style = []
    for c in range(1, 9):
        cell = ws.cell(orig_total_row, c)
        total_style.append(
            {
                "val": cell.value,
                "font": copy(cell.font),
                "fill": copy(cell.fill),
                "border": copy(cell.border),
                "alignment": copy(cell.alignment),
                "num_fmt": cell.number_format,
            }
        )

    raw_total_formula = ws.cell(orig_total_row, 3).value
    if isinstance(raw_total_formula, str) and raw_total_formula.startswith("="):
        total_formula = raw_total_formula
    else:
        total_formula = DEFAULT_TOTAL_FORMULA

    data_height = ws.row_dimensions[3].height
    total_height = ws.row_dimensions[orig_total_row].height

    if resolved_code in code_map:
        ws["A1"].value, footer_text = code_map[resolved_code]
    else:
        footer_text = total_style[3]["val"]

    total_row_merges: list[tuple[int, int]] = []
    ranges_to_unmerge: list[str] = []
    for rng in list(ws.merged_cells.ranges):
        if rng.min_row == orig_total_row and rng.max_row == orig_total_row:
            total_row_merges.append((rng.min_col, rng.max_col))
        if rng.min_row >= 3:
            ranges_to_unmerge.append(str(rng))

    for rng_str in ranges_to_unmerge:
        ws.unmerge_cells(rng_str)

    for idx, item in enumerate(normalized_items):
        r = 3 + idx
        if data_height is not None:
            ws.row_dimensions[r].height = data_height
        row_vals = [
            idx + 1,
            item.date,
            item.amount,
            item.desc,
            item.vendor,
            item.person,
            item.person,
            None,
        ]
        for c in range(1, 9):
            cell = ws.cell(r, c)
            cell.value = row_vals[c - 1]
            st = data_style[c - 1]
            cell.font = copy(st["font"])
            cell.fill = copy(st["fill"])
            cell.border = copy(st["border"])
            cell.alignment = copy(st["alignment"])
            cell.number_format = st["num_fmt"]

    tot_r = 3 + len(normalized_items)
    if total_height is not None:
        ws.row_dimensions[tot_r].height = total_height

    merged_non_anchor_cols: set[int] = set()
    for min_c, max_c in total_row_merges:
        for col in range(min_c + 1, max_c + 1):
            merged_non_anchor_cols.add(col)

    for c in range(1, 9):
        cell = ws.cell(tot_r, c)
        st = total_style[c - 1]
        if c in merged_non_anchor_cols:
            cell.value = None
        elif c == 3:
            cell.value = total_formula
        elif c == 4:
            cell.value = footer_text
        else:
            cell.value = st["val"]
        cell.font = copy(st["font"])
        cell.fill = copy(st["fill"])
        cell.border = copy(st["border"])
        cell.alignment = copy(st["alignment"])
        cell.number_format = st["num_fmt"]

    for min_c, max_c in total_row_merges:
        ws.merge_cells(
            start_row=tot_r,
            start_column=min_c,
            end_row=tot_r,
            end_column=max_c,
        )

    if orig_max_row > tot_r:
        ws.delete_rows(tot_r + 1, orig_max_row - tot_r)
        for stale_r in list(ws.row_dimensions.keys()):
            if stale_r > tot_r:
                del ws.row_dimensions[stale_r]

    _update_print_area_last_row(ws, tot_r)
    return wb


def export_to_excel(
    template_path: PathOrBuffer,
    pdf_path: PathOrBuffer,
    output_path: Union[str, Path],
) -> ParsedExpensePDF:
    """단일 PDF를 파싱·검증하여 기존 엑셀 양식에 채워 저장합니다."""
    if not isinstance(template_path, (str, Path)) and hasattr(template_path, "seek"):
        template_path.seek(0)
    wb_meta = openpyxl.load_workbook(template_path, read_only=True, data_only=True)
    _, name_to_code = load_budget_code_map(wb_meta)
    wb_meta.close()

    parsed = parse_exp_pdf_detailed(pdf_path, name_to_code=name_to_code)
    wb = write_items_to_workbook(
        template_path,
        parsed.budget_code,
        parsed.items,
        expected_total=parsed.pdf_total,
        verify_total=True,
    )
    out = Path(output_path)
    out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(out)
    return parsed


def export_parsed_to_bytes(
    template_source: PathOrBuffer,
    parsed: ParsedExpensePDF,
    *,
    items_override: Optional[list[Union[ExpenseItem, dict]]] = None,
    budget_code_override: Optional[int] = None,
    verify_total: bool = True,
) -> bytes:
    """파싱 결과(또는 사용자 편집 내역)를 메모리 상의 엑셀 바이트(.xlsx)로 반환합니다."""
    items_to_write = items_override if items_override is not None else parsed.items
    code_to_write = (
        budget_code_override if budget_code_override is not None else parsed.budget_code
    )
    expected = parsed.pdf_total if (verify_total and items_override is None) else None

    wb = write_items_to_workbook(
        template_source,
        code_to_write,
        items_to_write,
        expected_total=expected,
        verify_total=verify_total,
    )
    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf.getvalue()


def merge_parsed_by_budget_code(
    parsed_list: list[ParsedExpensePDF],
    *,
    sort_by_date: bool = True,
) -> dict[Optional[int], ParsedExpensePDF]:
    """여러 PDF 파싱 결과를 비목코드별로 통합합니다."""
    grouped: dict[Optional[int], list[ParsedExpensePDF]] = {}
    for parsed in parsed_list:
        grouped.setdefault(parsed.budget_code, []).append(parsed)

    merged: dict[Optional[int], ParsedExpensePDF] = {}
    for code, group in grouped.items():
        all_items: list[ExpenseItem] = []
        all_slips: list[CardSlip] = []
        all_warnings: list[str] = []
        total_sum = 0
        sources: list[str] = []

        for p in group:
            assert (
                p.calc_total == p.pdf_total
            ), f"[{p.source_name}] 합계 불일치! PDF:{p.pdf_total:,} vs 추출:{p.calc_total:,}"
            all_items.extend(p.items)
            all_slips.extend(p.card_slips)
            all_warnings.extend(f"[{p.source_name}] {w}" for w in p.warnings)
            total_sum += p.pdf_total
            sources.append(p.source_name)

        if sort_by_date:
            all_items.sort(key=lambda x: (x.date, x.seq))

        reindexed = [
            ExpenseItem(
                seq=i,
                date=it.date,
                amount=it.amount,
                desc=it.desc,
                vendor=it.vendor,
                person=it.person,
                raw_vendor=it.raw_vendor,
                vendor_source=it.vendor_source,
                category_name=it.category_name,
            )
            for i, it in enumerate(all_items, start=1)
        ]

        merged[code] = ParsedExpensePDF(
            source_name=", ".join(sources),
            budget_code=code,
            items=reindexed,
            pdf_total=total_sum,
            budget_code_source=group[0].budget_code_source,
            card_slips=all_slips,
            warnings=all_warnings,
        )

    return merged
