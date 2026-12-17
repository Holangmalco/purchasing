"""지출결의서 PDF → 엑셀 자동 정리 엔진 및 로컬 실행기 통합 테스트."""

from __future__ import annotations

import importlib.util
from io import BytesIO
from pathlib import Path
import sys
from unittest.mock import patch

import openpyxl
import pytest

ROOT_DIR = Path(__file__).resolve().parent.parent
if str(ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(ROOT_DIR))

from expense_converter import (
    DEFAULT_TOTAL_FORMULA,
    ExpenseItem,
    ParsedExpensePDF,
    clean_person_name,
    clean_wrapped_text,
    create_default_template,
    create_default_template_bytes,
    export_parsed_to_bytes,
    merge_parsed_by_budget_code,
    parse_exp_pdf,
    parse_exp_pdf_detailed,
    write_items_to_workbook,
)


def _load_local_util():
    spec = importlib.util.spec_from_file_location(
        "purchasing_util_main_exp_test",
        str(ROOT_DIR / "local_tools" / "구매부서_유틸리티" / "main.py"),
    )
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


class _FakePage:
    def __init__(self, text: str = "", tables: list | None = None):
        self._text = text
        self._tables = tables or []

    def extract_text(self) -> str:
        return self._text

    def extract_tables(self) -> list:
        return self._tables


class _FakePDF:
    def __init__(self, pages: list[_FakePage]):
        self.pages = pages

    def __enter__(self):
        return self

    def __exit__(self, exc_type, exc_val, exc_tb):
        return False


STANDARD_HEADER_1 = [
    "순번",
    "계정과목",
    "비목",
    "거래처명\n(성명)",
    "사업자등록번호\n(주민등록번호)",
    "계좌정보",
    None,
    None,
    "증빙\n종류",
    "증빙\n작성일",
    "공급가액",
    "세액",
    "합계금액",
    "세부내역",
]
STANDARD_HEADER_2 = [
    None,
    None,
    None,
    None,
    None,
    "금융\n기관",
    "예금주",
    "계좌번호",
    None,
    None,
    None,
    None,
    None,
    None,
]


def test_clean_wrapped_text_and_person_name():
    assert clean_wrapped_text("네이버페\n이", prefer_join=True) == "네이버페이"
    assert clean_wrapped_text("(주)스타벅스코\n리아", prefer_join=True) == "(주)스타벅스코리아"
    assert clean_wrapped_text("NAVER\nFINANCIAL", prefer_join=True) == "NAVER FINANCIAL"
    assert clean_wrapped_text("HDMI\n케이블", prefer_join=False) == "HDMI 케이블"
    assert clean_person_name("김사\n훈") == "김사훈"


def test_parse_sample_starting_at_statement_and_card_slip():
    page1 = _FakePage(
        text="지급명세서\n지출일자 : 2026-12-28\n3/5",
        tables=[
            [
                STANDARD_HEADER_1,
                STANDARD_HEADER_2,
                [
                    "1",
                    "간접비사업비>연구지원비>기관공통지원경비>기관공통비용(소모품비)",
                    "기관공통비용\n(소모품비)",
                    "네이버페\n이",
                    "카드지출",
                    "우리은\n행",
                    "김사훈",
                    "08646015702001",
                    "과제카드",
                    "2026-11-20",
                    "31,600",
                    "0",
                    "31,600",
                    "HDMI 케이블",
                ],
                ["합계", None, None, None, None, None, None, None, None, None, "31,600", "0", "31,600", None],
            ]
        ],
    )
    page2 = _FakePage(
        text="카드매출전표\n지출비목 기관공통비용(소모품비)\n사용내역 HDMI 케이블",
        tables=[
            [
                ["거래일시", "취소시 원 거래일자"],
                ["2026-11-20 14:42:23", None],
                ["품명", "합 계", "31,600"],
                ["가맹점명", "가맹점 과세유형(조회일자)"],
                ["네이버페이", None],
            ]
        ],
    )

    with patch("expense_converter.pdfplumber.open", return_value=_FakePDF([page1, page2])):
        parsed = parse_exp_pdf_detailed("sample.pdf")

    assert parsed.budget_code == 300006
    assert parsed.pdf_total == 31600
    assert parsed.calc_total == 31600
    assert parsed.items[0].vendor == "네이버페이"
    assert parsed.items[0].vendor_source == "card_slip"


@pytest.mark.parametrize(
    "code,expected_title,expected_footer",
    [
        (
            300003,
            "붙임 1. 경영지원과 지출내역 (복리후생비 일반지출)",
            "지출항목: 기타공통지원경비 / 복리후생비 \n(예산비목코드 : 300003)",
        ),
        (
            300006,
            "붙임 1. 경영지원과 지출내역 (소모품비 일반지출)",
            "지출항목: 기타공통지원경비 / 소모품비\n(예산비목코드 : 300006)",
        ),
        (
            300009,
            "붙임 1. 경영지원과 지출내역 (지급수수료 일반지출)",
            "지출항목: 기타공통지원경비 / 지급수수료 \n(예산비목코드 : 300009)",
        ),
        (
            300015,
            "붙임 1. 경영지원과 지출내역 (부서운영비 일반지출)",
            "지출항목: 기타공통지원경비 / 부서운영비 \n(예산비목코드 : 300015)",
        ),
    ],
)
def test_budget_code_title_and_footer_mapping(code, expected_title, expected_footer):
    tpl_bytes = create_default_template_bytes(num_blank_rows=1)
    items = [ExpenseItem(seq=1, date=20261120, amount=10000, desc="품목", vendor="가맹점", person="김사훈")]
    wb = write_items_to_workbook(BytesIO(tpl_bytes), code, items, expected_total=10000)
    ws = wb["지출내역"]
    assert ws["A1"].value == expected_title
    assert ws["D4"].value == expected_footer
    assert ws["C4"].value == DEFAULT_TOTAL_FORMULA


def test_dynamic_row_expansion_and_shrinking_with_merges(tmp_path):
    # 1. 확장 (1행 양식 -> 4건 입력)
    tpl_small = create_default_template(tmp_path / "tpl1.xlsx", num_blank_rows=1)
    items_4 = [
        ExpenseItem(seq=i, date=20261100 + i, amount=5000 * i, desc=f"품목{i}", vendor=f"업체{i}", person="김사훈")
        for i in range(1, 5)
    ]
    wb_exp = write_items_to_workbook(tpl_small, 300015, items_4, expected_total=50000)
    out_exp = tmp_path / "exp.xlsx"
    wb_exp.save(out_exp)
    ws_exp = openpyxl.load_workbook(out_exp)["지출내역"]
    assert ws_exp.max_row == 7
    assert {str(r) for r in ws_exp.merged_cells.ranges} == {"A1:H1", "A7:B7"}
    assert ws_exp["C7"].value == DEFAULT_TOTAL_FORMULA

    # 2. 축소 (10행 양식 -> 1건 입력, 빈 테두리 행 완전 삭제)
    tpl_large = create_default_template(tmp_path / "tpl10.xlsx", num_blank_rows=10)
    items_1 = [ExpenseItem(seq=1, date=20261120, amount=31600, desc="HDMI 케이블", vendor="네이버페이", person="김사훈")]
    wb_shr = write_items_to_workbook(tpl_large, 300006, items_1, expected_total=31600)
    out_shr = tmp_path / "shr.xlsx"
    wb_shr.save(out_shr)
    ws_shr = openpyxl.load_workbook(out_shr)["지출내역"]
    assert ws_shr.max_row == 4
    assert {str(r) for r in ws_shr.merged_cells.ranges} == {"A1:H1", "A4:B4"}
    assert ws_shr["C4"].value == DEFAULT_TOTAL_FORMULA


def test_amount_mismatch_raises_assertion():
    tpl_bytes = create_default_template_bytes()
    items = [ExpenseItem(seq=1, date=20261120, amount=31600, desc="HDMI", vendor="네이버페이", person="김사훈")]
    with pytest.raises(AssertionError, match="합계 불일치"):
        write_items_to_workbook(BytesIO(tpl_bytes), 300006, items, expected_total=12345)


def test_local_utility_convert_expense_pdfs_to_excel(tmp_path):
    """구매부서 유틸리티(local_tools/구매부서_유틸리티/main.py)의 지출결의서 변환 함수 검증."""
    util = _load_local_util()
    assert util._expense_conv is not None

    tpl = create_default_template(tmp_path / "template.xlsx", num_blank_rows=5)
    pdf1 = tmp_path / "exp1.pdf"
    pdf2 = tmp_path / "exp2.pdf"
    pdf1.write_bytes(b"%PDF-1.4 dummy")
    pdf2.write_bytes(b"%PDF-1.4 dummy")

    def _fake_open(path_or_buf):
        name = Path(path_or_buf).name
        if name == "exp1.pdf":
            return _FakePDF(
                [
                    _FakePage(text="지출결의서 [300003]"),
                    _FakePage(
                        text="지급명세서",
                        tables=[
                            [
                                STANDARD_HEADER_1,
                                STANDARD_HEADER_2,
                                ["1", "계정", "복리후생비", "스시온\n기", "카드", "우리", "최욱창", "1", "카드", "2026-11-10", "18,000", "0", "18,000", "특근식대"],
                                ["합계", None, None, None, None, None, None, None, None, None, "18,000", "0", "18,000", None],
                            ]
                        ],
                    ),
                ]
            )
        return _FakePDF(
            [
                _FakePage(text="지출결의서 [300003]"),
                _FakePage(
                    text="지급명세서",
                    tables=[
                        [
                            STANDARD_HEADER_1,
                            STANDARD_HEADER_2,
                            ["1", "계정", "복리후생비", "김밥천국", "카드", "우리", "김사훈", "1", "카드", "2026-11-12", "12,000", "0", "12,000", "특근식대2"],
                            ["합계", None, None, None, None, None, None, None, None, None, "12,000", "0", "12,000", None],
                        ]
                    ],
                ),
            ]
        )

    logs = []
    with patch("expense_converter.pdfplumber.open", side_effect=_fake_open):
        ok, created, fail_cnt, msg = util.convert_expense_pdfs_to_excel(
            [str(pdf1), str(pdf2)],
            template_path=str(tpl),
            merge_by_code=True,
            sort_by_date=True,
            on_log=logs.append,
        )

    assert ok is True
    assert fail_cnt == 0
    assert len(created) == 1
    out_wb = openpyxl.load_workbook(created[0])
    ws = out_wb["지출내역"]
    assert ws.max_row == 5  # 5행 양식에서 2건 입력 -> 3행 삭제되어 합계행이 5행
    assert ws["A1"].value == "붙임 1. 경영지원과 지출내역 (복리후생비 일반지출)"
    assert ws["E3"].value == "스시온기"
    assert ws["C3"].value == 18000
    assert ws["C4"].value == 12000
    assert ws["C5"].value == DEFAULT_TOTAL_FORMULA
    assert {str(r) for r in ws.merged_cells.ranges} == {"A1:H1", "A5:B5"}


def test_expense_ui_and_pages_compile():
    """Streamlit expense_ui 및 1_구매추출기 구문·모듈 로드 무결성 검증."""
    import expense_ui

    assert callable(expense_ui.render_expense_converter_page)
    for rel in ("pages/1_구매추출기.py", "local_tools/구매부서_유틸리티/main.py", "expense_ui.py"):
        target = ROOT_DIR / rel
        compile(target.read_text(encoding="utf-8"), str(target), "exec")
