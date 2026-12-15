"""구매부서 유틸리티 및 스크래퍼 핵심 유틸 단위 테스트."""

import importlib.util
import pathlib
import unicodedata
import zipfile

ROOT = pathlib.Path(__file__).resolve().parent.parent


def _load_module(name: str, rel_path: str):
    spec = importlib.util.spec_from_file_location(name, str(ROOT / rel_path))
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


def test_utility_repair_name_and_page_ranges():
    util = _load_module("purchasing_util_main", "local_tools/구매부서_유틸리티/main.py")

    # macOS NFD -> NFC 복구
    nfd = unicodedata.normalize("NFD", "견적서_세종대산학협력단.pdf")
    assert util.repair_name(nfd) == "견적서_세종대산학협력단.pdf"

    # 호환용 자모 결합 복구
    jamo = "ㄱㅕㄴㅈㅓㄱㅅㅓ.pdf"
    assert util.repair_name(jamo) == "견적서.pdf"

    # 페이지 범위 파싱
    assert util.parse_page_ranges("1-3, 5, 99", 6) == [0, 1, 2, 4]
    assert util.parse_page_ranges("", 6) == []


def test_utility_korean_txt_and_pdf_ops(tmp_path):
    util = _load_module("purchasing_util_main", "local_tools/구매부서_유틸리티/main.py")

    # 1. 한글 UTF-8 / CP949 TXT -> PDF 변환 (맑은 고딕 폰트 적용 및 깨짐 없음)
    txt_utf8 = tmp_path / "한글메모_utf8.txt"
    txt_utf8.write_text("세종대학교 산학협력단 구매요청 테스트\n품목: 워크스테이션 9,000,000원\n", encoding="utf-8")
    pdf1 = tmp_path / "out1.pdf"
    ok1, out1, _ = util._convert_text_to_pdf(str(txt_utf8), str(pdf1), ".txt")
    assert ok1 and pathlib.Path(out1).stat().st_size > 1000

    txt_cp949 = tmp_path / "한글메모_cp949.txt"
    txt_cp949.write_bytes("비교견적서 확인사항 테스트\n".encode("cp949"))
    pdf2 = tmp_path / "out2.pdf"
    ok2, out2, _ = util._convert_text_to_pdf(str(txt_cp949), str(pdf2), ".txt")
    assert ok2 and pathlib.Path(out2).stat().st_size > 1000

    # 2. PDF 병합 -> 분할 -> 회전 -> 압축 -> 복구 핸들 누수 없이 통과
    merged = tmp_path / "merged.pdf"
    ok_m, out_m, _ = util.merge_pdfs([str(pdf1), str(pdf2)], output_pdf=str(merged))
    assert ok_m and pathlib.Path(out_m).exists()

    ok_s, created_s, _ = util.split_or_extract_pdf(str(merged), "1")
    assert ok_s and len(created_s) == 1

    ok_r, out_r, _ = util.rotate_pdf(str(merged), angle=90)
    assert ok_r and pathlib.Path(out_r).exists()

    ok_c, out_c, _ = util.compress_pdf(str(merged), dpi=100, quality=70)
    assert ok_c and pathlib.Path(out_c).exists()

    ok_p, out_p, _ = util.repair_and_unlock_pdf(str(merged))
    assert ok_p and pathlib.Path(out_p).exists()


def test_utility_ps51_batch_array_unwrapping():
    util = _load_module("purchasing_util_main", "local_tools/구매부서_유틸리티/main.py")
    ps_w = util._build_com_batch_ps("excel", r"C:\temp\jobs.json", excel_fit_mode="width")
    assert "$parsedJobs -is [System.Array]" in ps_w
    assert "$excel.AutomationSecurity = 3" in ps_w
    assert "$excel.PrintCommunication = $false" in ps_w
    assert "$ws.PageSetup.PrintArea = $newPa" in ps_w
    assert "인쇄영역 누락 자동 확장" in ps_w
    assert "Test-RawCellMeaningful" in ps_w
    assert "Test-DisplayTextMeaningful" in ps_w
    assert "Test-IsQuoteFooterKeyword" in ps_w
    assert "$MAX_ROW_GAP = 8" in ps_w
    assert "$MAX_COL_GAP = 4" in ps_w
    assert "의미없는 빈 행/열 자동 정리" in ps_w
    assert "$newLastCol" in ps_w
    assert "$ws.HPageBreaks.Count -eq 1" in ps_w
    assert "$($tailRows)행" in ps_w
    ps_s = util._build_com_batch_ps("excel", r"C:\temp\jobs.json", excel_fit_mode="sheet")
    assert "$ws.PageSetup.PrintArea = $newPa" in ps_s
    ps_n = util._build_com_batch_ps("excel", r"C:\temp\jobs.json", excel_fit_mode="none")
    assert "$ws.PageSetup.PrintArea = $newPa" not in ps_n


def test_scraper_extract_zip_safe_utf8_and_cp949(tmp_path, monkeypatch):
    monkeypatch.setenv("TARGET_DIR", str(tmp_path / "target"))
    scraper = _load_module("purchasing_scraper_mod", "local_tools/scraper.py")

    # 1. 현대 UTF-8 플래그 ZIP (flag_bits & 0x800) — 한글 파일명 보존 확인
    z_utf8 = tmp_path / "utf8_sample.zip"
    with zipfile.ZipFile(z_utf8, "w") as zf:
        zf.writestr("견적서_루미시스.txt", "hello")
    out_utf8 = tmp_path / "ext_utf8"
    scraper.extract_zip_safe(str(z_utf8), str(out_utf8))
    assert (out_utf8 / "견적서_루미시스.txt").exists()

    # 2. 구형 CP949 ZIP (UTF-8 플래그 미설정, raw 바이트가 CP949인 실제 Windows/rERP ZIP 재현)
    cp949_name = "견적서_베라.txt".encode("cp949")
    placeholder = b"A" * len(cp949_name)
    z_cp949 = tmp_path / "cp949_sample.zip"
    with zipfile.ZipFile(z_cp949, "w") as zf:
        zf.writestr(placeholder.decode("ascii"), b"world")
    raw_zip = z_cp949.read_bytes().replace(placeholder, cp949_name)
    z_cp949.write_bytes(raw_zip)

    out_cp949 = tmp_path / "ext_cp949"
    scraper.extract_zip_safe(str(z_cp949), str(out_cp949))
    assert (out_cp949 / "견적서_베라.txt").exists()
