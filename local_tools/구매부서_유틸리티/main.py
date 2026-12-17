# -*- coding: utf-8 -*-
"""
구매부서 유틸리티 (PDF 종합 도구 & 파일명 복구) - Purchasing Department Utility & PDF Suite
- [탭 1] PDF 종합 도구 (오프라인 100% 안전 처리)
  * 사진(JPG, PNG 등) & 서류(Word, Excel, HWP, TXT) PDF 일괄 변환 (기본값: 각 파일별 개별 변환)
  * 여러 PDF 파일 하나로 깔끔하게 합치기 (병합)
  * PDF 페이지 분할 & 특정 페이지 추출
  * PDF 고화질 용량 압축 (다이어트)
  * 누워있는 PDF 똑바로 세우기 (일괄 90도/180도 회전)
  * 오류·비대 PDF 정리 및 편집/복사 제한 잠금해제 (열기 암호 파일 제외)
- [탭 2] 한글 파일명 복구 (맥북 자소 분리 / 깨진 파일명 복구)
  * 맥북(macOS) NFD 자소 분리(ㅎㅏㄴㄱㅡㄹ) -> 윈도우 표준 NFC 결합 복구
  * 호환용 자모(Compatibility Jamo) 자모 결합 오토마타 완벽 지원
  * 압축 해제 인코딩(Mojibake) 오류 안전 복구
  * 우클릭 메뉴 등록 및 바탕화면 바로가기 지원
- 직관적인 2-탭 UI & 창 내부 드래그 앤 드롭(Drag & Drop) 완벽 지원
"""

import os
import re
import sys
import json
import queue
import threading
import unicodedata
import winreg
import ctypes
import winsound
import tempfile
import subprocess
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import customtkinter as ctk
from PIL import Image, ImageOps, ImageDraw, ImageFont
import pypdfium2 as pdfium

# 프로젝트 루트(c:\dev\purchasing)의 공통 지출결의서 변환 엔진 연결
_UTIL_DIR = os.path.dirname(os.path.abspath(__file__))
_PROJECT_ROOT = os.path.dirname(os.path.dirname(_UTIL_DIR))
if not getattr(sys, "frozen", False) and _PROJECT_ROOT not in sys.path:
    sys.path.insert(0, _PROJECT_ROOT)

try:
    import expense_converter as _expense_conv
except Exception:
    _expense_conv = None

APP_TITLE = "구매부서 유틸리티"
REG_SHELL_NAME = "PurchasingDeptUtility"
MENU_LABEL = "[구매부서 유틸리티] 파일명 복구"
MENU_BG_LABEL = "[구매부서 유틸리티] 폴더 파일명 복구"

# 지원 확장자 상수
IMAGE_EXTS = {'.jpg', '.jpeg', '.png', '.bmp', '.webp', '.gif', '.tiff'}
DOC_EXTS = {'.docx', '.doc', '.xlsx', '.xls', '.xlsm', '.pptx', '.ppt', '.hwp', '.hwpx', '.txt', '.csv'}


def _install_win32_dropfiles(widget, on_drop_callback):
    """64비트/32비트 Windows 안전 네이티브 드래그앤드롭 훅 (windnd 64비트 포인터 절삭/버퍼 오버플로우 방지)."""
    user32 = ctypes.windll.user32
    shell32 = ctypes.windll.shell32

    LONG_PTR = ctypes.c_ssize_t
    WPARAM = ctypes.c_size_t
    LPARAM = ctypes.c_ssize_t
    LRESULT = ctypes.c_ssize_t
    HWND = ctypes.c_void_p
    UINT = ctypes.c_uint
    HDROP = ctypes.c_void_p

    is_64bit = ctypes.sizeof(ctypes.c_void_p) == 8
    GetWindowLongPtrW = user32.GetWindowLongPtrW if is_64bit else user32.GetWindowLongW
    SetWindowLongPtrW = user32.SetWindowLongPtrW if is_64bit else user32.SetWindowLongW
    CallWindowProcW = user32.CallWindowProcW

    GetWindowLongPtrW.argtypes = [HWND, ctypes.c_int]
    GetWindowLongPtrW.restype = LONG_PTR
    SetWindowLongPtrW.argtypes = [HWND, ctypes.c_int, LONG_PTR]
    SetWindowLongPtrW.restype = LONG_PTR
    CallWindowProcW.argtypes = [LONG_PTR, HWND, UINT, WPARAM, LPARAM]
    CallWindowProcW.restype = LRESULT

    shell32.DragAcceptFiles.argtypes = [HWND, ctypes.c_bool]
    shell32.DragAcceptFiles.restype = None
    shell32.DragQueryFileW.argtypes = [HDROP, UINT, ctypes.c_wchar_p, UINT]
    shell32.DragQueryFileW.restype = UINT
    shell32.DragFinish.argtypes = [HDROP]
    shell32.DragFinish.restype = None

    WNDPROC = ctypes.WINFUNCTYPE(LRESULT, HWND, UINT, WPARAM, LPARAM)
    GWL_WNDPROC = -4
    WM_DROPFILES = 0x0233

    widget.update_idletasks()
    hwnd = widget.winfo_id()

    # UIPI 메시지 필터 허용 (권한 차이로 드래그앤드롭이 막히는 현상 예방)
    try:
        user32.ChangeWindowMessageFilterEx.argtypes = [HWND, UINT, ctypes.c_uint32, ctypes.c_void_p]
        user32.ChangeWindowMessageFilterEx.restype = ctypes.c_bool
        for msg_id in (WM_DROPFILES, 0x004A, 0x0049):
            user32.ChangeWindowMessageFilterEx(hwnd, msg_id, 1, None)
    except Exception:
        pass

    shell32.DragAcceptFiles(hwnd, True)
    old_wndproc = GetWindowLongPtrW(hwnd, GWL_WNDPROC)

    def _wndproc(h, msg, wp, lp):
        if msg == WM_DROPFILES:
            hdrop = HDROP(wp)
            dropped = []
            try:
                count = shell32.DragQueryFileW(hdrop, 0xFFFFFFFF, None, 0)
                for idx in range(count):
                    char_len = shell32.DragQueryFileW(hdrop, idx, None, 0)
                    if char_len > 0:
                        buf = ctypes.create_unicode_buffer(char_len + 1)
                        shell32.DragQueryFileW(hdrop, idx, buf, char_len + 1)
                        dropped.append(buf.value)
            finally:
                shell32.DragFinish(hdrop)
            if dropped:
                try:
                    on_drop_callback(dropped)
                except Exception:
                    pass
            return 0
        return CallWindowProcW(old_wndproc, h, msg, wp, lp)

    cb = WNDPROC(_wndproc)
    cb_ptr = ctypes.cast(cb, ctypes.c_void_p).value
    SetWindowLongPtrW(hwnd, GWL_WNDPROC, cb_ptr)
    # 가비지 컬렉션 방지용 참조 반환
    return cb, old_wndproc

# 한글 음절 조합 상수
CHOS = ['ㄱ', 'ㄲ', 'ㄴ', 'ㄷ', 'ㄸ', 'ㄹ', 'ㅁ', 'ㅂ', 'ㅃ', 'ㅅ', 'ㅆ', 'ㅇ', 'ㅈ', 'ㅉ', 'ㅊ', 'ㅋ', 'ㅌ', 'ㅍ', 'ㅎ']
JUNGS = ['ㅏ', 'ㅐ', 'ㅑ', 'ㅒ', 'ㅓ', 'ㅔ', 'ㅕ', 'ㅖ', 'ㅗ', 'ㅘ', 'ㅙ', 'ㅚ', 'ㅛ', 'ㅜ', 'ㅝ', 'ㅞ', 'ㅟ', 'ㅠ', 'ㅡ', 'ㅢ', 'ㅣ']
JONGS = ['', 'ㄱ', 'ㄲ', 'ㄳ', 'ㄴ', 'ㄵ', 'ㄶ', 'ㄷ', 'ㄹ', 'ㄺ', 'ㄻ', 'ㄼ', 'ㄽ', 'ㄾ', 'ㄿ', 'ㅀ', 'ㅁ', 'ㅂ', 'ㅄ', 'ㅅ', 'ㅆ', 'ㅇ', 'ㅈ', 'ㅊ', 'ㅋ', 'ㅌ', 'ㅍ', 'ㅎ']

COMPOUND_VOWELS = {
    ('ㅗ', 'ㅏ'): 'ㅘ', ('ㅗ', 'ㅐ'): 'ㅙ', ('ㅗ', 'ㅣ'): 'ㅚ',
    ('ㅜ', 'ㅓ'): 'ㅝ', ('ㅜ', 'ㅔ'): 'ㅞ', ('ㅜ', 'ㅣ'): 'ㅟ',
    ('ㅡ', 'ㅣ'): 'ㅢ'
}

COMPOUND_JONGS = {
    ('ㄱ', 'ㅅ'): 'ㄳ',
    ('ㄴ', 'ㅈ'): 'ㄵ', ('ㄴ', 'ㅎ'): 'ㄶ',
    ('ㄹ', 'ㄱ'): 'ㄺ', ('ㄹ', 'ㅁ'): 'ㄻ', ('ㄹ', 'ㅂ'): 'ㄼ',
    ('ㄹ', 'ㅅ'): 'ㄽ', ('ㄹ', 'ㅌ'): 'ㄾ', ('ㄹ', 'ㅍ'): 'ㄿ', ('ㄹ', 'ㅎ'): 'ㅀ',
    ('ㅂ', 'ㅅ'): 'ㅄ'
}


def is_cho(c: str) -> bool:
    return c in CHOS


def is_jung(c: str) -> bool:
    return c in JUNGS


def is_jong(c: str) -> bool:
    return c in JONGS and c != ''


def compose_compatibility_jamo(text: str) -> str:
    """
    브라우저, 메신저 등을 통해 다운로드되어 호환용 자모(U+3131~U+3163)로
    낱낱이 풀려버린 한글 자모들을 온전한 완성형 음절로 결합합니다.
    """
    res = []
    i = 0
    n = len(text)

    while i < n:
        c = text[i]
        if is_cho(c):
            cho = c
            if i + 1 < n and (is_jung(text[i + 1]) or (i + 2 < n and (text[i + 1], text[i + 2]) in COMPOUND_VOWELS)):
                i += 1
                jung = text[i]
                if i + 1 < n and (jung, text[i + 1]) in COMPOUND_VOWELS:
                    jung = COMPOUND_VOWELS[(jung, text[i + 1])]
                    i += 1

                jong = ''
                if i + 1 < n and is_jong(text[i + 1]):
                    next_is_vowel = (i + 2 < n and (is_jung(text[i + 2]) or (i + 3 < n and (text[i + 2], text[i + 3]) in COMPOUND_VOWELS)))
                    if not next_is_vowel:
                        if i + 2 < n and (text[i + 1], text[i + 2]) in COMPOUND_JONGS:
                            next_next_is_vowel = (i + 3 < n and is_jung(text[i + 3]))
                            if not next_next_is_vowel:
                                jong = COMPOUND_JONGS[(text[i + 1], text[i + 2])]
                                i += 2
                            else:
                                jong = text[i + 1]
                                i += 1
                        else:
                            jong = text[i + 1]
                            i += 1

                cho_idx = CHOS.index(cho)
                jung_idx = JUNGS.index(jung)
                jong_idx = JONGS.index(jong)
                syl = chr(0xAC00 + (cho_idx * 21 + jung_idx) * 28 + jong_idx)
                res.append(syl)
            else:
                res.append(cho)
        else:
            res.append(c)
        i += 1

    return ''.join(res)


def repair_name(name: str) -> str:
    """파일명의 한글 자소 분리 및 인코딩 오류를 안전하게 원복합니다."""
    step1 = unicodedata.normalize('NFC', name)
    step2 = compose_compatibility_jamo(step1)

    if step2 != name:
        return step2

    for enc in ['cp437', 'latin1', 'cp949']:
        try:
            cand = unicodedata.normalize('NFC', name.encode(enc).decode('utf-8'))
            orig_ko = sum(1 for c in name if '\uac00' <= c <= '\ud7a3')
            cand_ko = sum(1 for c in cand if '\uac00' <= c <= '\ud7a3')
            if cand_ko > orig_ko and '\ufffd' not in cand:
                return cand
        except Exception:
            pass

    return step2


def safe_rename(old_path: str, new_name: str) -> tuple[bool, str, str]:
    parent_dir = os.path.dirname(old_path)
    old_name = os.path.basename(old_path)

    if old_name == new_name:
        return False, old_name, old_name

    target_path = os.path.join(parent_dir, new_name)

    if os.path.exists(target_path) and os.path.abspath(target_path) != os.path.abspath(old_path):
        stem, ext = os.path.splitext(new_name)
        idx = 1
        while True:
            candidate_name = f"{stem} ({idx}){ext}"
            candidate_path = os.path.join(parent_dir, candidate_name)
            if not os.path.exists(candidate_path):
                target_path = candidate_path
                new_name = candidate_name
                break
            idx += 1

    try:
        temp_path = os.path.join(parent_dir, f"__tmp_fix_{idx if 'idx' in locals() else 0}_{old_name}")
        os.rename(old_path, temp_path)
        os.rename(temp_path, target_path)
        return True, old_name, new_name
    except Exception as e:
        if 'temp_path' in locals() and os.path.exists(temp_path):
            try:
                os.rename(temp_path, old_path)
            except Exception:
                pass
        return False, old_name, f"실패 ({e})"


def process_path(target_path: str) -> list[tuple[str, str]]:
    results = []
    target_path = os.path.abspath(target_path)

    if not os.path.exists(target_path):
        return results

    if os.path.isfile(target_path):
        old_name = os.path.basename(target_path)
        new_name = repair_name(old_name)
        if new_name != old_name:
            success, old_n, new_n = safe_rename(target_path, new_name)
            if success:
                results.append((old_n, new_n))
        return results

    if os.path.isdir(target_path):
        for root, dirs, files in os.walk(target_path, topdown=False):
            for fname in files:
                fpath = os.path.join(root, fname)
                new_fname = repair_name(fname)
                if new_fname != fname:
                    success, old_n, new_n = safe_rename(fpath, new_fname)
                    if success:
                        results.append((old_n, new_n))

            for dname in dirs:
                dpath = os.path.join(root, dname)
                new_dname = repair_name(dname)
                if new_dname != dname:
                    success, old_n, new_n = safe_rename(dpath, new_dname)
                    if success:
                        results.append((old_n, new_n))

        root_parent = os.path.dirname(target_path)
        root_name = os.path.basename(target_path)
        new_root_name = repair_name(root_name)
        if new_root_name != root_name and root_parent:
            success, old_n, new_n = safe_rename(target_path, new_root_name)
            if success:
                results.append((old_n, new_root_name))

    return results


# =========================================================================
# PDF 도구 엔진 (변환, 병합, 분할/추출, 압축, 회전)
# =========================================================================

def get_unique_filename(target_path: str) -> str:
    if not os.path.exists(target_path):
        return target_path
    parent = os.path.dirname(target_path)
    stem, ext = os.path.splitext(os.path.basename(target_path))
    idx = 1
    while True:
        cand = os.path.join(parent, f"{stem} ({idx}){ext}")
        if not os.path.exists(cand):
            return cand
        idx += 1


def convert_images_to_pdf(image_paths: list[str], output_pdf: str = None, merge_into_single: bool = True) -> tuple[bool, list[str], str]:
    valid_paths = [p for p in image_paths if os.path.isfile(p) and os.path.splitext(p)[1].lower() in IMAGE_EXTS]
    if not valid_paths:
        return False, [], "변환할 수 있는 사진 파일(JPG, PNG 등)이 없습니다."

    created_pdfs = []
    pil_images = []
    try:
        if merge_into_single:
            for path in valid_paths:
                with Image.open(path) as raw_img:
                    img = ImageOps.exif_transpose(raw_img)
                    if img.mode != "RGB":
                        img = img.convert("RGB")
                    else:
                        img = img.copy()
                pil_images.append(img)

            if not output_pdf:
                first_dir = os.path.dirname(valid_paths[0])
                first_name = os.path.splitext(os.path.basename(valid_paths[0]))[0]
                first_name = repair_name(first_name)
                if len(valid_paths) > 1:
                    target = os.path.join(first_dir, f"{first_name}_외{len(valid_paths)-1}장_합본.pdf")
                else:
                    target = os.path.join(first_dir, f"{first_name}.pdf")
                output_pdf = get_unique_filename(target)

            pil_images[0].save(
                output_pdf,
                "PDF",
                resolution=100.0,
                save_all=True,
                append_images=pil_images[1:]
            )
            created_pdfs.append(output_pdf)
            return True, created_pdfs, f"총 {len(valid_paths)}장의 사진을 1개의 PDF로 묶었습니다."
        else:
            for path in valid_paths:
                with Image.open(path) as raw_img:
                    img = ImageOps.exif_transpose(raw_img)
                    if img.mode != "RGB":
                        img = img.convert("RGB")
                    p_dir = os.path.dirname(path)
                    stem = os.path.splitext(os.path.basename(path))[0]
                    stem = repair_name(stem)
                    out_p = get_unique_filename(os.path.join(p_dir, f"{stem}.pdf"))
                    img.save(out_p, "PDF", resolution=100.0)
                    created_pdfs.append(out_p)

            return True, created_pdfs, f"총 {len(created_pdfs)}개의 사진을 각각 PDF로 개별 변환했습니다."
    except Exception as e:
        return False, created_pdfs, f"사진 변환 중 오류: {e}"
    finally:
        for im in pil_images:
            try:
                im.close()
            except Exception:
                pass


def _load_korean_pil_font(font_size: int = 22):
    """Windows 한글 TTF/TTC 폰트(맑은 고딕 우선)를 로드합니다."""
    win_fonts = os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts")
    candidates = [
        os.path.join(win_fonts, "malgun.ttf"),
        os.path.join(win_fonts, "malgunbd.ttf"),
        os.path.join(win_fonts, "gulim.ttc"),
        os.path.join(win_fonts, "batang.ttc"),
    ]
    for fp in candidates:
        if os.path.exists(fp):
            try:
                return ImageFont.truetype(fp, font_size)
            except Exception:
                pass
    return ImageFont.load_default()


def _read_text_with_korean_fallback(abs_in: str) -> list[str]:
    """UTF-8(BOM 포함) -> CP949/EUC-KR 순으로 안전하게 한글 텍스트를 읽습니다."""
    raw = b""
    with open(abs_in, "rb") as fb:
        raw = fb.read()
    for enc in ("utf-8-sig", "utf-8", "cp949", "euc-kr"):
        try:
            return raw.decode(enc).splitlines()
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", errors="replace").splitlines()


def _convert_text_to_pdf(abs_in: str, abs_out: str, ext: str) -> tuple[bool, str, str]:
    pages_img = []
    try:
        raw_lines = _read_text_with_korean_fallback(abs_in)
        page_w, page_h = 1240, 1754
        margin = 60
        max_text_w = page_w - margin * 2
        font = _load_korean_pil_font(22)
        line_height = 32
        max_lines_per_page = (page_h - margin * 2) // line_height

        # 긴 줄 자동 줄바꿈
        wrapped_lines = []
        measure_img = Image.new("RGB", (10, 10), color="white")
        measure_draw = ImageDraw.Draw(measure_img)
        try:
            for raw_l in raw_lines:
                line = raw_l.expandtabs(4)
                if not line:
                    wrapped_lines.append("")
                    continue
                buf = ""
                for ch in line:
                    cand = buf + ch
                    if measure_draw.textlength(cand, font=font) > max_text_w and buf:
                        wrapped_lines.append(buf)
                        buf = ch
                    else:
                        buf = cand
                if buf:
                    wrapped_lines.append(buf)
        finally:
            measure_img.close()

        if not wrapped_lines:
            wrapped_lines = [""]

        for start in range(0, len(wrapped_lines), max_lines_per_page):
            chunk = wrapped_lines[start:start + max_lines_per_page]
            img = Image.new("RGB", (page_w, page_h), color="white")
            draw = ImageDraw.Draw(img)
            y = margin
            for l_txt in chunk:
                draw.text((margin, y), l_txt, fill="black", font=font)
                y += line_height
            pages_img.append(img)

        pages_img[0].save(
            abs_out,
            "PDF",
            resolution=150.0,
            save_all=True,
            append_images=pages_img[1:]
        )
        return True, abs_out, f"텍스트 문서 변환 완료 ({ext.upper()} -> PDF)"
    except Exception as e:
        return False, "", f"텍스트 변환 실패: {e}"
    finally:
        for im in pages_img:
            try:
                im.close()
            except Exception:
                pass


def _build_com_batch_ps(app_kind: str, job_json_path: str, excel_fit_mode: str = "width") -> str:
    safe_job_json = job_json_path.replace("'", "''")
    header = f'''[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$OutputEncoding = [System.Text.Encoding]::UTF8
$parsedJobs = [System.IO.File]::ReadAllText('{safe_job_json}', [System.Text.Encoding]::UTF8) | ConvertFrom-Json
$jobs = if ($parsedJobs -is [System.Array]) {{ $parsedJobs }} else {{ @($parsedJobs) }}
'''

    if app_kind == "word":
        return header + '''$word = $null
try {
    $word = New-Object -ComObject Word.Application
    $word.Visible = $false
    $word.DisplayAlerts = 0
    foreach ($job in $jobs) {
        $doc = $null
        try {
            $doc = $word.Documents.Open($job.in, $false, $true)
            $doc.ExportAsFixedFormat($job.out, 17)
            if (Test-Path -LiteralPath $job.out) {
                [Console]::Out.WriteLine("ITEM_OK|$($job.idx)|$($job.out)")
            } else {
                [Console]::Out.WriteLine("ITEM_ERR|$($job.idx)|PDF 파일이 생성되지 않았습니다.")
            }
            [Console]::Out.Flush()
        } catch {
            [Console]::Out.WriteLine("ITEM_ERR|$($job.idx)|$($_.Exception.Message)")
            [Console]::Out.Flush()
        } finally {
            if ($doc -ne $null) {
                try { $doc.Close([ref]$false) } catch {}
                try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($doc) | Out-Null } catch {}
            }
        }
    }
} catch {
    [Console]::Out.WriteLine("FATAL|$($_.Exception.Message)")
    [Console]::Out.Flush()
} finally {
    if ($word -ne $null) {
        try { $word.Quit() } catch {}
        try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null } catch {}
    }
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
}
'''

    if app_kind == "excel":
        # Excel 스마트 인쇄영역 정리·확장 헬퍼:
        # 1) 0, -, ₩0, 수식 에러(#REF!/#DIV/0!/#N/A 등), 사용자 지정 서식 숨김값, 단독 순번(1~999)만 남은 빈 템플릿 행 무시
        # 2) 본문에서 연속 9행 이상 / 연속 5열 이상 뚝 떨어진 의미 없는 행·열(Gap)은 자동 차단
        # 3) 인쇄영역이 미설정이거나 하단에 빈 행이 과도하게 잡힌 시트도 실제 유효 본문만 깔끔하게 자동 트리밍
        excel_helper_funcs_ps = r"""
function Test-RawCellMeaningful($v) {
    if ($null -eq $v) { return $false }
    if ($v -is [double] -or $v -is [float] -or $v -is [decimal]) {
        if ([double]$v -eq 0.0) { return $false }
        return $true
    }
    if ($v -is [int] -or $v -is [long]) {
        $iv = [long]$v
        if ($iv -eq 0) { return $false }
        if ($iv -le -2146826240 -and $iv -ge -2146826290) { return $false }
        return $true
    }
    if ($v -is [bool]) { return $true }
    $s = ([string]$v).Trim()
    if ([string]::IsNullOrWhiteSpace($s)) { return $false }
    if ($s -match '^#(DIV/0!|N/A|VALUE!|REF!|NAME\?|NUM!|NULL!|CALC!|SPILL!|GETTING_DATA)$') { return $false }
    if ($s -match '^[\s\-_=~·•.,:;/\\|￦₩$€¥£0]+$') { return $false }
    return $true
}

function Test-DisplayTextMeaningful($ws, [int]$r, [int]$c) {
    try {
        $t = ([string]$ws.Cells.Item($r, $c).Text).Trim()
        if ([string]::IsNullOrWhiteSpace($t)) { return $false }
        if ($t -match '^#(DIV/0!|N/A|VALUE!|REF!|NAME\?|NUM!|NULL!|CALC!|SPILL!)$') { return $false }
        if ($t -match '^[\s\-_=~·•.,:;/\\|￦₩$€¥£0]+$') { return $false }
        return $true
    } catch {
        return $true
    }
}

function Get-ScanVal($vals, [bool]$is2d, [int]$rLo, [int]$cLo, [int]$sR1, [int]$sC1, [int]$absR, [int]$absC) {
    if ($is2d) {
        return $vals.GetValue($rLo + ($absR - $sR1), $cLo + ($absC - $sC1))
    }
    if ($absR -eq $sR1 -and $absC -eq $sC1) { return $vals }
    return $null
}

function Get-RowHidden($ws, [int]$absR, $cache) {
    if (-not $cache.ContainsKey($absR)) {
        $h = $false
        try { $h = [bool]$ws.Rows.Item($absR).Hidden } catch {}
        $cache[$absR] = $h
    }
    return [bool]$cache[$absR]
}

function Get-ColHidden($ws, [int]$absC, $cache) {
    if (-not $cache.ContainsKey($absC)) {
        $h = $false
        try { $h = [bool]$ws.Columns.Item($absC).Hidden } catch {}
        $cache[$absC] = $h
    }
    return [bool]$cache[$absC]
}

function Get-RowMeaningfulInfo($ws, $vals, [bool]$is2d, [int]$rLo, [int]$cLo, [int]$sR1, [int]$sC1, [int]$absR, [int]$cStart, [int]$cEnd, $hRowCache, $hColCache) {
    if (Get-RowHidden $ws $absR $hRowCache) {
        return @{ Hidden = $true; HasData = $false; MinR = $absR; MaxR = $absR; MinC = 0; MaxC = 0; Cols = @() }
    }
    $matchedCols = @()
    $singleSample = ""
    for ($c = $cStart; $c -le $cEnd; $c++) {
        $v = Get-ScanVal $vals $is2d $rLo $cLo $sR1 $sC1 $absR $c
        if (-not (Test-RawCellMeaningful $v)) { continue }
        if (Get-ColHidden $ws $c $hColCache) { continue }
        if (-not (Test-DisplayTextMeaningful $ws $absR $c)) { continue }
        $matchedCols += $c
        if ($matchedCols.Count -eq 1) { $singleSample = ([string]$v).Trim() }
    }
    if ($matchedCols.Count -eq 0) {
        return @{ Hidden = $false; HasData = $false; MinR = $absR; MaxR = $absR; MinC = 0; MaxC = 0; Cols = @() }
    }
    # 빈 견적 양식에 미리 채워둔 단독 순번(예: A열에 1, 2, 3... 만 있고 품명·금액 비어있는 행)은 의미없는 행으로 간주
    if ($matchedCols.Count -eq 1 -and ($singleSample -match '^\d{1,3}\.?$')) {
        return @{ Hidden = $false; HasData = $false; MinR = $absR; MaxR = $absR; MinC = 0; MaxC = 0; Cols = @() }
    }
    $minR = $absR; $maxR = $absR
    $minC = [int]$matchedCols[0]; $maxC = [int]$matchedCols[$matchedCols.Count - 1]
    foreach ($mc in $matchedCols) {
        try {
            $cObj = $ws.Cells.Item($absR, $mc)
            if ($cObj.MergeCells) {
                $ma = $cObj.MergeArea
                $mr1 = [int]$ma.Row
                $mr2 = [int]($ma.Row + $ma.Rows.Count - 1)
                $mc1 = [int]$ma.Column
                $mc2 = [int]($ma.Column + $ma.Columns.Count - 1)
                if ($mr1 -lt $minR) { $minR = $mr1 }
                if ($mr2 -gt $maxR) { $maxR = $mr2 }
                if ($mc1 -lt $minC) { $minC = $mc1 }
                if ($mc2 -gt $maxC) { $maxC = $mc2 }
            }
        } catch {}
    }
    return @{ Hidden = $false; HasData = $true; MinR = $minR; MaxR = $maxR; MinC = $minC; MaxC = $maxC; Cols = $matchedCols }
}

function Test-IsQuoteFooterKeyword($v) {
    if ($null -eq $v) { return $false }
    $s = ([string]$v).Trim()
    if ([string]::IsNullOrWhiteSpace($s)) { return $false }
    $compact = ($s -replace '\s+', '')
    return ($compact -match '(합계|총합|총액|총계|총금액|총가격|소계|공급가|부가세|부가가치세|VAT|TOTAL|SUBTOTAL|GRANDTOTAL|비고|유효기간|납기|납품일|납품기한|결제조건|결제방법|지불조건|이하여백|계좌번호|예금주|특이사항|약관|무상보증|A/S|REMARK|TERMS|VALIDITY)')
}

function Get-ColMeaningfulInfo($ws, $vals, [bool]$is2d, [int]$rLo, [int]$cLo, [int]$sR1, [int]$sC1, [int]$absC, [int]$rStart, [int]$rEnd, $hRowCache, $hColCache) {
    if (Get-ColHidden $ws $absC $hColCache) {
        return @{ Hidden = $true; HasData = $false; MinR = 0; MaxR = 0; MinC = $absC; MaxC = $absC }
    }
    $matchedRows = @()
    $minR = [int]::MaxValue; $maxR = 0; $minC = $absC; $maxC = $absC
    for ($r = $rStart; $r -le $rEnd; $r++) {
        $v = Get-ScanVal $vals $is2d $rLo $cLo $sR1 $sC1 $r $absC
        if (-not (Test-RawCellMeaningful $v)) { continue }
        if (Get-RowHidden $ws $r $hRowCache) { continue }
        if (-not (Test-DisplayTextMeaningful $ws $r $absC)) { continue }
        $matchedRows += $r
        if ($r -lt $minR) { $minR = $r }
        if ($r -gt $maxR) { $maxR = $r }
    }
    if ($matchedRows.Count -eq 0) {
        return @{ Hidden = $false; HasData = $false; MinR = 0; MaxR = 0; MinC = $absC; MaxC = $absC }
    }
    foreach ($mr in $matchedRows) {
        try {
            $cObj = $ws.Cells.Item($mr, $absC)
            if ($cObj.MergeCells) {
                $ma = $cObj.MergeArea
                $mr1 = [int]$ma.Row
                $mr2 = [int]($ma.Row + $ma.Rows.Count - 1)
                $mc1 = [int]$ma.Column
                $mc2 = [int]($ma.Column + $ma.Columns.Count - 1)
                if ($mr1 -lt $minR) { $minR = $mr1 }
                if ($mr2 -gt $maxR) { $maxR = $mr2 }
                if ($mc1 -lt $minC) { $minC = $mc1 }
                if ($mc2 -gt $maxC) { $maxC = $mc2 }
            }
        } catch {}
    }
    return @{ Hidden = $false; HasData = $true; MinR = $minR; MaxR = $maxR; MinC = $minC; MaxC = $maxC }
}
"""
        expand_print_area_ps = r"""
                    $pa = ""
                    try { $pa = [string]$ws.PageSetup.PrintArea } catch {}
                    if ($pa -notlike '*,*') {
                        try {
                            $MAX_ROW_GAP = 8
                            $MAX_COL_GAP = 4
                            $hasPa = -not [string]::IsNullOrWhiteSpace($pa)

                            $usedRange = $ws.UsedRange
                            $uFirstRow = [int]$usedRange.Row
                            $uFirstCol = [int]$usedRange.Column
                            $uLastRow = [int]($uFirstRow + $usedRange.Rows.Count - 1)
                            $uLastCol = [int]($uFirstCol + $usedRange.Columns.Count - 1)

                            $paFirstRow = 0; $paLastRow = 0; $paFirstCol = 0; $paLastCol = 0
                            if ($hasPa) {
                                $paRange = $ws.Range($pa)
                                $paFirstRow = [int]$paRange.Row
                                $paLastRow = [int]($paRange.Row + $paRange.Rows.Count - 1)
                                $paFirstCol = [int]$paRange.Column
                                $paLastCol = [int]($paRange.Column + $paRange.Columns.Count - 1)
                                $sR1 = [Math]::Max(1, [Math]::Min($uFirstRow, $paFirstRow))
                                $sR2 = [Math]::Min($uLastRow, [Math]::Max($paLastRow, $uFirstRow) + 500)
                                $sC1 = [Math]::Max(1, [Math]::Min($uFirstCol, $paFirstCol))
                                $sC2 = [Math]::Min($uLastCol, [Math]::Max($paLastCol, $uFirstCol) + 50)
                            } else {
                                $sR1 = $uFirstRow
                                $sR2 = [Math]::Min($uLastRow, $uFirstRow + 1000)
                                $sC1 = $uFirstCol
                                $sC2 = [Math]::Min($uLastCol, $uFirstCol + 60)
                            }

                            if ($sR2 -ge $sR1 -and $sC2 -ge $sC1) {
                                $scanRange = $ws.Range($ws.Cells.Item($sR1, $sC1), $ws.Cells.Item($sR2, $sC2))
                                $vals = $scanRange.Value2
                                $is2d = ($vals -is [System.Array] -and $vals.Rank -eq 2)
                                $rLo = if ($is2d) { $vals.GetLowerBound(0) } else { 0 }
                                $cLo = if ($is2d) { $vals.GetLowerBound(1) } else { 0 }
                                $hiddenRowCache = @{}
                                $hiddenColCache = @{}

                                $hasSeed = $false
                                $trimmedPaBottom = $false
                                $newFirstRow = 0; $newLastRow = 0; $newFirstCol = 0; $newLastCol = 0

                                if ($hasPa) {
                                    $hasSeed = $true
                                    $newFirstRow = $paFirstRow
                                    $newLastRow = $paLastRow
                                    $newFirstCol = $paFirstCol
                                    $newLastCol = $paLastCol

                                    # 기존 인쇄영역 하단에 의미없는 빈 행/찌꺼기 행이 13행 이상 과도하게 잡힌 경우 자동 트리밍
                                    if (($paLastRow - $paFirstRow) -gt 15) {
                                        $lastRealInPa = 0
                                        $scanTopPa = [Math]::Min($paLastRow, $sR2)
                                        $paC1 = [Math]::Max($sC1, $paFirstCol)
                                        $paC2 = [Math]::Min($sC2, $paLastCol)
                                        for ($r = $scanTopPa; $r -ge $paFirstRow; $r--) {
                                            $ri = Get-RowMeaningfulInfo $ws $vals $is2d $rLo $cLo $sR1 $sC1 $r $paC1 $paC2 $hiddenRowCache $hiddenColCache
                                            if ($ri.HasData) {
                                                $lastRealInPa = [Math]::Max($r, [int]$ri.MaxR)
                                                break
                                            }
                                        }
                                        if ($lastRealInPa -ge $paFirstRow -and ($paLastRow - $lastRealInPa) -gt 12) {
                                            $newLastRow = [Math]::Min($paLastRow, $lastRealInPa + 1)
                                            $trimmedPaBottom = $true
                                        }
                                    }
                                } else {
                                    # 인쇄영역 미설정 시트: 상단 첫 본문 영역에서 왼쪽 주 클러스터를 시드로 잡아 의미없는 멀리 떨어진 행/열 차단
                                    $seedR = 0
                                    $seedCols = @()
                                    $foundRows = 0
                                    for ($r = $sR1; $r -le $sR2; $r++) {
                                        $ri = Get-RowMeaningfulInfo $ws $vals $is2d $rLo $cLo $sR1 $sC1 $r $sC1 $sC2 $hiddenRowCache $hiddenColCache
                                        if ($ri.HasData) {
                                            if ($seedR -eq 0) { $seedR = $r }
                                            $seedCols += $ri.Cols
                                            $foundRows++
                                            if ($foundRows -ge 12) { break }
                                        } elseif ($seedR -gt 0 -and ($r - $seedR) -gt 20) {
                                            break
                                        }
                                    }
                                    if ($seedR -gt 0 -and $seedCols.Count -gt 0) {
                                        $uniqCols = @($seedCols | Sort-Object -Unique)
                                        $clusterC1 = [int]$uniqCols[0]
                                        $clusterC2 = [int]$uniqCols[0]
                                        for ($ci = 1; $ci -lt $uniqCols.Count; $ci++) {
                                            $cc = [int]$uniqCols[$ci]
                                            if (($cc - $clusterC2) -le ($MAX_COL_GAP + 1)) {
                                                $clusterC2 = $cc
                                            } else {
                                                break
                                            }
                                        }
                                        $hasSeed = $true
                                        $newFirstRow = $seedR
                                        $newLastRow = $seedR
                                        $newFirstCol = $clusterC1
                                        $newLastCol = $clusterC2
                                    }
                                }

                                if ($hasSeed) {
                                    # 0단계: 양식 중간 빈 품목 행(10~30줄 공란) 아래에 있는 '총 합계/부가세/비고/유효기간/납기/이하여백' 행을 우선 확보해 절대 잘리지 않도록 보호
                                    if (-not $trimmedPaBottom) {
                                        $kwLookahead = if ($hasPa) { 35 } else { 120 }
                                        $kwMaxR = [Math]::Min($sR2, $newLastRow + $kwLookahead)
                                        $kwC1 = [Math]::Max($sC1, $newFirstCol - $MAX_COL_GAP)
                                        $kwC2 = [Math]::Min($sC2, $newLastCol + $MAX_COL_GAP)
                                        $lastKwRow = 0
                                        for ($r = $newLastRow + 1; $r -le $kwMaxR; $r++) {
                                            if (Get-RowHidden $ws $r $hiddenRowCache) { continue }
                                            $rowHasKw = $false
                                            $kwMinC = [int]::MaxValue; $kwMaxC = 0; $kwBotR = $r
                                            for ($c = $kwC1; $c -le $kwC2; $c++) {
                                                $v = Get-ScanVal $vals $is2d $rLo $cLo $sR1 $sC1 $r $c
                                                if (-not (Test-IsQuoteFooterKeyword $v)) { continue }
                                                if (Get-ColHidden $ws $c $hiddenColCache) { continue }
                                                if (-not (Test-DisplayTextMeaningful $ws $r $c)) { continue }
                                                $rowHasKw = $true
                                                if ($c -lt $kwMinC) { $kwMinC = $c }
                                                if ($c -gt $kwMaxC) { $kwMaxC = $c }
                                                try {
                                                    $cObj = $ws.Cells.Item($r, $c)
                                                    if ($cObj.MergeCells) {
                                                        $ma = $cObj.MergeArea
                                                        $mr2 = [int]($ma.Row + $ma.Rows.Count - 1)
                                                        $mc1 = [int]$ma.Column
                                                        $mc2 = [int]($ma.Column + $ma.Columns.Count - 1)
                                                        if ($mr2 -gt $kwBotR) { $kwBotR = $mr2 }
                                                        if ($mc1 -lt $kwMinC) { $kwMinC = $mc1 }
                                                        if ($mc2 -gt $kwMaxC) { $kwMaxC = $mc2 }
                                                    }
                                                } catch {}
                                            }
                                            if ($rowHasKw) {
                                                $lastKwRow = [Math]::Max($lastKwRow, $kwBotR)
                                                if ($kwMinC -lt $newFirstCol -and ($newFirstCol - $kwMinC) -le ($MAX_COL_GAP + 1)) { $newFirstCol = $kwMinC }
                                                if ($kwMaxC -gt $newLastCol -and ($kwMaxC - $newLastCol) -le ($MAX_COL_GAP + 1)) { $newLastCol = $kwMaxC }
                                            }
                                        }
                                        if ($lastKwRow -gt $newLastRow) {
                                            $newLastRow = $lastKwRow
                                        }
                                    }

                                    # 4방향 연속성(Gap Guard) 기반 안전 확장 (최대 4패스 수렴)
                                    for ($pass = 0; $pass -lt 4; $pass++) {
                                        $prevR1 = $newFirstRow; $prevR2 = $newLastRow
                                        $prevC1 = $newFirstCol; $prevC2 = $newLastCol

                                        # 1) 하단 확장 (기존 인쇄영역 하단 과다 빈행을 방금 트리밍한 경우는 재확장 금지)
                                        if (-not $trimmedPaBottom) {
                                            $gap = 0
                                            $cWin1 = [Math]::Max($sC1, $newFirstCol - $MAX_COL_GAP)
                                            $cWin2 = [Math]::Min($sC2, $newLastCol + $MAX_COL_GAP)
                                            for ($r = $newLastRow + 1; $r -le $sR2; $r++) {
                                                $ri = Get-RowMeaningfulInfo $ws $vals $is2d $rLo $cLo $sR1 $sC1 $r $cWin1 $cWin2 $hiddenRowCache $hiddenColCache
                                                if ($ri.Hidden) { continue }
                                                if ($ri.HasData) {
                                                    if ([int]$ri.MaxR -gt $newLastRow) { $newLastRow = [int]$ri.MaxR }
                                                    if ([int]$ri.MinC -lt $newFirstCol -and ($newFirstCol - [int]$ri.MinC) -le ($MAX_COL_GAP + 1)) { $newFirstCol = [int]$ri.MinC }
                                                    if ([int]$ri.MaxC -gt $newLastCol -and ([int]$ri.MaxC - $newLastCol) -le ($MAX_COL_GAP + 1)) { $newLastCol = [int]$ri.MaxC }
                                                    $cWin1 = [Math]::Max($sC1, $newFirstCol - $MAX_COL_GAP)
                                                    $cWin2 = [Math]::Min($sC2, $newLastCol + $MAX_COL_GAP)
                                                    $gap = 0
                                                } else {
                                                    $gap++
                                                    if ($gap -gt $MAX_ROW_GAP) { break }
                                                }
                                            }
                                        }

                                        # 2) 상단 확장
                                        $gap = 0
                                        $cWin1 = [Math]::Max($sC1, $newFirstCol - $MAX_COL_GAP)
                                        $cWin2 = [Math]::Min($sC2, $newLastCol + $MAX_COL_GAP)
                                        for ($r = $newFirstRow - 1; $r -ge $sR1; $r--) {
                                            $ri = Get-RowMeaningfulInfo $ws $vals $is2d $rLo $cLo $sR1 $sC1 $r $cWin1 $cWin2 $hiddenRowCache $hiddenColCache
                                            if ($ri.Hidden) { continue }
                                            if ($ri.HasData) {
                                                if ([int]$ri.MinR -lt $newFirstRow) { $newFirstRow = [int]$ri.MinR }
                                                if ([int]$ri.MinC -lt $newFirstCol -and ($newFirstCol - [int]$ri.MinC) -le ($MAX_COL_GAP + 1)) { $newFirstCol = [int]$ri.MinC }
                                                if ([int]$ri.MaxC -gt $newLastCol -and ([int]$ri.MaxC - $newLastCol) -le ($MAX_COL_GAP + 1)) { $newLastCol = [int]$ri.MaxC }
                                                $gap = 0
                                            } else {
                                                $gap++
                                                if ($gap -gt $MAX_ROW_GAP) { break }
                                            }
                                        }

                                        # 3) 우측 확장 (현재 유효 행 구간 내에서만 탐색해 멀리 아래쪽 찌꺼기 열 차단)
                                        $gap = 0
                                        for ($c = $newLastCol + 1; $c -le $sC2; $c++) {
                                            $ci = Get-ColMeaningfulInfo $ws $vals $is2d $rLo $cLo $sR1 $sC1 $c $newFirstRow $newLastRow $hiddenRowCache $hiddenColCache
                                            if ($ci.Hidden) { continue }
                                            if ($ci.HasData) {
                                                if ([int]$ci.MaxC -gt $newLastCol) { $newLastCol = [int]$ci.MaxC }
                                                $gap = 0
                                            } else {
                                                $gap++
                                                if ($gap -gt $MAX_COL_GAP) { break }
                                            }
                                        }

                                        # 4) 좌측 확장
                                        $gap = 0
                                        for ($c = $newFirstCol - 1; $c -ge $sC1; $c--) {
                                            $ci = Get-ColMeaningfulInfo $ws $vals $is2d $rLo $cLo $sR1 $sC1 $c $newFirstRow $newLastRow $hiddenRowCache $hiddenColCache
                                            if ($ci.Hidden) { continue }
                                            if ($ci.HasData) {
                                                if ([int]$ci.MinC -lt $newFirstCol) { $newFirstCol = [int]$ci.MinC }
                                                $gap = 0
                                            } else {
                                                $gap++
                                                if ($gap -gt $MAX_COL_GAP) { break }
                                            }
                                        }

                                        if ($newFirstRow -eq $prevR1 -and $newLastRow -eq $prevR2 -and $newFirstCol -eq $prevC1 -and $newLastCol -eq $prevC2) {
                                            break
                                        }
                                    }

                                    # 본문 인접 도형/도장/서명 이미지만 포함 (멀리 떨어진 떠돌이 도형 제외)
                                    try {
                                        foreach ($sh in $ws.Shapes) {
                                            try {
                                                if ($sh.Visible -eq 0) { continue }
                                                $shTopR = [int]$sh.TopLeftCell.Row
                                                $shBotR = [int]$sh.BottomRightCell.Row
                                                $shLeftC = [int]$sh.TopLeftCell.Column
                                                $shRightC = [int]$sh.BottomRightCell.Column
                                                $nearVert = ($shTopR -le ($newLastRow + $MAX_ROW_GAP) -and $shBotR -ge ($newFirstRow - $MAX_ROW_GAP))
                                                $nearHoriz = ($shLeftC -le ($newLastCol + $MAX_COL_GAP) -and $shRightC -ge ($newFirstCol - $MAX_COL_GAP))
                                                if ($nearVert -and $nearHoriz) {
                                                    if ($shTopR -lt $newFirstRow) { $newFirstRow = $shTopR }
                                                    if ($shBotR -gt $newLastRow -and $shBotR -le ($newLastRow + 15)) { $newLastRow = $shBotR }
                                                    if ($shLeftC -lt $newFirstCol) { $newFirstCol = $shLeftC }
                                                    if ($shRightC -gt $newLastCol -and $shRightC -le ($newLastCol + 8)) { $newLastCol = $shRightC }
                                                }
                                            } catch {}
                                        }
                                    } catch {}

                                    if (-not $hasPa) {
                                        if ($newFirstRow -le 3) { $newFirstRow = 1 }
                                        if ($newFirstCol -le 2) { $newFirstCol = 1 }
                                    }

                                    if ($hasPa) {
                                        if ($newFirstRow -ne $paFirstRow -or $newLastRow -ne $paLastRow -or $newFirstCol -ne $paFirstCol -or $newLastCol -ne $paLastCol) {
                                            $newPa = $ws.Range($ws.Cells.Item($newFirstRow, $newFirstCol), $ws.Cells.Item($newLastRow, $newLastCol)).Address($true, $true)
                                            $ws.PageSetup.PrintArea = $newPa
                                            if ($newFirstRow -lt $paFirstRow -or $newLastRow -gt $paLastRow -or $newFirstCol -lt $paFirstCol -or $newLastCol -gt $paLastCol) {
                                                [Console]::Out.WriteLine("INFO|인쇄영역 누락 자동 확장: '$($ws.Name)' ($pa -> $newPa)")
                                            } else {
                                                [Console]::Out.WriteLine("INFO|의미없는 빈 행 자동 정리: '$($ws.Name)' ($pa -> $newPa)")
                                            }
                                            [Console]::Out.Flush()
                                        }
                                    } else {
                                        if ($newLastRow -lt $uLastRow -or $newLastCol -lt $uLastCol -or $newFirstRow -gt $uFirstRow -or $newFirstCol -gt $uFirstCol) {
                                            $newPa = $ws.Range($ws.Cells.Item($newFirstRow, $newFirstCol), $ws.Cells.Item($newLastRow, $newLastCol)).Address($true, $true)
                                            $ws.PageSetup.PrintArea = $newPa
                                            [Console]::Out.WriteLine("INFO|의미없는 빈 행/열 자동 정리: '$($ws.Name)' (UsedRange -> $newPa)")
                                            [Console]::Out.Flush()
                                        }
                                    }
                                }
                            }
                        } catch {}
                    }
"""
        fit_ps = ""
        helper_block = ""
        if excel_fit_mode == "width":
            helper_block = excel_helper_funcs_ps
            fit_ps = f"""
            try {{ $excel.PrintCommunication = $false }} catch {{}}
            $widthCandidates = @()
            foreach ($ws in $wb.Worksheets) {{
                try {{
                    if ($ws.Visible -ne -1) {{ continue }}
{expand_print_area_ps}
                    $ws.PageSetup.Zoom = $false
                    $ws.PageSetup.FitToPagesWide = 1
                    $ws.PageSetup.FitToPagesTall = $false
                    $widthCandidates += $ws
                }} catch {{}}
            }}
            try {{ $excel.PrintCommunication = $true }} catch {{}}
            foreach ($ws in $widthCandidates) {{
                try {{
                    if ($ws.HPageBreaks.Count -eq 1) {{
                        $effFirstRow = 1
                        $effLastRow = 0
                        $curPa = ""
                        try {{ $curPa = [string]$ws.PageSetup.PrintArea }} catch {{}}
                        if (-not [string]::IsNullOrWhiteSpace($curPa) -and ($curPa -notlike '*,*')) {{
                            $rObj = $ws.Range($curPa)
                            $effFirstRow = [int]$rObj.Row
                            $effLastRow = [int]($rObj.Row + $rObj.Rows.Count - 1)
                        }} else {{
                            $uObj = $ws.UsedRange
                            $effFirstRow = [int]$uObj.Row
                            $effLastRow = [int]($uObj.Row + $uObj.Rows.Count - 1)
                        }}
                        $brkRow = [int]$ws.HPageBreaks.Item(1).Location.Row
                        $totalRows = [Math]::Max(1, $effLastRow - $effFirstRow + 1)
                        $tailRows = $effLastRow - $brkRow + 1
                        if ($tailRows -gt 0 -and ($tailRows -le 10 -or ($tailRows / [double]$totalRows) -le 0.25)) {{
                            $ws.PageSetup.FitToPagesTall = 1
                            [Console]::Out.WriteLine("INFO|하단 자투리($($tailRows)행) 1페이지 자동 맞춤: '$($ws.Name)'")
                            [Console]::Out.Flush()
                        }}
                    }}
                }} catch {{}}
            }}
"""
        elif excel_fit_mode == "sheet":
            helper_block = excel_helper_funcs_ps
            fit_ps = f"""
            try {{ $excel.PrintCommunication = $false }} catch {{}}
            foreach ($ws in $wb.Worksheets) {{
                try {{
                    if ($ws.Visible -ne -1) {{ continue }}
{expand_print_area_ps}
                    $ws.PageSetup.Zoom = $false
                    $ws.PageSetup.FitToPagesWide = 1
                    $ws.PageSetup.FitToPagesTall = 1
                }} catch {{}}
            }}
            try {{ $excel.PrintCommunication = $true }} catch {{}}
"""
        return header + helper_block + f'''$excel = $null
$spawnedPids = @()
try {{
    $beforePids = @(Get-Process -Name EXCEL -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
    $excel = New-Object -ComObject Excel.Application
    $afterPids = @(Get-Process -Name EXCEL -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
    $spawnedPids = @($afterPids | Where-Object {{ $beforePids -notcontains $_ }})
    foreach ($sp in $spawnedPids) {{
        [Console]::Out.WriteLine("SPAWNED_PID|$sp")
        [Console]::Out.Flush()
    }}
    $excel.Visible = $false
    $excel.DisplayAlerts = $false
    $excel.AskToUpdateLinks = $false
    $excel.AlertBeforeOverwriting = $false
    try {{ $excel.EnableEvents = $false }} catch {{}}
    try {{ $excel.ScreenUpdating = $false }} catch {{}}
    try {{ $excel.AutomationSecurity = 3 }} catch {{}}
    foreach ($job in $jobs) {{
        $wb = $null
        try {{
            $wb = $excel.Workbooks.Open($job.in, 0, $true, [Type]::Missing, "", "", $true)
{fit_ps}
            $wb.ExportAsFixedFormat(0, $job.out)
            if (Test-Path -LiteralPath $job.out) {{
                [Console]::Out.WriteLine("ITEM_OK|$($job.idx)|$($job.out)")
            }} else {{
                [Console]::Out.WriteLine("ITEM_ERR|$($job.idx)|PDF 파일이 생성되지 않았습니다.")
            }}
            [Console]::Out.Flush()
        }} catch {{
            [Console]::Out.WriteLine("ITEM_ERR|$($job.idx)|$($_.Exception.Message)")
            [Console]::Out.Flush()
        }} finally {{
            if ($wb -ne $null) {{
                try {{ $wb.Close($false) }} catch {{}}
                try {{ [System.Runtime.InteropServices.Marshal]::ReleaseComObject($wb) | Out-Null }} catch {{}}
            }}
        }}
    }}
}} catch {{
    [Console]::Out.WriteLine("FATAL|$($_.Exception.Message)")
    [Console]::Out.Flush()
}} finally {{
    if ($excel -ne $null) {{
        try {{ $excel.Quit() }} catch {{}}
        try {{ [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null }} catch {{}}
    }}
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
    if ($spawnedPids.Count -gt 0) {{
        Start-Sleep -Milliseconds 300
        foreach ($sp in $spawnedPids) {{
            try {{
                $pObj = Get-Process -Id $sp -ErrorAction SilentlyContinue
                if ($pObj -ne $null) {{ Stop-Process -Id $sp -Force -ErrorAction SilentlyContinue }}
            }} catch {{}}
        }}
    }}
}}
'''

    if app_kind == "ppt":
        return header + '''$ppt = $null
try {
    $ppt = New-Object -ComObject PowerPoint.Application
    foreach ($job in $jobs) {
        $pres = $null
        try {
            $pres = $ppt.Presentations.Open($job.in, $true, $false, $false)
            $pres.SaveAs($job.out, 32)
            if (Test-Path -LiteralPath $job.out) {
                [Console]::Out.WriteLine("ITEM_OK|$($job.idx)|$($job.out)")
            } else {
                [Console]::Out.WriteLine("ITEM_ERR|$($job.idx)|PDF 파일이 생성되지 않았습니다.")
            }
            [Console]::Out.Flush()
        } catch {
            [Console]::Out.WriteLine("ITEM_ERR|$($job.idx)|$($_.Exception.Message)")
            [Console]::Out.Flush()
        } finally {
            if ($pres -ne $null) {
                try { $pres.Close() } catch {}
                try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($pres) | Out-Null } catch {}
            }
        }
    }
} catch {
    [Console]::Out.WriteLine("FATAL|$($_.Exception.Message)")
    [Console]::Out.Flush()
} finally {
    if ($ppt -ne $null) {
        try { $ppt.Quit() } catch {}
        try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($ppt) | Out-Null } catch {}
    }
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
}
'''

    # HWP / HWPX: 1개 HwpObject 인스턴스 재사용 + 알림창 자동응답 + 보안모듈 자동연결 + 좀비 프로세스 방지
    return header + '''$hwp = $null
$spawnedPids = @()
try {
    $beforePids = @(Get-Process -Name Hwp -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
    $hwp = New-Object -ComObject HWPFrame.HwpObject
    $afterPids = @(Get-Process -Name Hwp -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
    $spawnedPids = @($afterPids | Where-Object { $beforePids -notcontains $_ })
    foreach ($sp in $spawnedPids) {
        [Console]::Out.WriteLine("SPAWNED_PID|$sp")
        [Console]::Out.Flush()
    }

    $regModPath = "HKCU:\\Software\\HNC\\HwpAutomation\\Modules"
    $hasSecMod = $false
    if (Test-Path $regModPath) {
        try {
            $props = (Get-ItemProperty -Path $regModPath -ErrorAction SilentlyContinue).PSObject.Properties | Where-Object { $_.Name -notlike "PS*" }
            foreach ($pr in $props) {
                if ($pr.Name) {
                    try {
                        if ($hwp.RegisterModule("FilePathCheckDLL", [string]$pr.Name)) {
                            $hasSecMod = $true
                            break
                        }
                    } catch {}
                }
            }
        } catch {}
    }
    if (-not $hasSecMod) {
        [Console]::Out.WriteLine("INFO|한글 보안 승인 창이 뜨면 [모두 허용]을 한 번만 눌러주세요 (남은 HWP 연속 자동 변환)")
        [Console]::Out.Flush()
    }

    try { $hwp.SetMessageBoxMode(0x00022011) } catch {}

    foreach ($job in $jobs) {
        try {
            $opened = $hwp.Open($job.in, "", "forceopen:true;versionwarning:false;suspendpassword:true")
            if (-not $opened) {
                [Console]::Out.WriteLine("ITEM_ERR|$($job.idx)|한글 문서 열기 실패 (암호 설정·손상 또는 보안 승인 거부)")
                [Console]::Out.Flush()
                continue
            }
            $hwp.SaveAs($job.out, "PDF") | Out-Null
            try { $hwp.Clear(1) } catch {}
            if (Test-Path -LiteralPath $job.out) {
                [Console]::Out.WriteLine("ITEM_OK|$($job.idx)|$($job.out)")
            } else {
                [Console]::Out.WriteLine("ITEM_ERR|$($job.idx)|PDF 파일이 생성되지 않았습니다 (보안 승인 거부 또는 저장 오류)")
            }
            [Console]::Out.Flush()
        } catch {
            try { $hwp.Clear(1) } catch {}
            [Console]::Out.WriteLine("ITEM_ERR|$($job.idx)|$($_.Exception.Message)")
            [Console]::Out.Flush()
        }
    }
} catch {
    [Console]::Out.WriteLine("FATAL|$($_.Exception.Message)")
    [Console]::Out.Flush()
} finally {
    if ($hwp -ne $null) {
        try { $hwp.SetMessageBoxMode(0) } catch {}
        try { $hwp.Quit() } catch {}
        try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($hwp) | Out-Null } catch {}
    }
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
    if ($spawnedPids.Count -gt 0) {
        Start-Sleep -Milliseconds 300
        foreach ($sp in $spawnedPids) {
            try {
                $pObj = Get-Process -Id $sp -ErrorAction SilentlyContinue
                if ($pObj -ne $null) { Stop-Process -Id $sp -Force -ErrorAction SilentlyContinue }
            } catch {}
        }
    }
}
'''


def _format_com_error_detail(err: str) -> str:
    if "80040154" in err or "클래스가 등록되지 않았습니다" in err:
        return "PC에 해당 프로그램(MS Office/한글)이 설치되어 있지 않습니다."
    if "800A03EC" in err:
        return "엑셀 인쇄/PDF 설정 오류 (Windows 'Microsoft Print to PDF' 가상 프린터 확인 필요)"
    return "해당 프로그램이 PC에 설치되어 있어야 합니다."


def _kill_pid_force(pid: int) -> None:
    try:
        si = subprocess.STARTUPINFO()
        si.dwFlags |= subprocess.STARTF_USESHOWWINDOW
        si.wShowWindow = subprocess.SW_HIDE
        subprocess.run(
            ["taskkill", "/PID", str(pid), "/F"],
            capture_output=True,
            startupinfo=si,
            timeout=5
        )
    except Exception:
        pass


def _run_com_batch_group(
    app_kind: str,
    group_jobs: list[dict],
    excel_fit_mode: str = "width",
    on_progress=None
) -> dict[int, tuple[bool, str, str]]:
    """동일 프로그램(HWP/Word/Excel/PPT) 문서들을 COM 인스턴스 1개로 일괄 변환합니다."""
    results = {}
    uid = f"{os.getpid()}_{threading.get_ident()}_{abs(hash(group_jobs[0]['in'])) & 0xffffffff}"
    job_file = os.path.join(tempfile.gettempdir(), f"_conv_jobs_{uid}.json")
    ps_file = os.path.join(tempfile.gettempdir(), f"_conv_{uid}.ps1")
    spawned_pids = []
    timed_out = [False]
    fatal_err = [""]
    proc = None
    timer = None

    try:
        with open(job_file, "w", encoding="utf-8") as jf:
            json.dump(group_jobs, jf, ensure_ascii=False)
        ps_code = _build_com_batch_ps(app_kind, job_file, excel_fit_mode=excel_fit_mode)
        with open(ps_file, "w", encoding="utf-8-sig") as pf:
            pf.write(ps_code)

        si = subprocess.STARTUPINFO()
        si.dwFlags |= subprocess.STARTF_USESHOWWINDOW
        si.wShowWindow = subprocess.SW_HIDE

        proc = subprocess.Popen(
            ['powershell', '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', ps_file],
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            text=True,
            encoding='utf-8',
            errors='replace',
            startupinfo=si,
            bufsize=1
        )

        stderr_chunks = []

        def _drain_stderr():
            try:
                if proc.stderr:
                    stderr_chunks.append(proc.stderr.read())
            except Exception:
                pass

        stderr_thread = threading.Thread(target=_drain_stderr, daemon=True)
        stderr_thread.start()

        timeout_sec = 90 + 30 * len(group_jobs)

        def _on_timeout():
            timed_out[0] = True
            try:
                if proc and proc.poll() is None:
                    proc.kill()
            except Exception:
                pass
            for sp in list(spawned_pids):
                _kill_pid_force(sp)

        timer = threading.Timer(timeout_sec, _on_timeout)
        timer.daemon = True
        timer.start()

        job_by_idx = {j["idx"]: j for j in group_jobs}
        fit_desc = ""
        if app_kind == "excel":
            if excel_fit_mode == "width":
                fit_desc = " [너비 1페이지 맞춤]"
            elif excel_fit_mode == "sheet":
                fit_desc = " [시트 전체 1장 맞춤]"

        if proc.stdout:
            for raw_line in proc.stdout:
                line = raw_line.strip()
                if not line:
                    continue
                if line.startswith("SPAWNED_PID|"):
                    pid_str = line.split("|", 1)[1].strip()
                    if pid_str.isdigit():
                        spawned_pids.append(int(pid_str))
                elif line.startswith("INFO|"):
                    info_msg = line.split("|", 1)[1].strip()
                    if on_progress and info_msg:
                        on_progress("info", info_msg)
                elif line.startswith("ITEM_OK|"):
                    parts = line.split("|", 2)
                    if len(parts) == 3 and parts[1].isdigit():
                        idx = int(parts[1])
                        out_p = parts[2]
                        ext_u = os.path.splitext(job_by_idx[idx]["in"])[1].upper()
                        msg = f"문서 변환 성공 ({ext_u} -> PDF{fit_desc})"
                        results[idx] = (True, out_p, msg)
                        if on_progress:
                            on_progress("item_ok", (job_by_idx[idx]["in"], out_p, msg))
                elif line.startswith("ITEM_ERR|"):
                    parts = line.split("|", 2)
                    if len(parts) == 3 and parts[1].isdigit():
                        idx = int(parts[1])
                        err_m = parts[2].strip()
                        msg = f"변환 실패: {err_m}"
                        results[idx] = (False, "", msg)
                        if on_progress:
                            on_progress("item_err", (job_by_idx[idx]["in"], msg))
                    elif len(parts) == 3 and not fatal_err[0]:
                        fatal_err[0] = parts[2].strip()
                elif line.startswith("FATAL|"):
                    fatal_err[0] = line.split("|", 1)[1].strip()

        stderr_thread.join(timeout=3)
        stderr_txt = "".join(stderr_chunks).strip()
        proc.wait(timeout=5)

        fallback_err = ""
        if timed_out[0]:
            fallback_err = f"변환 시간 초과({timeout_sec}초) — 한글/오피스 보안 승인 또는 팝업 대기 상태로 중단되었습니다."
        elif fatal_err[0]:
            fallback_err = f"변환 실패: {fatal_err[0]} ({_format_com_error_detail(fatal_err[0])})"
        elif stderr_txt:
            fallback_err = f"변환 실패: {stderr_txt} ({_format_com_error_detail(stderr_txt)})"
        else:
            fallback_err = "변환 실패: PDF 파일이 생성되지 않았습니다."

        for j in group_jobs:
            if j["idx"] not in results:
                results[j["idx"]] = (False, "", fallback_err)
                if on_progress:
                    on_progress("item_err", (j["in"], fallback_err))
    except Exception as e:
        err_msg = f"변환 중 오류 발생: {e}"
        for j in group_jobs:
            if j["idx"] not in results:
                results[j["idx"]] = (False, "", err_msg)
                if on_progress:
                    on_progress("item_err", (j["in"], err_msg))
    finally:
        if timer:
            timer.cancel()
        if proc and proc.poll() is None:
            try:
                proc.kill()
            except Exception:
                pass
        for tmp_p in (job_file, ps_file):
            if os.path.exists(tmp_p):
                try:
                    os.remove(tmp_p)
                except Exception:
                    pass

    return results


def convert_docs_batch_to_pdf(
    doc_paths: list[str],
    excel_fit_mode: str = "width",
    output_map: dict[str, str] = None,
    on_progress=None
) -> list[tuple[str, bool, str, str]]:
    """여러 문서를 앱 종류(HWP/Word/Excel/PPT/Text)별로 묶어 COM 1회 부팅으로 고속 일괄 변환합니다."""
    output_map = output_map or {}
    ext_to_kind = {
        '.hwp': 'hwp', '.hwpx': 'hwp',
        '.docx': 'word', '.doc': 'word',
        '.xlsx': 'excel', '.xls': 'excel', '.xlsm': 'excel',
        '.pptx': 'ppt', '.ppt': 'ppt',
        '.txt': 'text', '.csv': 'text',
    }

    results_by_idx = {}
    groups = {'hwp': [], 'word': [], 'excel': [], 'ppt': []}
    reserved_outs = set()

    for idx, doc_path in enumerate(doc_paths):
        if not os.path.isfile(doc_path):
            msg = "파일이 존재하지 않습니다."
            results_by_idx[idx] = (False, "", msg)
            if on_progress:
                on_progress("item_err", (doc_path, msg))
            continue

        ext = os.path.splitext(doc_path)[1].lower()
        kind = ext_to_kind.get(ext)
        if not kind:
            msg = f"지원되지 않는 문서 확장자입니다: {ext}"
            results_by_idx[idx] = (False, "", msg)
            if on_progress:
                on_progress("item_err", (doc_path, msg))
            continue

        abs_in = os.path.abspath(doc_path)
        if doc_path in output_map and output_map[doc_path]:
            abs_out = os.path.abspath(output_map[doc_path])
        else:
            p_dir = os.path.dirname(abs_in)
            stem = repair_name(os.path.splitext(os.path.basename(abs_in))[0])
            cand = get_unique_filename(os.path.join(p_dir, f"{stem}.pdf"))
            suffix_i = 1
            while os.path.normcase(cand) in reserved_outs or os.path.exists(cand):
                cand = os.path.join(p_dir, f"{stem} ({suffix_i}).pdf")
                suffix_i += 1
            abs_out = os.path.abspath(cand)
        reserved_outs.add(os.path.normcase(abs_out))

        if kind == 'text':
            ok, out_p, msg = _convert_text_to_pdf(abs_in, abs_out, ext)
            results_by_idx[idx] = (ok, out_p, msg)
            if on_progress:
                if ok:
                    on_progress("item_ok", (abs_in, out_p, msg))
                else:
                    on_progress("item_err", (abs_in, msg))
        else:
            groups[kind].append({"idx": idx, "in": abs_in, "out": abs_out})

    for kind in ('hwp', 'word', 'excel', 'ppt'):
        if groups[kind]:
            grp_res = _run_com_batch_group(
                kind,
                groups[kind],
                excel_fit_mode=excel_fit_mode,
                on_progress=on_progress
            )
            results_by_idx.update(grp_res)

    return [
        (doc_paths[i], *results_by_idx.get(i, (False, "", "변환 결과가 없습니다.")))
        for i in range(len(doc_paths))
    ]


def convert_doc_to_pdf(doc_path: str, output_pdf: str = None, excel_fit_mode: str = "width") -> tuple[bool, str, str]:
    out_map = {doc_path: output_pdf} if output_pdf else None
    res = convert_docs_batch_to_pdf([doc_path], excel_fit_mode=excel_fit_mode, output_map=out_map)
    _, ok, out_p, msg = res[0]
    return ok, out_p, msg


def merge_pdfs(pdf_paths: list[str], output_pdf: str = None, sort_by_name: bool = True) -> tuple[bool, str, str]:
    valid_pdfs = [p for p in pdf_paths if os.path.isfile(p) and p.lower().endswith('.pdf')]
    if len(valid_pdfs) < 2:
        return False, "", "PDF를 합치려면 최소 2개 이상의 PDF 파일이 필요합니다."

    if sort_by_name:
        valid_pdfs.sort(key=lambda x: os.path.basename(x).lower())

    dest_doc = None
    try:
        dest_doc = pdfium.PdfDocument.new()
        total_pages = 0
        for p in valid_pdfs:
            src_doc = pdfium.PdfDocument(p)
            try:
                total_pages += len(src_doc)
                dest_doc.import_pages(src_doc)
            finally:
                src_doc.close()

        if not output_pdf:
            p_dir = os.path.dirname(valid_pdfs[0])
            first_name = os.path.splitext(os.path.basename(valid_pdfs[0]))[0]
            first_name = repair_name(first_name)
            target = os.path.join(p_dir, f"{first_name}_외{len(valid_pdfs)-1}개_합본.pdf")
            output_pdf = get_unique_filename(target)

        dest_doc.save(output_pdf)
        return True, output_pdf, f"총 {len(valid_pdfs)}개 PDF(전체 {total_pages}페이지)를 성공적으로 하나로 합쳤습니다."
    except Exception as e:
        return False, "", f"PDF 병합 중 오류: {e}"
    finally:
        if dest_doc is not None:
            try:
                dest_doc.close()
            except Exception:
                pass


def parse_page_ranges(range_str: str, max_pages: int) -> list[int]:
    if not range_str or not range_str.strip():
        return []
    pages = set()
    parts = range_str.split(',')
    for part in parts:
        part = part.strip()
        if not part:
            continue
        if '-' in part:
            sub = part.split('-')
            if len(sub) == 2 and sub[0].strip().isdigit() and sub[1].strip().isdigit():
                start = int(sub[0].strip())
                end = int(sub[1].strip())
                for p in range(start, end + 1):
                    if 1 <= p <= max_pages:
                        pages.add(p - 1)
        elif part.isdigit():
            p = int(part)
            if 1 <= p <= max_pages:
                pages.add(p - 1)
    return sorted(list(pages))


def split_or_extract_pdf(pdf_path: str, range_str: str = "") -> tuple[bool, list[str], str]:
    if not os.path.isfile(pdf_path) or not pdf_path.lower().endswith('.pdf'):
        return False, [], "유효한 PDF 파일이 아닙니다."

    created = []
    src_doc = None
    try:
        src_doc = pdfium.PdfDocument(pdf_path)
        total_pages = len(src_doc)
        p_dir = os.path.dirname(pdf_path)
        stem = os.path.splitext(os.path.basename(pdf_path))[0]
        stem = repair_name(stem)

        indices = parse_page_ranges(range_str, total_pages)
        if indices:
            dest_doc = pdfium.PdfDocument.new()
            try:
                dest_doc.import_pages(src_doc, indices)
                out_p = get_unique_filename(os.path.join(p_dir, f"{stem}_추출({len(indices)}p).pdf"))
                dest_doc.save(out_p)
            finally:
                dest_doc.close()
            created.append(out_p)
            return True, created, f"전체 {total_pages}페이지 중 {len(indices)}개 페이지 추출 완료!"
        else:
            for idx in range(total_pages):
                dest_doc = pdfium.PdfDocument.new()
                try:
                    dest_doc.import_pages(src_doc, [idx])
                    out_p = get_unique_filename(os.path.join(p_dir, f"{stem}_p{idx+1:03d}.pdf"))
                    dest_doc.save(out_p)
                finally:
                    dest_doc.close()
                created.append(out_p)
            return True, created, f"전체 {total_pages}페이지를 1장씩 낱개 PDF로 분할 완료!"
    except Exception as e:
        return False, created, f"분할/추출 중 오류: {e}"
    finally:
        if src_doc is not None:
            try:
                src_doc.close()
            except Exception:
                pass


def rotate_pdf(pdf_path: str, angle: int = 90) -> tuple[bool, str, str]:
    if not os.path.isfile(pdf_path) or not pdf_path.lower().endswith('.pdf'):
        return False, "", "유효한 PDF 파일이 아닙니다."

    doc = None
    try:
        doc = pdfium.PdfDocument(pdf_path)
        total_pages = len(doc)
        for page in doc:
            cur = page.get_rotation()
            page.set_rotation((cur + angle) % 360)

        p_dir = os.path.dirname(pdf_path)
        stem = os.path.splitext(os.path.basename(pdf_path))[0]
        stem = repair_name(stem)
        out_p = get_unique_filename(os.path.join(p_dir, f"{stem}_회전({angle}도).pdf"))
        doc.save(out_p)
        return True, out_p, f"총 {total_pages}페이지를 {angle}도 똑바로 회전 완료!"
    except Exception as e:
        return False, "", f"PDF 회전 중 오류: {e}"
    finally:
        if doc is not None:
            try:
                doc.close()
            except Exception:
                pass


def _save_pdf_as_images(doc: pdfium.PdfDocument, out_path: str, dpi: int = 150, quality: int = 75) -> None:
    """PDF 각 페이지를 지정 해상도의 RGB 이미지로 렌더링해 새 PDF 파일로 저장합니다."""
    pil_pages = []
    scale = dpi / 72.0
    try:
        for page in doc:
            bmp = page.render(scale=scale)
            img = bmp.to_pil()
            if img.mode != 'RGB':
                rgb_img = img.convert('RGB')
                img.close()
                img = rgb_img
            pil_pages.append(img)

        if not pil_pages:
            raise ValueError("렌더링할 PDF 페이지가 없습니다.")

        pil_pages[0].save(
            out_path,
            "PDF",
            resolution=float(dpi),
            quality=quality,
            save_all=True,
            append_images=pil_pages[1:]
        )
    finally:
        for im in pil_pages:
            try:
                im.close()
            except Exception:
                pass


def _format_file_size(size_bytes: int) -> str:
    if size_bytes >= 1024 * 1024:
        return f"{size_bytes / (1024 * 1024):.2f}MB"
    return f"{max(1, round(size_bytes / 1024))}KB"


def _inspect_pdf_cleanup_meta(pdf_path: str, orig_size: int) -> tuple[bool, int]:
    """원본 PDF 내 보안(/Encrypt) 플래그 및 잔존 페이지 마커(/Type /Page) 개수를 점검합니다."""
    if orig_size > 50 * 1024 * 1024:
        return False, 0
    try:
        with open(pdf_path, "rb") as fp:
            raw = fp.read()
        has_encrypt = bool(re.search(rb'/Encrypt\b', raw))
        raw_page_count = len(re.findall(rb'/Type\s*/Page\b', raw))
        return has_encrypt, raw_page_count
    except Exception:
        return False, 0


def repair_and_unlock_pdf(pdf_path: str, fallback_rasterize: bool = True) -> tuple[bool, str, str]:
    """증분 저장 찌꺼기·구조 오류를 정리하고 편집/복사 제한(/Encrypt)을 제거한 새 PDF를 생성합니다."""
    if not os.path.isfile(pdf_path) or not pdf_path.lower().endswith('.pdf'):
        return False, "", "유효한 PDF 파일이 아닙니다."

    src_doc = None
    try:
        orig_size = os.path.getsize(pdf_path)
        has_encrypt, raw_page_count = _inspect_pdf_cleanup_meta(pdf_path, orig_size)

        try:
            src_doc = pdfium.PdfDocument(pdf_path)
        except Exception as open_err:
            err_code = getattr(open_err, "err_code", None)
            if err_code == 4 or "password" in str(open_err).lower():
                return False, "", "건너뜀: 열기 비밀번호(암호)가 걸려 있는 PDF는 지원하지 않습니다."
            return False, "", f"PDF 열기 실패: {open_err}"

        total_pages = len(src_doc)
        if total_pages == 0:
            return False, "", "빈 PDF 문서입니다."

        p_dir = os.path.dirname(pdf_path)
        stem = repair_name(os.path.splitext(os.path.basename(pdf_path))[0])
        out_p = get_unique_filename(os.path.join(p_dir, f"{stem}_복구.pdf"))

        used_raster = False
        try:
            dest_doc = pdfium.PdfDocument.new()
            try:
                dest_doc.import_pages(src_doc)
                dest_doc.save(out_p)
            finally:
                dest_doc.close()
        except Exception as rebuild_err:
            if os.path.exists(out_p):
                try:
                    os.remove(out_p)
                except Exception:
                    pass
            if not fallback_rasterize:
                return False, "", f"PDF 구조 재조립 실패: {rebuild_err}"
            _save_pdf_as_images(src_doc, out_p, dpi=150, quality=85)
            used_raster = True

        new_size = os.path.getsize(out_p)
        notes = []
        if has_encrypt:
            notes.append("편집·복사 제한 해제")
        if raw_page_count > total_pages:
            notes.append(f"찌꺼기 페이지 정리({raw_page_count}→{total_pages}p)")
        if used_raster:
            notes.append("이미지 재저장 복구")

        detail = f" | {', '.join(notes)}" if notes else ""
        msg = f"복구 완료 ({total_pages}p, {_format_file_size(orig_size)} -> {_format_file_size(new_size)}{detail})"
        return True, out_p, msg
    except Exception as e:
        return False, "", f"PDF 복구·잠금해제 중 오류: {e}"
    finally:
        if src_doc is not None:
            try:
                src_doc.close()
            except Exception:
                pass


def compress_pdf(pdf_path: str, dpi: int = 150, quality: int = 75) -> tuple[bool, str, str]:
    if not os.path.isfile(pdf_path) or not pdf_path.lower().endswith('.pdf'):
        return False, "", "유효한 PDF 파일이 아닙니다."

    try:
        orig_size = os.path.getsize(pdf_path)
        doc = pdfium.PdfDocument(pdf_path)
        total_pages = len(doc)
        if total_pages == 0:
            doc.close()
            return False, "", "빈 PDF 문서입니다."

        p_dir = os.path.dirname(pdf_path)
        stem = os.path.splitext(os.path.basename(pdf_path))[0]
        stem = repair_name(stem)
        out_p = get_unique_filename(os.path.join(p_dir, f"{stem}_압축.pdf"))

        try:
            _save_pdf_as_images(doc, out_p, dpi=dpi, quality=quality)
        finally:
            doc.close()

        new_size = os.path.getsize(out_p)
        ratio = (1.0 - (new_size / orig_size)) * 100 if orig_size > 0 else 0
        orig_mb = orig_size / (1024 * 1024)
        new_mb = new_size / (1024 * 1024)

        msg = f"압축 완료 ({total_pages}p): {orig_mb:.2f}MB -> {new_mb:.2f}MB ({ratio:.1f}% 절감)"
        return True, out_p, msg
    except Exception as e:
        return False, "", f"PDF 압축 중 오류: {e}"


def _sanitize_excel_filename(name: str) -> str:
    return "".join(ch if ch not in r'\/:*?"<>|' else "_" for ch in name).strip()


def convert_expense_pdfs_to_excel(
    pdf_paths: list[str],
    template_path: str | None = None,
    merge_by_code: bool = False,
    sort_by_date: bool = True,
    on_log=None,
) -> tuple[bool, list[str], int, str]:
    """세종대 산학협력단 지출결의서 PDF들을 파싱·검증하여 비목별 엑셀 양식으로 저장합니다."""
    if _expense_conv is None:
        return False, [], len(pdf_paths), "expense_converter 모듈을 불러올 수 없습니다. (pdfplumber/openpyxl 설치 확인 필요)"

    valid_pdfs = [p for p in pdf_paths if os.path.isfile(p) and p.lower().endswith(".pdf")]
    if not valid_pdfs:
        return False, [], 0, "처리할 지출결의서 PDF 파일이 없습니다."

    def _emit(msg: str):
        if on_log is not None:
            on_log(msg)

    from io import BytesIO
    import openpyxl

    exec_dir = os.path.dirname(os.path.abspath(sys.executable if getattr(sys, "frozen", False) else __file__))
    search_dirs = [os.path.dirname(valid_pdfs[0]), exec_dir]
    template_bytes, template_label = _expense_conv.resolve_template_bytes(
        template_path if (template_path and os.path.isfile(template_path)) else None,
        search_dirs=search_dirs,
    )
    _emit(f"📑 적용 엑셀 양식: {template_label}")

    wb_meta = openpyxl.load_workbook(BytesIO(template_bytes), read_only=True, data_only=True)
    _, name_to_code = _expense_conv.load_budget_code_map(wb_meta)
    wb_meta.close()
    code_to_name = {code: name for name, code in name_to_code.items()}

    parsed_pairs = []
    fail_cnt = 0

    for pf in valid_pdfs:
        fname = os.path.basename(pf)
        try:
            parsed = _expense_conv.parse_exp_pdf_detailed(pf, name_to_code=name_to_code)
            if not parsed.items:
                raise ValueError("PDF에서 '지급명세서' 내역을 찾지 못했습니다.")
            assert (
                parsed.calc_total == parsed.pdf_total
            ), f"합계 불일치! PDF:{parsed.pdf_total:,}원 vs 추출:{parsed.calc_total:,}원"

            parsed_pairs.append((pf, parsed))
            b_name = code_to_name.get(parsed.budget_code, "미분류") if parsed.budget_code else "미분류"
            code_txt = f"{b_name}({parsed.budget_code})" if parsed.budget_code else "미분류"
            slip_cnt = sum(1 for it in parsed.items if it.vendor_source == "card_slip")
            _emit(
                f"   • [{fname}] 비목: {code_txt} | {len(parsed.items)}건 | "
                f"합계: {parsed.calc_total:,}원 (검증 OK, 카드전표 대조 {slip_cnt}/{len(parsed.items)}건)"
            )
            for w in parsed.warnings:
                _emit(f"     ⚠️ {w}")
        except Exception as exc:
            fail_cnt += 1
            _emit(f"   ❌ [{fname}] {exc}")

    if not parsed_pairs:
        return False, [], fail_cnt, "엑셀로 변환된 지출결의서가 없습니다.\n하단 처리 내역을 확인하세요."

    created_files: list[str] = []
    try:
        if merge_by_code:
            base_dir = os.path.dirname(parsed_pairs[0][0])
            merged_map = _expense_conv.merge_parsed_by_budget_code(
                [p for _, p in parsed_pairs], sort_by_date=sort_by_date
            )
            for code, group_parsed in merged_map.items():
                b_name = code_to_name.get(code, "미분류") if code else "미분류"
                out_name = _sanitize_excel_filename(f"지출내역_{b_name}_{code or '미분류'}.xlsx")
                out_path = get_unique_filename(os.path.join(base_dir, out_name))
                wb = _expense_conv.write_items_to_workbook(
                    BytesIO(template_bytes),
                    group_parsed.budget_code,
                    group_parsed.items,
                    expected_total=group_parsed.pdf_total,
                    verify_total=True,
                )
                wb.save(out_path)
                created_files.append(out_path)
                _emit(
                    f"   -> 저장(취합): {os.path.basename(out_path)} "
                    f"({len(group_parsed.items)}건, 합계 {group_parsed.calc_total:,}원)"
                )
        else:
            for pf, parsed in parsed_pairs:
                p_dir = os.path.dirname(pf)
                stem = repair_name(os.path.splitext(os.path.basename(pf))[0])
                b_name = code_to_name.get(parsed.budget_code, "미분류") if parsed.budget_code else "미분류"
                out_name = _sanitize_excel_filename(f"{stem}_{b_name}.xlsx")
                out_path = get_unique_filename(os.path.join(p_dir, out_name))
                wb = _expense_conv.write_items_to_workbook(
                    BytesIO(template_bytes),
                    parsed.budget_code,
                    parsed.items,
                    expected_total=parsed.pdf_total,
                    verify_total=True,
                )
                wb.save(out_path)
                created_files.append(out_path)
                _emit(f"   -> 저장: {os.path.basename(out_path)}")
    except Exception as exc:
        return False, created_files, fail_cnt + 1, f"엑셀 파일 저장 중 오류: {exc}"

    summary = f"총 {len(created_files)}개의 지출내역 엑셀 파일이 생성되었습니다."
    if fail_cnt > 0:
        summary += f"\n(실패/불일치 {fail_cnt}건은 하단 처리 내역을 확인하세요.)"
    return True, created_files, fail_cnt, summary


# =========================================================================
# 윈도우 우클릭 메뉴 및 바로가기 관련 함수
# =========================================================================

def get_current_executable_command() -> str:
    current_dir = os.path.dirname(os.path.abspath(sys.executable if getattr(sys, 'frozen', False) else __file__))
    exe_candidate = os.path.join(current_dir, "구매부서_유틸리티.exe")
    if not os.path.exists(exe_candidate):
        exe_candidate = os.path.join(current_dir, "맥북한글복구기.exe")
    if os.path.exists(exe_candidate):
        return f'"{exe_candidate}" "%1"'
    if getattr(sys, 'frozen', False):
        exe_path = os.path.abspath(sys.executable)
        return f'"{exe_path}" "%1"'
    else:
        py_dir = os.path.dirname(sys.executable)
        pyw = os.path.join(py_dir, "pythonw.exe")
        if not os.path.exists(pyw):
            pyw = sys.executable
        script_path = os.path.abspath(__file__)
        return f'"{pyw}" "{script_path}" "%1"'


def get_current_bg_command() -> str:
    current_dir = os.path.dirname(os.path.abspath(sys.executable if getattr(sys, 'frozen', False) else __file__))
    exe_candidate = os.path.join(current_dir, "구매부서_유틸리티.exe")
    if not os.path.exists(exe_candidate):
        exe_candidate = os.path.join(current_dir, "맥북한글복구기.exe")
    if os.path.exists(exe_candidate):
        return f'"{exe_candidate}" "%V"'
    if getattr(sys, 'frozen', False):
        exe_path = os.path.abspath(sys.executable)
        return f'"{exe_path}" "%V"'
    else:
        py_dir = os.path.dirname(sys.executable)
        pyw = os.path.join(py_dir, "pythonw.exe")
        if not os.path.exists(pyw):
            pyw = sys.executable
        script_path = os.path.abspath(__file__)
        return f'"{pyw}" "{script_path}" "%V"'


def register_context_menu() -> tuple[bool, str]:
    try:
        cmd_single = get_current_executable_command()
        cmd_bg = get_current_bg_command()
        current_dir = os.path.dirname(os.path.abspath(sys.executable if getattr(sys, 'frozen', False) else __file__))
        exe_candidate = os.path.join(current_dir, "구매부서_유틸리티.exe")
        if not os.path.exists(exe_candidate):
            exe_candidate = os.path.join(current_dir, "맥북한글복구기.exe")
        icon_path = f'"{exe_candidate}",0' if os.path.exists(exe_candidate) else "imageres.dll,112"

        targets = [
            (r"Software\Classes\*\shell\\" + REG_SHELL_NAME, MENU_LABEL, cmd_single),
            (r"Software\Classes\Directory\shell\\" + REG_SHELL_NAME, MENU_LABEL, cmd_single),
            (r"Software\Classes\Directory\Background\shell\\" + REG_SHELL_NAME, MENU_BG_LABEL, cmd_bg),
        ]

        for subkey, label, cmd in targets:
            key = winreg.CreateKey(winreg.HKEY_CURRENT_USER, subkey)
            winreg.SetValueEx(key, "", 0, winreg.REG_SZ, label)
            winreg.SetValueEx(key, "Icon", 0, winreg.REG_SZ, icon_path)
            winreg.CloseKey(key)

            cmd_key = winreg.CreateKey(winreg.HKEY_CURRENT_USER, subkey + r"\command")
            winreg.SetValueEx(cmd_key, "", 0, winreg.REG_SZ, cmd)
            winreg.CloseKey(cmd_key)

        return True, "윈도우 마우스 우클릭 메뉴에 성공적으로 등록되었습니다!"
    except Exception as e:
        return False, f"등록 중 오류가 발생했습니다: {e}"


def unregister_context_menu() -> tuple[bool, str]:
    try:
        targets = [
            r"Software\Classes\*\shell\\" + REG_SHELL_NAME,
            r"Software\Classes\Directory\shell\\" + REG_SHELL_NAME,
            r"Software\Classes\Directory\Background\shell\\" + REG_SHELL_NAME,
            r"Software\Classes\*\shell\FixMacHangul",
            r"Software\Classes\Directory\shell\FixMacHangul",
            r"Software\Classes\Directory\Background\shell\FixMacHangul",
        ]

        def delete_key_recursive(root, subkey):
            try:
                key = winreg.OpenKey(root, subkey, 0, winreg.KEY_ALL_ACCESS)
                while True:
                    try:
                        child = winreg.EnumKey(key, 0)
                        delete_key_recursive(root, f"{subkey}\\{child}")
                    except OSError:
                        break
                winreg.CloseKey(key)
                winreg.DeleteKey(root, subkey)
            except FileNotFoundError:
                pass

        for subkey in targets:
            delete_key_recursive(winreg.HKEY_CURRENT_USER, subkey)

        return True, "우클릭 메뉴가 깔끔하게 제거되었습니다."
    except Exception as e:
        return False, f"제거 중 오류가 발생했습니다: {e}"


def create_desktop_shortcut() -> tuple[bool, str]:
    try:
        desktop = os.path.join(os.path.expanduser('~'), 'Desktop')
        lnk_path = os.path.join(desktop, '구매부서 유틸리티.lnk')
        legacy_lnk = os.path.join(desktop, '맥북 한글 파일명 복구.lnk')
        if os.path.exists(legacy_lnk):
            try:
                os.remove(legacy_lnk)
            except Exception:
                pass
        current_dir = os.path.dirname(os.path.abspath(sys.executable if getattr(sys, 'frozen', False) else __file__))
        exe_path = os.path.join(current_dir, "구매부서_유틸리티.exe")
        if not os.path.exists(exe_path):
            legacy_exe = os.path.join(current_dir, "맥북한글복구기.exe")
            if os.path.exists(legacy_exe):
                exe_path = legacy_exe
        if not os.path.exists(exe_path):
            exe_path = sys.executable

        vbs = f'''Set oWS = WScript.CreateObject("WScript.Shell")
sLinkFile = "{lnk_path}"
Set oLink = oWS.CreateShortcut(sLinkFile)
oLink.TargetPath = "{exe_path}"
oLink.WorkingDirectory = "{current_dir}"
oLink.Description = "구매부서 유틸리티 (파일명 복구 & PDF 종합 도구)"
oLink.Save
'''
        vbs_path = os.path.join(tempfile.gettempdir(), '_create_shortcut.vbs')
        with open(vbs_path, 'w', encoding='cp949', errors='ignore') as f:
            f.write(vbs)

        subprocess.run(['cscript', '//nologo', vbs_path], check=True)
        if os.path.exists(vbs_path):
            try:
                os.remove(vbs_path)
            except Exception:
                pass

        return True, "바탕화면에 바로가기가 생성되었습니다!\n바탕화면 아이콘 위로 파일을 끌어다 놓아도 바로 복구됩니다."
    except Exception as e:
        return False, f"바로가기 생성 중 오류: {e}"


def show_auto_alert(title: str, message: str, auto_close_sec: int = 1):
    root = tk.Tk()
    root.title(title)
    root.attributes("-topmost", True)
    root.resizable(False, False)

    w, h = 440, 190
    sw = root.winfo_screenwidth()
    sh = root.winfo_screenheight()
    x = (sw - w) // 2
    y = (sh - h) // 2
    root.geometry(f"{w}x{h}+{x}+{y}")
    root.configure(bg="#F8F9FA")

    frame = tk.Frame(root, bg="#F8F9FA", padx=20, pady=20)
    frame.pack(fill=tk.BOTH, expand=True)

    lbl_msg = tk.Label(
        frame,
        text=message,
        font=("Malgun Gothic", 10),
        bg="#F8F9FA",
        fg="#212529",
        justify=tk.CENTER,
        wraplength=400
    )
    lbl_msg.pack(expand=True)

    btn_ok = tk.Button(
        frame,
        text=f"확인 ({auto_close_sec}초 후 자동 닫힘)",
        font=("Malgun Gothic", 9, "bold"),
        bg="#004797",
        fg="white",
        activebackground="#003366",
        activeforeground="white",
        relief=tk.FLAT,
        padx=15,
        pady=5,
        command=root.destroy,
        cursor="hand2"
    )
    btn_ok.pack(side=tk.BOTTOM)

    remaining = [auto_close_sec]
    def countdown():
        if remaining[0] <= 1:
            root.destroy()
        else:
            remaining[0] -= 1
            btn_ok.config(text=f"확인 ({remaining[0]}초 후 자동 닫힘)")
            root.after(1000, countdown)

    root.after(1000, countdown)
    root.bind("<Return>", lambda e: root.destroy())
    root.bind("<Escape>", lambda e: root.destroy())

    winsound.MessageBeep(winsound.MB_ICONASTERISK)
    root.mainloop()


# =========================================================================
# 메인 GUI (2-탭 구조: 한글 복구 / PDF 도구)
# =========================================================================

def launch_main_gui():
    ctk.set_appearance_mode("light")
    ctk.set_default_color_theme("blue")

    class ModernPurchasingUtility(ctk.CTk):
        def __init__(self):
            super().__init__()
            self.title(APP_TITLE)
            self.geometry("920x740")
            self.minsize(840, 680)
            self.configure(fg_color="#F8F9FA")

            self.current_mode = "conv"
            self._is_busy = False
            self._ui_queue = queue.Queue()
            self._drop_hook_ref = None
            self._active_toast = None

            # 작업 옵션 변수
            self.img_merge_var = ctk.BooleanVar(value=False)
            self.excel_fit_var = ctk.StringVar(value="너비 1페이지")
            self.pdf_sort_var = ctk.BooleanVar(value=True)
            self.split_range_var = ctk.StringVar(value="")
            self.compress_level_var = ctk.StringVar(value="보통 (150 DPI)")
            self.rotate_angle_var = ctk.StringVar(value="90° ↻")
            self.repair_fallback_var = ctk.BooleanVar(value=True)
            self.expense_template_path = ""
            self.expense_template_label_var = ctk.StringVar(value="자동 탐색 / 기본 양식")
            self.expense_merge_var = ctk.BooleanVar(value=False)
            self.expense_sort_var = ctk.BooleanVar(value=True)

            # 2열 그리드 레이아웃
            self.grid_columnconfigure(0, weight=0, minsize=220)
            self.grid_columnconfigure(1, weight=1)
            self.grid_rowconfigure(0, weight=1)

            self._build_sidebar()
            self._build_content_area()

            # 창 전체 네이티브 64비트 안전 드래그 앤 드롭 연결 (큐 경유)
            try:
                self._drop_hook_ref = _install_win32_dropfiles(
                    self,
                    lambda items: self._ui_queue.put(("drop", items))
                )
            except Exception as e:
                self.log(f"⚠️ 드래그 앤 드롭 오류: {e}")

            self.after(50, self._poll_ui_queue)
            self.log("구매부서 유틸리티 준비 완료")

        def _show_auto_toast(self, title: str, message: str, auto_close_ms: int = 1000):
            """확인 클릭 없이 지정 시간(기본 1초) 후 자동으로 닫히는 완료 알림 팝업을 표시합니다."""
            try:
                if self._active_toast is not None and self._active_toast.winfo_exists():
                    self._active_toast.destroy()
            except Exception:
                pass

            toast = tk.Toplevel(self)
            self._active_toast = toast
            toast.title(title)
            toast.transient(self)
            toast.attributes("-topmost", True)
            toast.resizable(False, False)
            toast.configure(bg="#FFFFFF")

            w, h = 380, 130
            try:
                self.update_idletasks()
                px = self.winfo_rootx() + (self.winfo_width() - w) // 2
                py = self.winfo_rooty() + (self.winfo_height() - h) // 2
                sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
                px = max(20, min(px, sw - w - 20))
                py = max(20, min(py, sh - h - 40))
            except Exception:
                sw, sh = toast.winfo_screenwidth(), toast.winfo_screenheight()
                px, py = (sw - w) // 2, (sh - h) // 2
            toast.geometry(f"{w}x{h}+{px}+{py}")

            frame = tk.Frame(toast, bg="#FFFFFF", highlightbackground="#3182F6", highlightthickness=2, padx=18, pady=14)
            frame.pack(fill=tk.BOTH, expand=True)

            tk.Label(
                frame,
                text=f"✅ {title}",
                font=("Malgun Gothic", 11, "bold"),
                bg="#FFFFFF",
                fg="#191F28",
            ).pack(anchor="center", pady=(0, 6))

            tk.Label(
                frame,
                text=message,
                font=("Malgun Gothic", 10),
                bg="#FFFFFF",
                fg="#4E5968",
                justify=tk.CENTER,
                wraplength=330,
            ).pack(expand=True)

            def _close_toast(_event=None):
                try:
                    if toast.winfo_exists():
                        toast.destroy()
                except Exception:
                    pass

            toast.bind("<Button-1>", _close_toast)
            toast.bind("<Return>", _close_toast)
            toast.bind("<Escape>", _close_toast)
            toast.after(max(300, int(auto_close_ms)), _close_toast)

        def _poll_ui_queue(self):
            """메인 Tkinter 스레드에서만 UI/로그/알림창을 안전하게 갱신 (Tcl 스레드 충돌 방지)."""
            try:
                while True:
                    ev = self._ui_queue.get_nowait()
                    kind = ev[0]
                    if kind == "log":
                        self.log(ev[1])
                    elif kind == "drop":
                        self._on_drop_files(ev[1])
                    elif kind == "conv_done":
                        img_ok_cnt, doc_ok_cnt, doc_fail_cnt = ev[1], ev[2], ev[3]
                        self._set_busy(False)
                        if img_ok_cnt > 0 or doc_ok_cnt > 0:
                            winsound.MessageBeep(winsound.MB_ICONASTERISK)
                            if doc_fail_cnt > 0:
                                msg_done = f"PDF 변환이 완료되었습니다.\n(실패 {doc_fail_cnt}건은 하단 처리 내역을 확인하세요.)"
                                messagebox.showwarning("일부 실패", msg_done)
                            else:
                                self._show_auto_toast("완료", "PDF 변환이 완료되었습니다.", auto_close_ms=1000)
                        else:
                            winsound.MessageBeep(winsound.MB_ICONHAND)
                            messagebox.showwarning("변환 실패", "변환된 PDF가 없습니다.\n하단 처리 내역을 확인하세요.")
                    elif kind == "conv_err":
                        err_text = ev[1]
                        self._set_busy(False)
                        self.log(f"❌ 변환 작업 중 예외 발생: {err_text}")
                        messagebox.showerror("오류", f"변환 중 오류가 발생했습니다:\n{err_text}")
                    elif kind == "job_done":
                        level, title, msg = ev[1], ev[2], ev[3]
                        self._set_busy(False)
                        if level == "info":
                            winsound.MessageBeep(winsound.MB_ICONASTERISK)
                            self._show_auto_toast(title, msg, auto_close_ms=1000)
                        elif level == "warn":
                            winsound.MessageBeep(winsound.MB_ICONHAND)
                            messagebox.showwarning(title, msg)
                        else:
                            winsound.MessageBeep(winsound.MB_ICONHAND)
                            messagebox.showerror(title, msg)
            except queue.Empty:
                pass
            finally:
                if self.winfo_exists():
                    self.after(50, self._poll_ui_queue)

        def _build_sidebar(self):
            self.sidebar = ctk.CTkFrame(
                self,
                fg_color="#FFFFFF",
                corner_radius=0,
                border_width=1,
                border_color="#E9ECEF"
            )
            self.sidebar.grid(row=0, column=0, sticky="nsew")

            # 앱 브랜드 헤더 (간결하게 "구매부서 유틸리티"만)
            brand_frame = ctk.CTkFrame(self.sidebar, fg_color="transparent")
            brand_frame.pack(fill="x", padx=18, pady=(20, 14))

            lbl_logo = ctk.CTkLabel(
                brand_frame,
                text="구매부서 유틸리티",
                font=("Segoe UI", 17, "bold"),
                text_color="#191F28"
            )
            lbl_logo.pack(anchor="w")

            # 섹션 1: PDF 도구
            lbl_sec1 = ctk.CTkLabel(
                self.sidebar,
                text="PDF 도구",
                font=("Segoe UI", 13, "bold"),
                text_color="#8B95A1"
            )
            lbl_sec1.pack(anchor="w", padx=18, pady=(8, 4))

            self.nav_buttons = {}
            modes = [
                ("conv", "📷  사진·문서 변환"),
                ("merge", "📑  PDF 병합"),
                ("split", "✂️  페이지 분할·추출"),
                ("compress", "📉  용량 압축"),
                ("rotate", "🔄  방향 회전"),
                ("repair", "🛡️  PDF 복구·잠금해제"),
            ]

            for key, label in modes:
                btn = ctk.CTkButton(
                    self.sidebar,
                    text=label,
                    font=("Segoe UI", 14),
                    height=34,
                    corner_radius=8,
                    anchor="w",
                    fg_color="transparent",
                    text_color="#4E5968",
                    hover_color="#F2F4F6",
                    command=lambda k=key: self.set_mode(k)
                )
                btn.pack(fill="x", padx=10, pady=2)
                self.nav_buttons[key] = btn

            # 섹션 2: 업무 자동화 (지출결의서)
            lbl_sec_exp = ctk.CTkLabel(
                self.sidebar,
                text="업무 자동화",
                font=("Segoe UI", 13, "bold"),
                text_color="#8B95A1"
            )
            lbl_sec_exp.pack(anchor="w", padx=18, pady=(10, 4))

            btn_expense = ctk.CTkButton(
                self.sidebar,
                text="📊  지출결의서 엑셀정리",
                font=("Segoe UI", 14),
                height=34,
                corner_radius=8,
                anchor="w",
                fg_color="transparent",
                text_color="#4E5968",
                hover_color="#F2F4F6",
                command=lambda: self.set_mode("expense")
            )
            btn_expense.pack(fill="x", padx=10, pady=2)
            self.nav_buttons["expense"] = btn_expense

            # 섹션 3: 파일명 복구
            lbl_sec2 = ctk.CTkLabel(
                self.sidebar,
                text="파일명 복구",
                font=("Segoe UI", 13, "bold"),
                text_color="#8B95A1"
            )
            lbl_sec2.pack(anchor="w", padx=18, pady=(10, 4))

            btn_fixer = ctk.CTkButton(
                self.sidebar,
                text="🛠️  자소 분리 복구",
                font=("Segoe UI", 14),
                height=34,
                corner_radius=8,
                anchor="w",
                fg_color="transparent",
                text_color="#4E5968",
                hover_color="#F2F4F6",
                command=lambda: self.set_mode("fixer")
            )
            btn_fixer.pack(fill="x", padx=10, pady=2)
            self.nav_buttons["fixer"] = btn_fixer

            # 하단 시스템 설정 카드
            sys_frame = ctk.CTkFrame(self.sidebar, fg_color="#F8F9FA", corner_radius=10)
            sys_frame.pack(side="bottom", fill="x", padx=10, pady=14)

            lbl_sys = ctk.CTkLabel(
                sys_frame,
                text="시스템 설정",
                font=("Segoe UI", 13, "bold"),
                text_color="#4E5968"
            )
            lbl_sys.pack(anchor="w", padx=10, pady=(8, 4))

            self.btn_reg = ctk.CTkButton(
                sys_frame,
                text="우클릭 메뉴 등록",
                font=("Segoe UI", 13),
                height=28,
                corner_radius=6,
                fg_color="#FFFFFF",
                text_color="#191F28",
                hover_color="#E9ECEF",
                border_width=1,
                border_color="#E5E8EB",
                command=self._on_register_menu
            )
            self.btn_reg.pack(fill="x", padx=8, pady=2)

            self.btn_unreg = ctk.CTkButton(
                sys_frame,
                text="우클릭 메뉴 삭제",
                font=("Segoe UI", 13),
                height=28,
                corner_radius=6,
                fg_color="#FFFFFF",
                text_color="#6B7684",
                hover_color="#E9ECEF",
                border_width=1,
                border_color="#E5E8EB",
                command=self._on_unregister_menu
            )
            self.btn_unreg.pack(fill="x", padx=8, pady=2)

            self.btn_sc = ctk.CTkButton(
                sys_frame,
                text="바탕화면 바로가기",
                font=("Segoe UI", 13),
                height=28,
                corner_radius=6,
                fg_color="#FFFFFF",
                text_color="#191F28",
                hover_color="#E9ECEF",
                border_width=1,
                border_color="#E5E8EB",
                command=self._on_create_shortcut
            )
            self.btn_sc.pack(fill="x", padx=8, pady=(2, 8))

        def _build_content_area(self):
            self.main_content = ctk.CTkFrame(self, fg_color="#F8F9FA", corner_radius=0)
            self.main_content.grid(row=0, column=1, sticky="nsew", padx=20, pady=16)
            self.main_content.grid_columnconfigure(0, weight=1)
            self.main_content.grid_rowconfigure(3, weight=1)

            # 1. 헤더 (모드 제목 및 요약)
            self.header_frame = ctk.CTkFrame(self.main_content, fg_color="transparent")
            self.header_frame.grid(row=0, column=0, sticky="ew", pady=(0, 10))

            self.lbl_mode_title = ctk.CTkLabel(
                self.header_frame,
                text="사진·문서 변환",
                font=("Segoe UI", 20, "bold"),
                text_color="#191F28"
            )
            self.lbl_mode_title.pack(anchor="w")

            self.lbl_mode_desc = ctk.CTkLabel(
                self.header_frame,
                text="이미지(JPG, PNG) 및 문서(Word, Excel, HWP) ➔ PDF 변환",
                font=("Segoe UI", 14),
                text_color="#6B7684"
            )
            self.lbl_mode_desc.pack(anchor="w", pady=(2, 0))

            # 2. 드롭존 카드
            self.drop_card = ctk.CTkFrame(
                self.main_content,
                fg_color="#FFFFFF",
                corner_radius=14,
                border_width=1.5,
                border_color="#E5E8EB"
            )
            self.drop_card.grid(row=1, column=0, sticky="ew", pady=(0, 12))

            self.drop_inner = ctk.CTkFrame(self.drop_card, fg_color="transparent")
            self.drop_inner.pack(fill="both", expand=True, padx=20, pady=20)

            self.lbl_drop_icon = ctk.CTkLabel(
                self.drop_inner,
                text="📷",
                font=("Segoe UI Emoji", 34)
            )
            self.lbl_drop_icon.pack(pady=(0, 2))

            self.lbl_drop_title = ctk.CTkLabel(
                self.drop_inner,
                text="변환할 파일을 여기에 놓으세요",
                font=("Segoe UI", 16, "bold"),
                text_color="#191F28"
            )
            self.lbl_drop_title.pack()

            self.lbl_drop_sub = ctk.CTkLabel(
                self.drop_inner,
                text="드래그 앤 드롭 시 즉시 실행",
                font=("Segoe UI", 13),
                text_color="#8B95A1"
            )
            self.lbl_drop_sub.pack(pady=(2, 14))

            # 작업 버튼 바
            self.action_btn_frame = ctk.CTkFrame(self.drop_inner, fg_color="transparent")
            self.action_btn_frame.pack()

            self.btn_pick_primary = ctk.CTkButton(
                self.action_btn_frame,
                text="파일 선택",
                font=("Segoe UI", 14, "bold"),
                height=36,
                corner_radius=18,
                fg_color="#3182F6",
                hover_color="#1B64DA",
                command=self._on_pick_files
            )
            self.btn_pick_primary.pack(side="left", padx=4)

            self.btn_pick_folder = ctk.CTkButton(
                self.action_btn_frame,
                text="폴더 선택",
                font=("Segoe UI", 14, "bold"),
                height=36,
                corner_radius=18,
                fg_color="#E8F3FF",
                text_color="#1B64DA",
                hover_color="#D4E8FC",
                command=self._on_pick_folder
            )

            # 3. 옵션 카드
            self.options_card = ctk.CTkFrame(
                self.main_content,
                fg_color="#FFFFFF",
                corner_radius=12,
                border_width=1,
                border_color="#E5E8EB"
            )
            self.options_card.grid(row=2, column=0, sticky="ew", pady=(0, 12))

            self._build_options()

            # 4. 하단 콘솔 로그 카드
            self.log_card = ctk.CTkFrame(
                self.main_content,
                fg_color="#FFFFFF",
                corner_radius=12,
                border_width=1,
                border_color="#E5E8EB"
            )
            self.log_card.grid(row=3, column=0, sticky="nsew")

            log_header = ctk.CTkFrame(self.log_card, fg_color="transparent")
            log_header.pack(fill="x", padx=14, pady=(8, 4))

            lbl_log_title = ctk.CTkLabel(
                log_header,
                text="처리 내역",
                font=("Segoe UI", 13, "bold"),
                text_color="#333D4B"
            )
            lbl_log_title.pack(side="left")

            self.btn_clear = ctk.CTkButton(
                log_header,
                text="비우기",
                font=("Segoe UI", 13),
                width=58,
                height=26,
                corner_radius=10,
                fg_color="#F2F4F6",
                text_color="#6B7684",
                hover_color="#E5E8EB",
                command=self.clear_log
            )
            self.btn_clear.pack(side="right")

            self.txt_log = ctk.CTkTextbox(
                self.log_card,
                font=("Consolas", 13),
                fg_color="#F8F9FA",
                text_color="#333D4B",
                corner_radius=8,
                border_width=1,
                border_color="#E9ECEF"
            )
            self.txt_log.pack(fill="both", expand=True, padx=14, pady=(0, 10))

            # 초기 모드 적용
            self.set_mode("conv")

        def _build_options(self):
            # (1) 사진/문서 변환 옵션
            self.opt_conv = ctk.CTkFrame(self.options_card, fg_color="transparent")
            self.sw_img_merge = ctk.CTkSwitch(
                self.opt_conv,
                text="사진 1개 PDF로 병합",
                variable=self.img_merge_var,
                font=("Segoe UI", 13, "bold"),
                text_color="#191F28",
                progress_color="#3182F6"
            )
            self.sw_img_merge.pack(side="left", padx=14, pady=10)

            lbl_excel = ctk.CTkLabel(
                self.opt_conv,
                text="엑셀 맞춤:",
                font=("Segoe UI", 13, "bold"),
                text_color="#4E5968"
            )
            lbl_excel.pack(side="left", padx=(10, 6))

            self.seg_excel = ctk.CTkSegmentedButton(
                self.opt_conv,
                values=["너비 1페이지", "시트 전체 1장", "원본 유지"],
                variable=self.excel_fit_var,
                font=("Segoe UI", 13),
                corner_radius=6,
                selected_color="#3182F6",
                selected_hover_color="#1B64DA"
            )
            self.seg_excel.pack(side="left", padx=(0, 14))

            # (2) 합치기 옵션
            self.opt_merge = ctk.CTkFrame(self.options_card, fg_color="transparent")
            self.sw_sort = ctk.CTkSwitch(
                self.opt_merge,
                text="가나다순 자동 정렬",
                variable=self.pdf_sort_var,
                font=("Segoe UI", 13, "bold"),
                text_color="#191F28",
                progress_color="#3182F6"
            )
            self.sw_sort.pack(side="left", padx=14, pady=10)

            # (3) 분할/추출 옵션
            self.opt_split = ctk.CTkFrame(self.options_card, fg_color="transparent")
            lbl_split = ctk.CTkLabel(
                self.opt_split,
                text="추출 범위:",
                font=("Segoe UI", 13, "bold"),
                text_color="#191F28"
            )
            lbl_split.pack(side="left", padx=(14, 6), pady=10)

            self.ent_split = ctk.CTkEntry(
                self.opt_split,
                textvariable=self.split_range_var,
                placeholder_text="예: 1-3, 5 (미입력 시 낱개 분할)",
                width=260,
                height=32,
                corner_radius=6,
                font=("Segoe UI", 13)
            )
            self.ent_split.pack(side="left", padx=(0, 14), pady=10)

            # (4) 압축 옵션
            self.opt_compress = ctk.CTkFrame(self.options_card, fg_color="transparent")
            lbl_comp = ctk.CTkLabel(
                self.opt_compress,
                text="압축 강도:",
                font=("Segoe UI", 13, "bold"),
                text_color="#191F28"
            )
            lbl_comp.pack(side="left", padx=(14, 6), pady=10)

            self.seg_comp = ctk.CTkSegmentedButton(
                self.opt_compress,
                values=["보통 (150 DPI)", "고압축 (100 DPI)"],
                variable=self.compress_level_var,
                font=("Segoe UI", 13),
                corner_radius=6,
                selected_color="#3182F6"
            )
            self.seg_comp.pack(side="left", padx=(0, 14), pady=10)

            # (5) 회전 옵션
            self.opt_rotate = ctk.CTkFrame(self.options_card, fg_color="transparent")
            lbl_rot = ctk.CTkLabel(
                self.opt_rotate,
                text="회전 각도:",
                font=("Segoe UI", 13, "bold"),
                text_color="#191F28"
            )
            lbl_rot.pack(side="left", padx=(14, 6), pady=10)

            self.seg_rot = ctk.CTkSegmentedButton(
                self.opt_rotate,
                values=["90° ↻", "180°", "270° ↺"],
                variable=self.rotate_angle_var,
                font=("Segoe UI", 13),
                corner_radius=6,
                selected_color="#3182F6"
            )
            self.seg_rot.pack(side="left", padx=(0, 14), pady=10)

            # (6) PDF 복구·잠금해제 옵션
            self.opt_repair = ctk.CTkFrame(self.options_card, fg_color="transparent")
            self.sw_repair_fallback = ctk.CTkSwitch(
                self.opt_repair,
                text="구조 손상 시 이미지로 재저장(폴백)",
                variable=self.repair_fallback_var,
                font=("Segoe UI", 13, "bold"),
                text_color="#191F28",
                progress_color="#3182F6"
            )
            self.sw_repair_fallback.pack(side="left", padx=14, pady=10)

            lbl_repair_info = ctk.CTkLabel(
                self.opt_repair,
                text="(열기 비밀번호가 걸린 PDF는 제외)",
                font=("Segoe UI", 13),
                text_color="#6B7684"
            )
            lbl_repair_info.pack(side="left", padx=(0, 14), pady=10)

            # (7) 지출결의서 엑셀정리 옵션
            self.opt_expense = ctk.CTkFrame(self.options_card, fg_color="transparent")
            exp_row1 = ctk.CTkFrame(self.opt_expense, fg_color="transparent")
            exp_row1.pack(fill="x", padx=14, pady=(8, 4))

            ctk.CTkLabel(
                exp_row1,
                text="엑셀 양식:",
                font=("Segoe UI", 13, "bold"),
                text_color="#191F28"
            ).pack(side="left", padx=(0, 6))

            self.lbl_exp_tpl = ctk.CTkLabel(
                exp_row1,
                textvariable=self.expense_template_label_var,
                font=("Segoe UI", 12),
                text_color="#4E5968",
                anchor="w"
            )
            self.lbl_exp_tpl.pack(side="left", fill="x", expand=True, padx=(0, 8))

            ctk.CTkButton(
                exp_row1,
                text="양식 선택",
                font=("Segoe UI", 12, "bold"),
                width=78,
                height=26,
                corner_radius=6,
                fg_color="#E8F3FF",
                text_color="#1B64DA",
                hover_color="#D4E8FC",
                command=self._on_pick_expense_template
            ).pack(side="left", padx=(0, 4))

            ctk.CTkButton(
                exp_row1,
                text="기본값",
                font=("Segoe UI", 12),
                width=56,
                height=26,
                corner_radius=6,
                fg_color="#F2F4F6",
                text_color="#6B7684",
                hover_color="#E5E8EB",
                command=self._on_reset_expense_template
            ).pack(side="left")

            exp_row2 = ctk.CTkFrame(self.opt_expense, fg_color="transparent")
            exp_row2.pack(fill="x", padx=14, pady=(2, 8))

            self.sw_exp_merge = ctk.CTkSwitch(
                exp_row2,
                text="동일 비목코드 합치기",
                variable=self.expense_merge_var,
                font=("Segoe UI", 13, "bold"),
                text_color="#191F28",
                progress_color="#3182F6"
            )
            self.sw_exp_merge.pack(side="left", padx=(0, 16))

            self.sw_exp_sort = ctk.CTkSwitch(
                exp_row2,
                text="비목 취합 시 증빙일자순 정렬",
                variable=self.expense_sort_var,
                font=("Segoe UI", 13),
                text_color="#4E5968",
                progress_color="#3182F6"
            )
            self.sw_exp_sort.pack(side="left")

            # (8) 한글 복구 옵션
            self.opt_fixer = ctk.CTkFrame(self.options_card, fg_color="transparent")
            lbl_fixer_info = ctk.CTkLabel(
                self.opt_fixer,
                text="맥북(NFD) 자소 분리 및 인코딩 오류 복구",
                font=("Segoe UI", 13),
                text_color="#4E5968"
            )
            lbl_fixer_info.pack(side="left", padx=14, pady=10)

        def set_mode(self, mode):
            prev_mode = self.current_mode
            self.current_mode = mode

            # 사이드바 활성화 스타일 (변경된 버튼만 갱신)
            for k, btn in self.nav_buttons.items():
                if k == mode:
                    btn.configure(
                        fg_color="#E8F3FF",
                        text_color="#1B64DA",
                        font=("Segoe UI", 14, "bold")
                    )
                elif k == prev_mode or btn.cget("fg_color") != "transparent":
                    btn.configure(
                        fg_color="transparent",
                        text_color="#4E5968",
                        font=("Segoe UI", 14)
                    )

            # 기존 옵션 숨기기
            self.opt_conv.pack_forget()
            self.opt_merge.pack_forget()
            self.opt_split.pack_forget()
            self.opt_compress.pack_forget()
            self.opt_rotate.pack_forget()
            self.opt_repair.pack_forget()
            self.opt_expense.pack_forget()
            self.opt_fixer.pack_forget()
            self.btn_pick_folder.pack_forget()

            if mode == "conv":
                self.lbl_mode_title.configure(text="사진·문서 변환")
                self.lbl_mode_desc.configure(text="이미지 및 문서 파일 ➔ PDF 일괄 변환")
                self.lbl_drop_icon.configure(text="📷")
                self.lbl_drop_title.configure(text="변환할 파일을 여기에 놓으세요")
                self.btn_pick_primary.configure(text="파일 선택")
                self.opt_conv.pack(fill="x")
            elif mode == "merge":
                self.lbl_mode_title.configure(text="PDF 병합")
                self.lbl_mode_desc.configure(text="여러 PDF 파일을 하나로 병합")
                self.lbl_drop_icon.configure(text="📑")
                self.lbl_drop_title.configure(text="병합할 PDF 파일을 여기에 놓으세요")
                self.btn_pick_primary.configure(text="파일 선택")
                self.opt_merge.pack(fill="x")
            elif mode == "split":
                self.lbl_mode_title.configure(text="페이지 분할·추출")
                self.lbl_mode_desc.configure(text="지정 페이지 추출 또는 1장씩 분할")
                self.lbl_drop_icon.configure(text="✂️")
                self.lbl_drop_title.configure(text="분할할 PDF 파일을 여기에 놓으세요")
                self.btn_pick_primary.configure(text="파일 선택")
                self.opt_split.pack(fill="x")
            elif mode == "compress":
                self.lbl_mode_title.configure(text="용량 압축")
                self.lbl_mode_desc.configure(text="문서 용량 최적화 및 압축")
                self.lbl_drop_icon.configure(text="📉")
                self.lbl_drop_title.configure(text="압축할 PDF 파일을 여기에 놓으세요")
                self.btn_pick_primary.configure(text="파일 선택")
                self.opt_compress.pack(fill="x")
            elif mode == "rotate":
                self.lbl_mode_title.configure(text="방향 회전")
                self.lbl_mode_desc.configure(text="문서 방향 회전 (90° / 180° / 270°)")
                self.lbl_drop_icon.configure(text="🔄")
                self.lbl_drop_title.configure(text="회전할 PDF 파일을 여기에 놓으세요")
                self.btn_pick_primary.configure(text="파일 선택")
                self.opt_rotate.pack(fill="x")
            elif mode == "repair":
                self.lbl_mode_title.configure(text="PDF 복구·잠금해제")
                self.lbl_mode_desc.configure(text="오류·찌꺼기 페이지 정리 및 편집·복사 제한 해제 (열기 암호 파일 제외)")
                self.lbl_drop_icon.configure(text="🛡️")
                self.lbl_drop_title.configure(text="복구하거나 잠금 해제할 PDF를 여기에 놓으세요")
                self.btn_pick_primary.configure(text="파일 선택")
                self.opt_repair.pack(fill="x")
            elif mode == "expense":
                self.lbl_mode_title.configure(text="지출결의서 엑셀 정리")
                self.lbl_mode_desc.configure(text="지출결의서 PDF 지급명세서 ➔ 비목별 엑셀 양식 자동 생성 (카드전표 대조·합계 검증)")
                self.lbl_drop_icon.configure(text="📊")
                self.lbl_drop_title.configure(text="지출결의서 PDF 파일 또는 폴더를 여기에 놓으세요")
                self.btn_pick_primary.configure(text="PDF 선택")
                self.btn_pick_folder.pack(side="left", padx=4)
                self.opt_expense.pack(fill="x")
            elif mode == "fixer":
                self.lbl_mode_title.configure(text="파일명 복구")
                self.lbl_mode_desc.configure(text="맥북(NFD) 자소 분리 및 인코딩 깨짐 복구")
                self.lbl_drop_icon.configure(text="🛠️")
                self.lbl_drop_title.configure(text="복구할 파일 또는 폴더를 여기에 놓으세요")
                self.btn_pick_primary.configure(text="파일 선택")
                self.btn_pick_folder.pack(side="left", padx=4)
                self.opt_fixer.pack(fill="x")

            if self._is_busy:
                self.btn_pick_primary.configure(state="disabled", text="변환 중...")

        def log(self, message):
            self.txt_log.insert("end", str(message) + "\n")
            self.txt_log.see("end")

        def clear_log(self):
            self.txt_log.delete("1.0", "end")

        def _on_drop_files(self, dropped_items):
            clean_items = []
            for item in dropped_items:
                if isinstance(item, bytes):
                    try: item = item.decode('utf-8')
                    except Exception: item = item.decode('mbcs', errors='ignore')
                clean_items.append(item)

            if self.current_mode == "fixer":
                self.handle_fixer_items(clean_items, "드래그앤드롭")
            else:
                self.handle_pdf_items(clean_items)

        def _on_pick_files(self):
            mode = self.current_mode
            if mode == "fixer":
                flt = [("모든 파일", "*.*")]
                files = filedialog.askopenfilenames(title="파일 선택", filetypes=flt)
                if files: self.handle_fixer_items(files, "파일 선택")
            elif mode == "conv":
                flt = [("사진 및 문서", "*.jpg;*.jpeg;*.png;*.bmp;*.webp;*.docx;*.doc;*.xlsx;*.xls;*.xlsm;*.pptx;*.ppt;*.hwp;*.hwpx;*.txt;*.csv"), ("모든 파일", "*.*")]
                files = filedialog.askopenfilenames(title="파일 선택", filetypes=flt)
                if files: self.handle_pdf_items(files)
            else:
                flt = [("PDF 파일", "*.pdf"), ("모든 파일", "*.*")]
                files = filedialog.askopenfilenames(title="PDF 선택", filetypes=flt)
                if files: self.handle_pdf_items(files)

        def _on_pick_expense_template(self):
            path = filedialog.askopenfilename(
                title="기존 엑셀 양식 선택 (.xlsx)",
                filetypes=[("Excel 양식", "*.xlsx"), ("모든 파일", "*.*")]
            )
            if path:
                self.expense_template_path = path
                self.expense_template_label_var.set(os.path.basename(path))
                self.log(f"📑 엑셀 양식 지정됨: {os.path.basename(path)}")

        def _on_reset_expense_template(self):
            self.expense_template_path = ""
            self.expense_template_label_var.set("자동 탐색 / 기본 양식")
            self.log("📑 엑셀 양식이 기본값(자동 탐색)으로 초기화되었습니다.")

        def _on_pick_folder(self):
            folder = filedialog.askdirectory(title="폴더 선택")
            if folder:
                if self.current_mode == "expense":
                    self.handle_pdf_items([folder])
                else:
                    self.handle_fixer_items([folder], "폴더 선택")

        def handle_fixer_items(self, item_list, source_label="선택"):
            all_res = []
            for item in item_list:
                if os.path.exists(item):
                    res = process_path(item)
                    all_res.extend(res)

            if all_res:
                self.log(f"✅ [복구 완료] {len(all_res)}개 항목:")
                for old_n, new_n in all_res:
                    self.log(f"   • {old_n} -> {new_n}")
                winsound.MessageBeep(winsound.MB_ICONASTERISK)
                self._show_auto_toast("복구 완료", f"총 {len(all_res)}개 파일/폴더명이 복구되었습니다.", auto_close_ms=1000)
            else:
                self.log(f"✨ [확인] 선택한 항목이 이미 정상이거나 복구 대상이 없습니다.")
                winsound.MessageBeep(winsound.MB_ICONINFORMATION)
                self._show_auto_toast("확인", "깨진 파일명이 없거나 이미 정상입니다.", auto_close_ms=1000)

        def _set_busy(self, busy: bool, label: str = "변환 중..."):
            self._is_busy = busy
            if busy:
                self.btn_pick_primary.configure(state="disabled", text=label)
                self.btn_pick_folder.configure(state="disabled")
            else:
                default_lbl = "PDF 선택" if self.current_mode == "expense" else "파일 선택"
                self.btn_pick_primary.configure(state="normal", text=default_lbl)
                self.btn_pick_folder.configure(state="normal")

        def handle_pdf_items(self, item_list):
            if self._is_busy:
                self.log("⏳ 이전 변환 작업이 진행 중입니다. 완료 후 다시 시도해 주세요.")
                return

            mode = self.current_mode
            paths = []
            for it in item_list:
                if os.path.exists(it):
                    if os.path.isfile(it):
                        paths.append(it)
                    elif os.path.isdir(it):
                        for r, _, fnames in os.walk(it):
                            for fn in fnames:
                                paths.append(os.path.join(r, fn))

            if not paths:
                self.log("⚠️ 처리할 유효한 파일이 없습니다.")
                return

            if mode == "conv":
                img_files = [p for p in paths if os.path.splitext(p)[1].lower() in IMAGE_EXTS]
                doc_files = [p for p in paths if os.path.splitext(p)[1].lower() in DOC_EXTS]

                if not img_files and not doc_files:
                    self.log("⚠️ 변환 가능한 파일(사진, Word, Excel, HWP 등)이 없습니다.")
                    messagebox.showwarning("파일 확인", "변환 가능한 사진이나 문서 파일이 없습니다.")
                    return

                merge_flag = self.img_merge_var.get()
                cur_fit_val = self.excel_fit_var.get()
                fit_mode = "width" if "너비" in cur_fit_val else ("sheet" if "전체" in cur_fit_val else "none")

                self._set_busy(True, "변환 중...")

                def _worker():
                    img_ok_cnt = 0
                    doc_ok_cnt = 0
                    doc_fail_cnt = 0
                    try:
                        if img_files:
                            ok, out_pdfs, msg = convert_images_to_pdf(img_files, merge_into_single=merge_flag)
                            if ok:
                                img_ok_cnt = len(out_pdfs)
                                self._ui_queue.put(("log", f"📷 {msg}"))
                                for op in out_pdfs:
                                    self._ui_queue.put(("log", f"   -> {os.path.basename(op)}"))
                            else:
                                self._ui_queue.put(("log", f"❌ {msg}"))

                        if doc_files:
                            self._ui_queue.put(("log", f"📄 문서 {len(doc_files)}개 일괄 변환 시작..."))

                            def _on_prog(ev, payload):
                                if ev == "info":
                                    self._ui_queue.put(("log", f"💡 {payload}"))
                                elif ev == "item_ok":
                                    in_p, out_p, _ = payload
                                    self._ui_queue.put(("log", f"   • {os.path.basename(in_p)} -> {os.path.basename(out_p)}"))
                                elif ev == "item_err":
                                    in_p, err_m = payload
                                    self._ui_queue.put(("log", f"   ❌ {os.path.basename(in_p)}: {err_m}"))

                            batch_res = convert_docs_batch_to_pdf(
                                doc_files,
                                excel_fit_mode=fit_mode,
                                on_progress=_on_prog
                            )
                            doc_ok_cnt = sum(1 for _, ok_flag, _, _ in batch_res if ok_flag)
                            doc_fail_cnt = len(batch_res) - doc_ok_cnt
                            self._ui_queue.put(("log", f"📄 문서 변환 완료: {len(doc_files)}개 중 {doc_ok_cnt}개 성공"))

                        self._ui_queue.put(("conv_done", img_ok_cnt, doc_ok_cnt, doc_fail_cnt))
                    except Exception as ex:
                        self._ui_queue.put(("conv_err", str(ex)))

                threading.Thread(target=_worker, daemon=True).start()

            elif mode == "merge":
                pdf_files = [p for p in paths if p.lower().endswith('.pdf')]
                if len(pdf_files) < 2:
                    self.log("⚠️ 병합하려면 2개 이상의 PDF 파일이 필요합니다.")
                    messagebox.showwarning("PDF 병합", "2개 이상의 PDF 파일을 선택해 주세요.")
                    return

                sort_flag = self.pdf_sort_var.get()
                self._set_busy(True, "병합 중...")

                def _merge_worker():
                    try:
                        self._ui_queue.put(("log", f"📑 PDF 병합 진행 중 ({len(pdf_files)}개)..."))
                        ok, out_pdf, msg = merge_pdfs(pdf_files, sort_by_name=sort_flag)
                        if ok:
                            self._ui_queue.put(("log", f"📑 {msg}"))
                            self._ui_queue.put(("log", f"   -> {os.path.basename(out_pdf)}"))
                            self._ui_queue.put(("job_done", "info", "완료", f"PDF {len(pdf_files)}개가 병합되었습니다.\n저장: {os.path.basename(out_pdf)}"))
                        else:
                            self._ui_queue.put(("log", f"❌ {msg}"))
                            self._ui_queue.put(("job_done", "err", "오류", msg))
                    except Exception as ex:
                        self._ui_queue.put(("log", f"❌ PDF 병합 중 예외: {ex}"))
                        self._ui_queue.put(("job_done", "err", "오류", f"PDF 병합 중 오류가 발생했습니다:\n{ex}"))

                threading.Thread(target=_merge_worker, daemon=True).start()

            elif mode == "split":
                pdf_files = [p for p in paths if p.lower().endswith('.pdf')]
                if not pdf_files:
                    self.log("⚠️ 분할할 PDF 파일이 없습니다.")
                    return

                range_text = self.split_range_var.get().strip()
                self._set_busy(True, "분할 중...")

                def _split_worker():
                    try:
                        self._ui_queue.put(("log", f"✂️ PDF 분할·추출 진행 중 ({len(pdf_files)}개)..."))
                        total_created = 0
                        for pf in pdf_files:
                            ok, created, msg = split_or_extract_pdf(pf, range_text)
                            if ok:
                                total_created += len(created)
                                self._ui_queue.put(("log", f"✂️ [{os.path.basename(pf)}] {msg}"))
                                for cp in created:
                                    self._ui_queue.put(("log", f"   -> {os.path.basename(cp)}"))
                            else:
                                self._ui_queue.put(("log", f"❌ [{os.path.basename(pf)}] {msg}"))
                        self._ui_queue.put(("job_done", "info", "완료", f"총 {total_created}개 PDF 파일이 생성되었습니다."))
                    except Exception as ex:
                        self._ui_queue.put(("log", f"❌ PDF 분할 중 예외: {ex}"))
                        self._ui_queue.put(("job_done", "err", "오류", f"PDF 분할 중 오류가 발생했습니다:\n{ex}"))

                threading.Thread(target=_split_worker, daemon=True).start()

            elif mode == "compress":
                pdf_files = [p for p in paths if p.lower().endswith('.pdf')]
                if not pdf_files:
                    self.log("⚠️ 압축할 PDF 파일이 없습니다.")
                    return

                is_high = "고압축" in self.compress_level_var.get()
                dpi_val = 100 if is_high else 150
                quality_val = 70 if is_high else 78
                self._set_busy(True, "압축 중...")

                def _compress_worker():
                    try:
                        self._ui_queue.put(("log", f"📉 PDF 압축 진행 중 ({len(pdf_files)}개)..."))
                        succ_cnt = 0
                        for pf in pdf_files:
                            ok, out_p, msg = compress_pdf(pf, dpi=dpi_val, quality=quality_val)
                            if ok:
                                succ_cnt += 1
                                self._ui_queue.put(("log", f"   • [{os.path.basename(pf)}] {msg}"))
                            else:
                                self._ui_queue.put(("log", f"   ❌ [{os.path.basename(pf)}] {msg}"))
                        self._ui_queue.put(("job_done", "info", "완료", f"{succ_cnt}개 PDF의 압축이 완료되었습니다."))
                    except Exception as ex:
                        self._ui_queue.put(("log", f"❌ PDF 압축 중 예외: {ex}"))
                        self._ui_queue.put(("job_done", "err", "오류", f"PDF 압축 중 오류가 발생했습니다:\n{ex}"))

                threading.Thread(target=_compress_worker, daemon=True).start()

            elif mode == "rotate":
                pdf_files = [p for p in paths if p.lower().endswith('.pdf')]
                if not pdf_files:
                    self.log("⚠️ 회전할 PDF 파일이 없습니다.")
                    return

                rot_val = self.rotate_angle_var.get()
                ang = 180 if "180" in rot_val else (270 if "270" in rot_val else 90)
                self._set_busy(True, "회전 중...")

                def _rotate_worker():
                    try:
                        self._ui_queue.put(("log", f"🔄 PDF {ang}도 회전 진행 중 ({len(pdf_files)}개)..."))
                        succ_cnt = 0
                        for pf in pdf_files:
                            ok, out_p, msg = rotate_pdf(pf, angle=ang)
                            if ok:
                                succ_cnt += 1
                                self._ui_queue.put(("log", f"   • [{os.path.basename(pf)}] {msg}"))
                            else:
                                self._ui_queue.put(("log", f"   ❌ [{os.path.basename(pf)}] {msg}"))
                        self._ui_queue.put(("job_done", "info", "완료", f"{succ_cnt}개 PDF가 회전되었습니다."))
                    except Exception as ex:
                        self._ui_queue.put(("log", f"❌ PDF 회전 중 예외: {ex}"))
                        self._ui_queue.put(("job_done", "err", "오류", f"PDF 회전 중 오류가 발생했습니다:\n{ex}"))

                threading.Thread(target=_rotate_worker, daemon=True).start()

            elif mode == "repair":
                pdf_files = [p for p in paths if p.lower().endswith('.pdf')]
                if not pdf_files:
                    self.log("⚠️ 복구·잠금해제할 PDF 파일이 없습니다.")
                    return

                fallback_flag = self.repair_fallback_var.get()
                self._set_busy(True, "복구 중...")

                def _repair_worker():
                    try:
                        self._ui_queue.put(("log", f"🛡️ PDF 복구·잠금해제 진행 중 ({len(pdf_files)}개)..."))
                        succ_cnt = 0
                        fail_cnt = 0
                        for pf in pdf_files:
                            ok, out_p, msg = repair_and_unlock_pdf(pf, fallback_rasterize=fallback_flag)
                            if ok:
                                succ_cnt += 1
                                self._ui_queue.put(("log", f"   • [{os.path.basename(pf)}] {msg}"))
                                self._ui_queue.put(("log", f"     -> {os.path.basename(out_p)}"))
                            else:
                                fail_cnt += 1
                                self._ui_queue.put(("log", f"   ⚠️ [{os.path.basename(pf)}] {msg}"))

                        if succ_cnt > 0:
                            summary = f"{succ_cnt}개 PDF의 복구·잠금해제가 완료되었습니다."
                            if fail_cnt > 0:
                                summary += f"\n(제외/실패 {fail_cnt}건은 처리 내역을 확인하세요.)"
                            self._ui_queue.put(("job_done", "info", "완료", summary))
                        else:
                            self._ui_queue.put(("job_done", "warn", "처리 불가", "복구·잠금해제된 PDF가 없습니다.\n하단 처리 내역을 확인하세요."))
                    except Exception as ex:
                        self._ui_queue.put(("log", f"❌ PDF 복구 중 예외: {ex}"))
                        self._ui_queue.put(("job_done", "err", "오류", f"PDF 복구 중 오류가 발생했습니다:\n{ex}"))

                threading.Thread(target=_repair_worker, daemon=True).start()

            elif mode == "expense":
                # 직접 드롭한 .xlsx 파일만 엑셀 양식으로 자동 지정 (폴더 내 기존 결과 파일 오탐 방지)
                dropped_xlsx = [
                    it for it in item_list
                    if os.path.isfile(it)
                    and it.lower().endswith(".xlsx")
                    and not os.path.basename(it).startswith("~$")
                ]
                if dropped_xlsx:
                    self.expense_template_path = dropped_xlsx[0]
                    self.expense_template_label_var.set(os.path.basename(dropped_xlsx[0]))
                    self.log(f"📑 드롭된 엑셀 양식 자동 적용: {os.path.basename(dropped_xlsx[0])}")

                pdf_files = sorted(
                    p for p in paths
                    if p.lower().endswith(".pdf") and not os.path.basename(p).startswith("~$")
                )
                if not pdf_files:
                    if dropped_xlsx:
                        self.log("💡 엑셀 양식이 설정되었습니다. 이제 지출결의서 PDF 파일 또는 폴더를 놓아주세요.")
                    else:
                        self.log("⚠️ 처리할 지출결의서 PDF 파일이 없습니다.")
                        messagebox.showwarning("PDF 확인", "지출결의서 PDF 파일 또는 PDF가 들어있는 폴더를 선택해 주세요.")
                    return

                tpl_path = self.expense_template_path or None
                merge_flag = self.expense_merge_var.get()
                sort_flag = self.expense_sort_var.get()
                self._set_busy(True, "정리 중...")

                def _expense_worker():
                    try:
                        self._ui_queue.put(("log", f"📊 지출결의서 PDF → 엑셀 정리 시작 ({len(pdf_files)}개)..."))
                        ok, created, fail_cnt, msg = convert_expense_pdfs_to_excel(
                            pdf_files,
                            template_path=tpl_path,
                            merge_by_code=merge_flag,
                            sort_by_date=sort_flag,
                            on_log=lambda m: self._ui_queue.put(("log", m)),
                        )
                        if ok:
                            level = "warn" if fail_cnt > 0 else "info"
                            title = "일부 실패" if fail_cnt > 0 else "완료"
                            self._ui_queue.put(("job_done", level, title, msg))
                        else:
                            self._ui_queue.put(("job_done", "warn", "처리 불가", msg))
                    except Exception as ex:
                        self._ui_queue.put(("log", f"❌ 지출결의서 정리 중 예외: {ex}"))
                        self._ui_queue.put(("job_done", "err", "오류", f"지출결의서 정리 중 오류가 발생했습니다:\n{ex}"))

                threading.Thread(target=_expense_worker, daemon=True).start()

        def _on_register_menu(self):
            ok, msg = register_context_menu()
            if ok:
                winsound.MessageBeep(winsound.MB_ICONASTERISK)
                self._show_auto_toast("우클릭 등록", msg, auto_close_ms=1000)
                self.log(f"✨ {msg}")
            else:
                winsound.MessageBeep(winsound.MB_ICONHAND)
                messagebox.showerror("등록 실패", msg)
                self.log(f"❌ {msg}")

        def _on_unregister_menu(self):
            ok, msg = unregister_context_menu()
            if ok:
                winsound.MessageBeep(winsound.MB_ICONASTERISK)
                self._show_auto_toast("우클릭 삭제", msg, auto_close_ms=1000)
                self.log(f"🗑️ {msg}")
            else:
                winsound.MessageBeep(winsound.MB_ICONHAND)
                messagebox.showerror("삭제 실패", msg)
                self.log(f"❌ {msg}")

        def _on_create_shortcut(self):
            ok, msg = create_desktop_shortcut()
            if ok:
                winsound.MessageBeep(winsound.MB_ICONASTERISK)
                self._show_auto_toast("바로가기", msg, auto_close_ms=1000)
                self.log(f"📌 {msg}")
            else:
                winsound.MessageBeep(winsound.MB_ICONHAND)
                messagebox.showerror("생성 실패", msg)
                self.log(f"❌ {msg}")

    app = ModernPurchasingUtility()
    app.mainloop()


def main():
    if len(sys.argv) > 1:
        arg1 = sys.argv[1].lower()
        if arg1 == "--register":
            ok, msg = register_context_menu()
            print(msg)
            ctypes.windll.user32.MessageBoxW(0, msg, APP_TITLE, 0x40 if ok else 0x10)
            return
        elif arg1 == "--unregister":
            ok, msg = unregister_context_menu()
            print(msg)
            ctypes.windll.user32.MessageBoxW(0, msg, APP_TITLE, 0x40 if ok else 0x10)
            return
        elif arg1 == "--shortcut":
            ok, msg = create_desktop_shortcut()
            print(msg)
            ctypes.windll.user32.MessageBoxW(0, msg, APP_TITLE, 0x40 if ok else 0x10)
            return

        targets = sys.argv[1:]
        all_results = []

        for target in targets:
            if os.path.exists(target):
                res = process_path(target)
                all_results.extend(res)

        count = len(all_results)
        if count > 0:
            msg = f"파일명 복구 완료\n\n총 {count}개 항목이 정상 복구되었습니다."
        else:
            msg = "선택하신 항목의 파일명이 이미 정상입니다."

        show_auto_alert(APP_TITLE, msg, auto_close_sec=1)
    else:
        launch_main_gui()


if __name__ == "__main__":
    main()
