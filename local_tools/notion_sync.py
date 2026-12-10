"""노션 구매 검수 총괄 DB(CSV + MD 본문) -> 구글 시트 DB 백그라운드 동기화 엔진.

사용법:
  1) 최초 1회 노션 로그인 (창 열림, 세션 저장):
       python local_tools/notion_sync.py --login
  2) 완전 백그라운드 자동 동기화 (09:15 스케줄러 기본 실행):
       python local_tools/notion_sync.py
  3) 이미 내려받은 노션 Export(.zip 또는 압축 푼 폴더)로 즉시 동기화:
       python local_tools/notion_sync.py --source "C:\\Users\\user\\Downloads\\...zip"
  4) 변경 예정 내역만 미리 보기 (구글 시트 수정 안 함):
       python local_tools/notion_sync.py --source "..." --dry-run
"""

import argparse
import csv
import datetime
import json
import os
import pathlib
import re
import shutil
import subprocess
import sys
import tempfile
import time
import zipfile

if sys.platform.startswith("win"):
    try:
        if sys.stdout:
            sys.stdout.reconfigure(encoding="utf-8")
        if sys.stderr:
            sys.stderr.reconfigure(encoding="utf-8")
    except Exception:
        pass

_TOOL_DIR = pathlib.Path(__file__).resolve().parent
_ROOT_DIR = _TOOL_DIR.parent
if str(_ROOT_DIR) not in sys.path:
    sys.path.insert(0, str(_ROOT_DIR))

from dotenv import load_dotenv
import requests

from shared_rules import (
    KST,
    extract_date_from_req_no,
    merge_db_records,
    normalize_db_record,
    normalize_req_no,
    now_kst,
    parse_krw_amount,
    parse_record_kst_date,
    today_kst,
)

DEFAULT_PROFILE_DIR = _TOOL_DIR / ".notion_chrome_profile"
DEFAULT_TMP_DL_DIR = _TOOL_DIR / ".notion_tmp_dl"
DEFAULT_LOG_DIR = _TOOL_DIR / "notion_sync_logs"
LOCAL_CACHE_PATH = _ROOT_DIR / "local_cache.json"

# 노션 마크다운 상단 속성 헤더 판별용 기본 키 목록 (CSV 헤더가 함께 병합됨)
_DEFAULT_NOTION_PROP_KEYS = {
    "구매요청번호", "업무단계", "구분", "과제번호", "연구책임자", "학과(부서)",
    "구매요청액", "결의완료일", "발주요청일", "계약기한", "계약번호", "협력사명",
    "계약금액", "계약금액(해외)", "외자", "지급방식", "계약서", "증권", "계약체크여부",
    "세금계산서(잔금)", "지급기한일", "검사요청일", "검사보완일", "자산등재",
    "소모품(용역,공사)", "불출기간", "태그불출일", "연번_TAG", "청구서접수(최종)",
    "지체상금", "지체상금액", "최종편집일시", "금액비교", "선급금(%)", "선급금액",
    "선금증빙(계산서 포함)", "청구서접수(선금)", "청구서접수(중도금)", "중도금(%)",
    "중도금액", "중도금증빙(계산서 포함)", "검수담당메일", "검수담당연락처",
    "검수담당자명", "검수처리", "등록내역", "메모", "생성 일시", "생성일시",
    "제출기한", "추가조치", "공고게시일", "서류마감일", "입찰공고번호", "입찰단계",
    "입찰마감일", "입찰방법", "현장설명일(공사)",
}

_ATTACHMENT_EXT_RE = re.compile(
    r"^!?\[[^\]]*\]\([^)]+\.(?:pdf|png|jpe?g|gif|webp|bmp|xlsx?|csv|hwpx?|docx?|pptx?|zip|7z|rar)\)$",
    re.IGNORECASE,
)
_MD_MAILTO_RE = re.compile(r"\[([^\]]+)\]\(mailto:([^)]+)\)", re.IGNORECASE)
_MD_LINK_RE = re.compile(r"\[([^\]]+)\]\((https?://[^)]+)\)", re.IGNORECASE)
_NOTION_KOR_DATETIME_RE = re.compile(
    r"(20\d{2})년\s*(\d{1,2})월\s*(\d{1,2})일(?:\s*(오전|오후)\s*(\d{1,2}):(\d{2}))?"
)

# 구글 시트에 동기화할 노션 확정 필드
NOTION_TRACKED_FIELDS = (
    "계약번호",
    "계약금액",
    "계약금액(해외)",
    "발주요청일",
    "계약기한",
    "결의완료일",
    "업무단계",
    "노션비고",
    "업체담당자정보",
    "물품담당자",
)


def _load_env():
    env_file = _ROOT_DIR / ".env"
    if env_file.exists():
        load_dotenv(env_file)
    load_dotenv()


def clean_notion_date(val, with_time=False):
    """'2026년 12월 7일', '2026년 10월 28일 오후 2:11' 등을 'YYYY-MM-DD' 또는 'YYYY-MM-DD HH:MM:SS'로 변환합니다."""
    s = str(val or "").strip()
    if not s:
        return ""
    m = _NOTION_KOR_DATETIME_RE.search(s)
    if m:
        y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
        try:
            dt_date = datetime.date(y, mo, d)
        except ValueError:
            return ""
        if with_time and m.group(4) and m.group(5) and m.group(6):
            ampm, hh, mm = m.group(4), int(m.group(5)), int(m.group(6))
            if ampm == "오후" and hh < 12:
                hh += 12
            elif ampm == "오전" and hh == 12:
                hh = 0
            return f"{dt_date.strftime('%Y-%m-%d')} {hh:02d}:{mm:02d}:00"
        return dt_date.strftime("%Y-%m-%d")

    parsed = parse_record_kst_date(s)
    if parsed:
        return f"{parsed.strftime('%Y-%m-%d')} 00:00:00" if with_time else parsed.strftime("%Y-%m-%d")
    return ""


def clean_notion_krw(val):
    """'₩12,800,000' -> '12,800,000원' (0원/공란이면 '')."""
    amt = parse_krw_amount(val)
    return f"{amt:,}원" if amt > 0 else ""


def clean_notion_contract_no(val):
    """계약번호 공백/소수점(.0)을 정리합니다."""
    s = str(val or "").strip()
    if not s:
        return ""
    s = re.sub(r"\.0+$", "", s)
    compact = re.sub(r"[\s\-]", "", s)
    if re.fullmatch(r"\d{8,14}", compact):
        return compact
    return s


def _clean_md_inline(text):
    """마크다운 메일/웹 링크와 공백을 깔끔한 일반 텍스트로 정제합니다."""
    s = _MD_MAILTO_RE.sub(lambda m: m.group(2).strip() or m.group(1).strip(), text)
    s = _MD_LINK_RE.sub(lambda m: m.group(1).strip(), s)
    s = re.sub(r"[ \t]+", " ", s).strip()
    return s


def _join_soft_wrapped_lines(lines):
    """단락 내부 줄바꿈('... / \\n email@...' 또는 '이름 / 번호\\nemail@...')을 한 줄로 자연스럽게 합칩니다."""
    joined = ""
    for raw_ln in lines:
        ln = _clean_md_inline(raw_ln)
        if not ln:
            continue
        if not joined:
            joined = ln
        elif joined.endswith("/"):
            joined = f"{joined} {ln}"
        elif "@" in ln and "/" in joined and not ln.startswith(("실사용자", "업체담당자", "담당자")):
            joined = f"{joined} / {ln}"
        else:
            joined = f"{joined} / {ln}" if re.match(r"^(?:0\d{1,2}|1\d{3})[\-\s]?\d{3,4}", ln) else f"{joined} {ln}"
    # 끝 슬래시 정리 ('박은표 / 1588-8377 /' -> '박은표 / 1588-8377')
    joined = re.sub(r"\s*/\s*$", "", joined)
    joined = re.sub(r"\s*/\s*/\s*", " / ", joined)
    return joined.strip()


def parse_notion_md_body(md_text, known_prop_keys=None):
    """노션 Export .md 파일에서 상단 속성 블록을 제외한 최하단 페이지 본문(실사용자·업체담당자·비고)을 추출합니다."""
    result = {
        "req_no": "",
        "user_contact": "",
        "vendor_contact": "",
        "bottom_note": "",
    }
    if not md_text:
        return result

    text = md_text.replace("\r\n", "\n").replace("\r", "\n")
    lines = text.split("\n")

    # 1. 첫 줄 '# 202612070001'에서 구매요구번호 추출
    for ln in lines[:5]:
        s = ln.strip()
        if s.startswith("# "):
            cand = normalize_req_no(s[2:].strip())
            if cand and re.fullmatch(r"\d{10,14}", cand):
                result["req_no"] = cand
            else:
                m_req = re.search(r"(20\d{6}\d{4})", s)
                if m_req:
                    result["req_no"] = m_req.group(1)
            break

    # 2. 상단 속성 블록 끝 위치 찾기
    prop_keys = set(_DEFAULT_NOTION_PROP_KEYS)
    if known_prop_keys:
        prop_keys.update(str(k).strip() for k in known_prop_keys if str(k).strip())

    # 속성 키로 시작하는 마지막 줄을 찾되, 상단 헤더 영역(문서 앞쪽)에서 탐색
    last_prop_idx = -1
    for idx, ln in enumerate(lines):
        if idx == 0 and ln.startswith("# "):
            continue
        m_kv = re.match(r"^([^:\n]{1,35}):\s*", ln)
        if m_kv and m_kv.group(1).strip() in prop_keys:
            last_prop_idx = idx

    if last_prop_idx >= 0:
        # 마지막 속성 줄 이후 첫 빈 줄 다음부터가 페이지 본문
        body_start = last_prop_idx + 1
        while body_start < len(lines) and lines[body_start].strip() != "":
            body_start += 1
        body_text = "\n".join(lines[body_start:]).strip()
    else:
        parts = text.split("\n\n", 2)
        body_text = parts[2].strip() if len(parts) >= 3 else ""

    if not body_text:
        return result

    # 3. 단락별 정제 (첨부파일 PDF/이미지 링크 제거, 실사용자·업체담당자·전체 본문 비고 추출)
    paragraphs = [p.strip() for p in re.split(r"\n{2,}", body_text) if p.strip()]
    cleaned_paras = []
    user_contacts = []
    vendor_contacts = []

    for para in paragraphs:
        para_lines = [ln.strip() for ln in para.split("\n") if ln.strip()]
        # 첨부파일 링크 줄 제거
        content_lines = [ln for ln in para_lines if not _ATTACHMENT_EXT_RE.match(ln)]
        if not content_lines:
            continue

        joined = _join_soft_wrapped_lines(content_lines)
        if not joined:
            continue

        cleaned_paras.append(joined)

        m_user = re.match(r"^실사용자\s*[:：]?\s*(.+)$", joined)
        if m_user:
            val = m_user.group(1).strip(" /:-")
            if val:
                user_contacts.append(val)
            continue

        m_ven = re.match(r"^업체\s*담당자\s*[:：]?\s*(.+)$", joined)
        if m_ven:
            val = m_ven.group(1).strip(" /:-")
            if val:
                vendor_contacts.append(val)
            continue

    result["user_contact"] = " / ".join(dict.fromkeys(user_contacts))
    result["vendor_contact"] = " / ".join(dict.fromkeys(vendor_contacts))
    result["bottom_note"] = "\n".join(cleaned_paras)
    return result


def _safe_extract_zip(zip_path, dest_dir):
    """Zip-Slip 방어 및 한글 파일명(CP949/UTF-8) 깨짐 보정 압축 해제 (중첩 .zip 포함)."""
    dest_root = pathlib.Path(dest_dir).resolve()
    with zipfile.ZipFile(zip_path, "r") as zf:
        for info in zf.infolist():
            if info.is_dir():
                continue
            raw_name = info.filename
            if not (info.flag_bits & 0x800):
                try:
                    raw_name = raw_name.encode("cp437").decode("utf-8")
                except Exception:
                    try:
                        raw_name = raw_name.encode("cp437").decode("cp949")
                    except Exception:
                        pass
            target = (dest_root / raw_name).resolve()
            if not str(target).startswith(str(dest_root)):
                continue
            target.parent.mkdir(parents=True, exist_ok=True)
            with zf.open(info, "r") as src, open(target, "wb") as dst:
                shutil.copyfileobj(src, dst)

    # 노션 이중 zip(Export-xxx.zip 내부 zip) 자동 1단계 추가 해제
    nested_zips = list(dest_root.rglob("*.zip"))
    for nz in nested_zips:
        sub_dir = nz.parent / f"_unzipped_{nz.stem[:16]}"
        sub_dir.mkdir(parents=True, exist_ok=True)
        _safe_extract_zip(nz, sub_dir)
        try:
            nz.unlink()
        except Exception:
            pass


def _find_best_csv(root_dir):
    csvs = sorted(pathlib.Path(root_dir).rglob("*.csv"))
    if not csvs:
        return None
    all_csvs = [p for p in csvs if p.stem.lower().endswith("_all")]
    if all_csvs:
        return max(all_csvs, key=lambda p: p.stat().st_size)
    return max(csvs, key=lambda p: p.stat().st_size)


def _record_latest_activity_date(row, req_no):
    """증분 필터(--days N) 판정용 최신 활동일을 계산합니다."""
    cands = []
    for k in ("최종편집일시", "결의완료일", "발주요청일", "생성일시", "생성 일시"):
        d_str = clean_notion_date(row.get(k, ""), with_time=False)
        if d_str:
            try:
                cands.append(datetime.date.fromisoformat(d_str))
            except ValueError:
                pass
    cno_d = extract_date_from_req_no(clean_notion_contract_no(row.get("계약번호", "")))
    if cno_d:
        cands.append(cno_d)
    req_d = extract_date_from_req_no(req_no)
    if req_d:
        cands.append(req_d)
    return max(cands) if cands else None


def parse_notion_export(source_path, lookback_days=90, today=None):
    """노션 Export(.zip 또는 폴더)에서 CSV 속성 + .md 최하단 비고를 병합 추출합니다.

    Args:
        source_path: .zip 파일 경로 또는 압축 해제된 디렉토리 경로
        lookback_days: 최근 N일 내 활동 건만 필터 (0 이하이면 전체 반환)
        today: 기준일 (테스트용 override, 기본 today_kst())

    Returns:
        list[dict]: 구매요구번호별 정규화된 노션 레코드 목록
    """
    src = pathlib.Path(source_path)
    if not src.exists():
        raise FileNotFoundError(f"노션 Export 경로를 찾을 수 없습니다: {src}")

    tmp_ctx = None
    try:
        if src.is_file() and src.suffix.lower() == ".zip":
            tmp_ctx = tempfile.TemporaryDirectory(prefix="notion_export_")
            _safe_extract_zip(src, tmp_ctx.name)
            work_dir = pathlib.Path(tmp_ctx.name)
        else:
            work_dir = src

        csv_path = _find_best_csv(work_dir)
        if not csv_path:
            raise FileNotFoundError(f"Export 경로에서 .csv 파일을 찾지 못했습니다: {work_dir}")

        with csv_path.open("r", encoding="utf-8-sig", newline="") as f:
            reader = csv.DictReader(f)
            csv_headers = list(reader.fieldnames or [])
            raw_rows = list(reader)

        # .md 본문 인덱싱 (구매요구번호 -> {user_contact, vendor_contact, bottom_note})
        md_index = {}
        for md_path in work_dir.rglob("*.md"):
            try:
                md_txt = md_path.read_text(encoding="utf-8", errors="ignore")
            except Exception:
                continue
            parsed_md = parse_notion_md_body(md_txt, known_prop_keys=csv_headers)
            req_key = parsed_md.get("req_no", "")
            if not req_key:
                m_fn = re.match(r"^(20\d{6}\d{4})\b", md_path.name)
                if m_fn:
                    req_key = m_fn.group(1)
            if not req_key:
                continue
            prev = md_index.get(req_key)
            if not prev or len(parsed_md.get("bottom_note", "")) > len(prev.get("bottom_note", "")):
                md_index[req_key] = parsed_md

        ref_today = today or today_kst()
        cutoff_date = (ref_today - datetime.timedelta(days=lookback_days)) if lookback_days and lookback_days > 0 else None

        records_by_req = {}
        for row in raw_rows:
            raw_req = (row.get("구매요청번호") or row.get("구매요구번호") or "").strip()
            req_no = normalize_req_no(raw_req)
            if not req_no or not re.fullmatch(r"\d{10,14}", req_no):
                continue

            if cutoff_date is not None:
                latest_d = _record_latest_activity_date(row, req_no)
                if latest_d and latest_d < cutoff_date:
                    continue

            cno = clean_notion_contract_no(row.get("계약번호", ""))
            contract_amt = clean_notion_krw(row.get("계약금액", ""))
            req_amt = clean_notion_krw(row.get("구매요청액", ""))
            fx_amt = str(row.get("계약금액(해외)", "") or "").strip()
            po_date = clean_notion_date(row.get("발주요청일", ""), with_time=False)
            due_date = clean_notion_date(row.get("계약기한", ""), with_time=False)
            res_date = clean_notion_date(row.get("결의완료일", ""), with_time=False)
            created_dt = clean_notion_date(row.get("생성일시") or row.get("생성 일시") or "", with_time=True)
            stage = str(row.get("업무단계", "") or "").strip()
            p_no = str(row.get("과제번호", "") or "").strip()
            vendor = str(row.get("협력사명", "") or "").strip()
            pi_name = str(row.get("연구책임자", "") or "").strip()
            pi_dept = str(row.get("학과(부서)", "") or "").strip()
            pi_info = f"{pi_name} ({pi_dept})" if (pi_name and pi_dept) else (pi_name or pi_dept)
            csv_memo = str(row.get("메모", "") or "").strip()

            md_info = md_index.get(req_no, {})
            bottom_note = md_info.get("bottom_note", "").strip()
            user_contact = md_info.get("user_contact", "").strip()
            vendor_contact = md_info.get("vendor_contact", "").strip()

            # 요청분석일자 기본값 (신규 행 추가 시 분할발주 기준일 폴백용)
            default_analyzed_at = (
                f"{res_date} 00:00:00" if res_date
                else created_dt
                or (f"{po_date} 00:00:00" if po_date else "")
            )

            rec = {
                "구매요구번호": req_no,
                "과제번호": p_no,
                "업체명": vendor,
                "구매요청액": req_amt or contract_amt,
                "계약번호": cno,
                "계약금액": contract_amt,
                "계약금액(해외)": fx_amt,
                "발주요청일": po_date,
                "계약기한": due_date,
                "결의완료일": res_date,
                "업무단계": stage,
                "연구책임자정보": pi_info,
                "물품담당자": user_contact,
                "업체담당자정보": vendor_contact,
                "업체담당자 정보": vendor_contact,
                "노션비고": bottom_note,
                "비고사항": csv_memo,
                "물품비고": csv_memo,
                "요청분석일자": default_analyzed_at,
            }
            records_by_req[req_no] = rec

        return sorted(records_by_req.values(), key=lambda r: r["구매요구번호"])
    finally:
        if tmp_ctx is not None:
            tmp_ctx.cleanup()


def _is_richer_contact(new_val, old_val):
    """노션에서 추출한 연락처가 기존 값보다 정보를 더 많이 담고 있는지 판정합니다."""
    n = str(new_val or "").strip()
    o = str(old_val or "").strip()
    if not n:
        return False
    if not o or o in ("미검출", "없음", "-", "/ /"):
        return True
    # 기존 값에 전화번호나 이메일이 없고 새 값에 있으면 갱신
    has_phone_o = bool(re.search(r"\d{2,4}-\d{3,4}-\d{4}", o))
    has_email_o = "@" in o
    has_phone_n = bool(re.search(r"\d{2,4}-\d{3,4}-\d{4}", n))
    has_email_n = "@" in n
    if (has_phone_n and not has_phone_o) or (has_email_n and not has_email_o):
        return True
    return False


def plan_sheet_sync(notion_records, existing_sheet_rows, update_existing_only=False):
    """노션 레코드와 기존 구글 시트 행을 안전하게 병합 비교하여 실제 변경/신규 Payload 목록을 생성합니다.

    기존 행의 Raw_data, 사업자번호, 계좌번호, 예금주, 상세 연구책임자정보, 기존 요청분석일자는 절대 덮어쓰지 않고 보존합니다.
    """
    merged_existing = merge_db_records(existing_sheet_rows or [], None)
    existing_map = {
        normalize_req_no(r.get("구매요구번호", "")): r
        for r in merged_existing
        if normalize_req_no(r.get("구매요구번호", ""))
    }

    updates = []
    inserts = []
    skipped = 0

    for nrec in notion_records:
        req_no = normalize_req_no(nrec.get("구매요구번호", ""))
        if not req_no:
            continue

        if req_no in existing_map:
            base = dict(existing_map[req_no])
            changed_fields = []

            # 1. 노션 확정 필드(계약번호/계약금액/해외/발주요청일/계약기한/결의완료일/업무단계/노션비고)는 비어있지 않으면 최신값 반영
            for key in ("계약번호", "계약금액", "계약금액(해외)", "발주요청일", "계약기한", "결의완료일", "업무단계", "노션비고"):
                new_v = str(nrec.get(key, "") or "").strip()
                old_v = str(base.get(key, "") or "").strip()
                if new_v and new_v != old_v:
                    base[key] = new_v
                    changed_fields.append(key)

            # 2. 연락처(업체담당자정보/물품담당자)는 비어있거나 노션 쪽이 더 상세할 때만 보완
            if _is_richer_contact(nrec.get("업체담당자정보"), base.get("업체담당자정보")):
                v_new = nrec["업체담당자정보"].strip()
                if v_new != str(base.get("업체담당자정보", "") or "").strip():
                    base["업체담당자정보"] = v_new
                    base["업체담당자 정보"] = v_new
                    changed_fields.append("업체담당자정보")

            if _is_richer_contact(nrec.get("물품담당자"), base.get("물품담당자")):
                u_new = nrec["물품담당자"].strip()
                if u_new != str(base.get("물품담당자", "") or "").strip():
                    base["물품담당자"] = u_new
                    changed_fields.append("물품담당자")

            # 3. 기본 식별 필드(과제번호/업체명/구매요청액/연구책임자정보/비고사항)는 기존값이 비어있을 때만 안전하게 보완
            for fill_key in ("과제번호", "업체명", "구매요청액", "연구책임자정보", "비고사항"):
                new_v = str(nrec.get(fill_key, "") or "").strip()
                old_v = str(base.get(fill_key, "") or "").strip()
                if new_v and (not old_v or old_v in ("미검출", "없음", "⚠️ 확인 불가", "-")):
                    base[fill_key] = new_v
                    if fill_key == "비고사항":
                        base["물품비고"] = new_v
                    changed_fields.append(fill_key)

            if changed_fields:
                base["구매요구번호"] = req_no
                updates.append({"req_no": req_no, "changed_fields": changed_fields, "payload": base})
            else:
                skipped += 1
        else:
            if update_existing_only:
                skipped += 1
                continue
            payload = dict(nrec)
            payload["구매요구번호"] = req_no
            payload.setdefault("Raw_data", "{}")
            inserts.append({"req_no": req_no, "changed_fields": ["신규추가"], "payload": payload})

    return {"updates": updates, "inserts": inserts, "skipped": skipped}


def _update_local_cache(synced_items):
    """로컬 스트림릿용 local_cache.json에도 동기화 결과를 함께 반영합니다."""
    if not synced_items:
        return
    cache = {}
    if LOCAL_CACHE_PATH.exists():
        try:
            cache = json.loads(LOCAL_CACHE_PATH.read_text(encoding="utf-8"))
            if not isinstance(cache, dict):
                cache = {}
        except Exception:
            cache = {}

    for item in synced_items:
        req_no = item["req_no"]
        payload = dict(item["payload"])
        raw_field = payload.pop("Raw_data", None)
        entry = cache.get(req_no, {"meta": {}, "raw": {}})
        entry.setdefault("meta", {}).update(payload)
        if not entry.get("raw") and isinstance(raw_field, str) and raw_field.strip().startswith("{"):
            try:
                entry["raw"] = json.loads(raw_field)
            except Exception:
                pass
        cache[req_no] = entry

    tmp_path = LOCAL_CACHE_PATH.with_suffix(".json.tmp")
    tmp_path.write_text(json.dumps(cache, ensure_ascii=False, indent=2), encoding="utf-8")
    os.replace(tmp_path, LOCAL_CACHE_PATH)


def sync_to_gsheets(gsheets_url, notion_records, update_existing_only=False, dry_run=False, logger=print):
    """구글 시트 Apps Script API로 변경/신규 노션 데이터를 동기화합니다."""
    if not gsheets_url:
        raise ValueError("GSHEETS_URL 환경변수가 .env에 설정되어 있지 않습니다.")

    logger(f"[1/3] 구글 시트 기존 데이터 조회 중...")
    resp = requests.get(gsheets_url, timeout=25)
    resp.raise_for_status()
    existing_rows = resp.json()
    if not isinstance(existing_rows, list):
        existing_rows = []
    logger(f"  -> 기존 구글 시트 행 수: {len(existing_rows)}행")

    plan = plan_sheet_sync(
        notion_records,
        existing_rows,
        update_existing_only=update_existing_only,
    )
    updates = plan["updates"]
    inserts = plan["inserts"]
    skipped = plan["skipped"]
    logger(
        f"[2/3] 비교 완료 | 업데이트 대상: {len(updates)}건 / 신규 추가: {len(inserts)}건 / 변경 없음(스킵): {skipped}건"
    )

    if dry_run:
        for item in updates[:10]:
            logger(f"  [DRY-RUN UPDATE] {item['req_no']} -> 변경: {', '.join(item['changed_fields'])}")
        for item in inserts[:10]:
            p = item["payload"]
            logger(f"  [DRY-RUN INSERT] {item['req_no']} | {p.get('업체명','')} | 계약번호:{p.get('계약번호','')} | 계약금액:{p.get('계약금액','')}")
        return {"updated": len(updates), "inserted": len(inserts), "skipped": skipped, "failed": 0, "dry_run": True}

    to_push = updates + inserts
    ok_items = []
    failed = 0
    logger(f"[3/3] 구글 시트 반영 시작 (총 {len(to_push)}건)...")
    for idx, item in enumerate(to_push, 1):
        req_no = item["req_no"]
        payload = item["payload"]
        try:
            r = requests.post(gsheets_url, json={"data": payload}, timeout=25)
            if r.status_code == 200:
                ok_items.append(item)
            else:
                failed += 1
                logger(f"  [실패] {req_no}: HTTP {r.status_code} ({r.text[:120]})")
        except Exception as e:
            failed += 1
            logger(f"  [에러] {req_no}: {e}")
        if idx % 20 == 0 or idx == len(to_push):
            logger(f"  -> 진행률: {idx}/{len(to_push)}건 (성공 {len(ok_items)} / 실패 {failed})")
        # Apps Script 분당 호출 제한 보호용 미세 간격
        time.sleep(0.15)

    _update_local_cache(ok_items)
    return {
        "updated": sum(1 for x in ok_items if x in updates),
        "inserted": sum(1 for x in ok_items if x in inserts),
        "skipped": skipped,
        "failed": failed,
        "dry_run": False,
    }


def _notify_windows(title, message):
    """윈도우 알림(실패/로그인 만료 시)을 비차단으로 표시합니다."""
    if not sys.platform.startswith("win"):
        return
    try:
        ps = (
            "Add-Type -AssemblyName System.Windows.Forms; "
            "$n = New-Object System.Windows.Forms.NotifyIcon; "
            "$n.Icon = [System.Drawing.SystemIcons]::Information; "
            "$n.Visible = $true; "
            f"$n.ShowBalloonTip(7000, '{title.replace(chr(39), '')}', '{message.replace(chr(39), '')}', [System.Windows.Forms.ToolTipIcon]::Info); "
            "Start-Sleep -Seconds 8; $n.Dispose()"
        )
        subprocess.Popen(
            ["powershell", "-NoProfile", "-WindowStyle", "Hidden", "-Command", ps],
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
    except Exception:
        pass


def _build_chrome_driver(profile_dir, download_dir=None, headless=True):
    from selenium import webdriver
    from selenium.webdriver.chrome.options import Options as ChromeOptions

    profile_path = pathlib.Path(profile_dir).resolve()
    profile_path.mkdir(parents=True, exist_ok=True)

    opts = ChromeOptions()
    opts.add_argument(f"--user-data-dir={profile_path}")
    opts.add_argument("--no-sandbox")
    opts.add_argument("--disable-dev-shm-usage")
    opts.add_argument("--disable-popup-blocking")
    opts.add_argument("--window-size=1600,1000")
    opts.add_argument("--lang=ko-KR")
    if headless:
        opts.add_argument("--headless=new")
        opts.add_argument("--disable-gpu")

    if download_dir:
        dl_path = str(pathlib.Path(download_dir).resolve())
        pathlib.Path(dl_path).mkdir(parents=True, exist_ok=True)
        opts.add_experimental_option("prefs", {
            "download.default_directory": dl_path,
            "download.prompt_for_download": False,
            "download.directory_upgrade": True,
            "safebrowsing.enabled": True,
        })

    driver = webdriver.Chrome(options=opts)
    if headless and download_dir:
        try:
            driver.execute_cdp_cmd(
                "Page.setDownloadBehavior",
                {"behavior": "allow", "downloadPath": str(pathlib.Path(download_dir).resolve())},
            )
        except Exception:
            pass
    return driver


def run_interactive_login(notion_url, profile_dir=DEFAULT_PROFILE_DIR, logger=print):
    """최초 1회 노션 로그인용 보이는 크롬 창을 열어 세션을 저장합니다."""
    url = notion_url or "https://www.notion.so/login"
    logger("====================================================")
    logger("  [최초 1회] 노션 로그인용 크롬 창을 엽니다.")
    logger("  1) 크롬에서 노션에 로그인하고 구매 DB 화면이 보이면")
    logger("  2) 이 검은 창으로 돌아와 Enter 키를 눌러주세요.")
    logger("====================================================")
    driver = _build_chrome_driver(profile_dir=profile_dir, download_dir=None, headless=False)
    try:
        driver.get(url)
        input("\n노션 DB 화면이 정상 표시되면 Enter를 눌러 세션을 저장하세요... ")
        logger(f"✅ 노션 로그인 세션 저장 완료: {profile_dir}")
    finally:
        try:
            driver.quit()
        except Exception:
            pass


def _click_first_visible(driver, xpaths, timeout=15):
    from selenium.webdriver.common.by import By
    from selenium.webdriver.support.ui import WebDriverWait

    end_time = time.time() + timeout
    while time.time() < end_time:
        for xp in xpaths:
            try:
                els = driver.find_elements(By.XPATH, xp)
                for el in els:
                    if el.is_displayed():
                        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", el)
                        el.click()
                        return True
            except Exception:
                continue
        time.sleep(0.4)
    return False


def export_notion_via_browser(
    notion_url,
    download_dir=DEFAULT_TMP_DL_DIR,
    profile_dir=DEFAULT_PROFILE_DIR,
    headless=True,
    include_subpages=True,
    download_timeout=240,
    logger=print,
):
    """헤드리스 크롬으로 노션 DB에 접속해 Markdown & CSV(.zip)를 자동 내보내기합니다."""
    if not notion_url:
        raise ValueError("NOTION_DB_URL 환경변수가 .env에 설정되어 있지 않습니다.")

    dl_dir = pathlib.Path(download_dir).resolve()
    if dl_dir.exists():
        shutil.rmtree(dl_dir, ignore_errors=True)
    dl_dir.mkdir(parents=True, exist_ok=True)

    logger(f"[브라우저] 노션 DB 접속 중... (headless={headless})")
    driver = _build_chrome_driver(profile_dir=profile_dir, download_dir=dl_dir, headless=headless)
    try:
        driver.get(notion_url)
        time.sleep(6)

        cur_url = (driver.current_url or "").lower()
        if "/login" in cur_url or "notion.so/login" in cur_url:
            _notify_windows("구매추출기 노션 동기화", "노션 로그인 세션이 만료되었습니다. 노션_최초로그인.bat을 실행해 주세요.")
            raise RuntimeError("노션 로그인 세션이 만료되어 로그인 페이지로 이동했습니다. '--login'으로 재로그인하세요.")

        # 1. 우상단 '...' 메뉴 클릭
        clicked_more = _click_first_visible(driver, [
            "//*[contains(@class, 'notion-topbar-more-button')]",
            "//*[@role='button' and (contains(@aria-label, '더 보기') or contains(@aria-label, '더보기') or contains(@aria-label, 'More') or contains(@aria-label, '작업'))]",
        ], timeout=20)
        if not clicked_more:
            raise RuntimeError("노션 우상단 '...' 메뉴 버튼을 찾지 못했습니다.")
        time.sleep(1.2)

        # 2. '내보내기' / 'Export' 메뉴 클릭
        clicked_export_menu = _click_first_visible(driver, [
            "//*[@role='menuitem' and (contains(., '내보내기') or contains(., 'Export'))]",
            "//*[self::div or self::span][normalize-space(text())='내보내기' or normalize-space(text())='Export']",
        ], timeout=12)
        if not clicked_export_menu:
            raise RuntimeError("노션 메뉴에서 '내보내기(Export)' 항목을 찾지 못했습니다.")
        time.sleep(1.5)

        # 3. Export 모달 옵션 정리: 파일/이미지 없음 선택 (용량/속도 최적화)
        if _click_first_visible(driver, [
            "//*[contains(@role,'dialog')]//*[contains(text(),'모든 항목') or contains(text(),'Everything')]",
        ], timeout=3):
            time.sleep(0.5)
            _click_first_visible(driver, [
                "//*[@role='menuitem' or @role='option'][contains(., '파일 또는 이미지 없음') or contains(., 'No files or images')]",
                "//*[self::div or self::span][contains(text(), '파일 또는 이미지 없음') or contains(text(), 'No files or images')]",
            ], timeout=4)
            time.sleep(0.5)

        # 4. 현재 보기 선택 (필터 뷰 사용 시 대폭 고속화)
        if _click_first_visible(driver, [
            "//*[contains(@role,'dialog')]//*[contains(text(),'기본 보기') or contains(text(),'Default view')]",
        ], timeout=3):
            time.sleep(0.5)
            _click_first_visible(driver, [
                "//*[@role='menuitem' or @role='option'][contains(., '현재 보기') or contains(., 'Current view')]",
                "//*[self::div or self::span][contains(text(), '현재 보기') or contains(text(), 'Current view')]",
            ], timeout=4)
            time.sleep(0.5)

        # 5. 하위 페이지 포함 토글 확인 (페이지 최하단 비고/업체담당자 추출용)
        if include_subpages:
            try:
                from selenium.webdriver.common.by import By
                switches = driver.find_elements(
                    By.XPATH,
                    "//*[contains(@role,'dialog')]//*[contains(., '하위 페이지') or contains(., 'Include subpages')]//input[@type='checkbox']",
                )
                for sw in switches:
                    if not sw.is_selected():
                        driver.execute_script("arguments[0].click();", sw)
                        time.sleep(0.4)
            except Exception:
                pass

        # 6. 모달 하단 파란색 '내보내기' / 'Export' 실행 버튼 클릭
        clicked_confirm = _click_first_visible(driver, [
            "//*[contains(@role,'dialog')]//*[@role='button' and (normalize-space(.)='내보내기' or normalize-space(.)='Export')]",
            "//*[contains(@role,'dialog')]//button[normalize-space(.)='내보내기' or normalize-space(.)='Export']",
        ], timeout=10)
        if not clicked_confirm:
            raise RuntimeError("노션 내보내기 확인 버튼을 찾지 못했습니다.")

        logger(f"[브라우저] 노션 내보내기 요청 완료 — .zip 다운로드 대기 중 (최대 {download_timeout}초)...")
        deadline = time.time() + download_timeout
        stable_path = None
        last_size = -1
        stable_ticks = 0

        while time.time() < deadline:
            zips = list(dl_dir.glob("*.zip"))
            partials = list(dl_dir.glob("*.crdownload")) + list(dl_dir.glob("*.tmp"))
            if zips and not partials:
                cand = max(zips, key=lambda p: p.stat().st_mtime)
                sz = cand.stat().st_size
                if sz > 0 and sz == last_size:
                    stable_ticks += 1
                    if stable_ticks >= 2:
                        stable_path = cand
                        break
                else:
                    last_size = sz
                    stable_ticks = 0
            time.sleep(1.5)

        if not stable_path:
            raise TimeoutError(f"{download_timeout}초 내에 노션 Export .zip 다운로드가 완료되지 않았습니다.")

        logger(f"[브라우저] 다운로드 완료: {stable_path.name} ({stable_path.stat().st_size:,} bytes)")
        return stable_path
    finally:
        try:
            driver.quit()
        except Exception:
            pass


def _make_logger():
    DEFAULT_LOG_DIR.mkdir(parents=True, exist_ok=True)
    # 30일 이상 지난 오래된 로그 정리
    cutoff = time.time() - 30 * 86400
    for old_log in DEFAULT_LOG_DIR.glob("sync_*.log"):
        try:
            if old_log.stat().st_mtime < cutoff:
                old_log.unlink()
        except Exception:
            pass

    log_path = DEFAULT_LOG_DIR / f"sync_{today_kst().strftime('%Y%m%d')}.log"

    def _log(msg):
        ts = now_kst().strftime("%Y-%m-%d %H:%M:%S")
        line = f"[{ts}] {msg}"
        try:
            print(line)
        except Exception:
            pass
        try:
            with log_path.open("a", encoding="utf-8") as f:
                f.write(line + "\n")
        except Exception:
            pass

    return _log, log_path


def main(argv=None):
    _load_env()
    parser = argparse.ArgumentParser(description="노션 구매 DB -> 구글 시트 자동 동기화")
    parser.add_argument("--login", action="store_true", help="최초 1회 노션 로그인용 브라우저 창 실행")
    parser.add_argument("--source", default="", help="이미 내려받은 노션 Export .zip 또는 폴더 경로 (지정 시 브라우저 생략)")
    parser.add_argument("--notion-url", default="", help="노션 DB URL (.env NOTION_DB_URL 덮어쓰기)")
    parser.add_argument("--gsheets-url", default="", help="구글 시트 Apps Script URL (.env GSHEETS_URL 덮어쓰기)")
    parser.add_argument("--days", type=int, default=int(os.getenv("NOTION_SYNC_DAYS", "90") or "90"), help="최근 N일 내 활동 건만 동기화 (0=전체)")
    parser.add_argument("--existing-only", action="store_true", help="기존 구글 시트에 이미 있는 구매요구번호만 업데이트")
    parser.add_argument("--show-browser", action="store_true", help="브라우저 창을 보이게 실행 (디버깅용)")
    parser.add_argument("--no-subpages", action="store_true", help="하위 페이지(.md 본문 비고) 제외하고 CSV만 내보내기")
    parser.add_argument("--dry-run", action="store_true", help="구글 시트에 반영하지 않고 파싱·비교 결과만 출력")
    args = parser.parse_args(argv)

    logger, log_path = _make_logger()
    notion_url = args.notion_url or os.getenv("NOTION_DB_URL", "").strip()
    gsheets_url = (
        args.gsheets_url
        or os.getenv("GSHEETS_URL", "").strip()
        or os.getenv("GOOGLE_SHEETS_URL", "").strip()
        or os.getenv("APPS_SCRIPT_URL", "").strip()
    )
    existing_only = args.existing_only or (os.getenv("NOTION_SYNC_MODE", "").strip().lower() == "existing_only")

    if args.login:
        run_interactive_login(notion_url=notion_url, logger=logger)
        return 0

    try:
        logger("=== 노션 -> 구글 시트 동기화 시작 ===")
        downloaded_zip = None
        if args.source:
            source_path = pathlib.Path(args.source)
        else:
            downloaded_zip = export_notion_via_browser(
                notion_url=notion_url,
                headless=not args.show_browser,
                include_subpages=not args.no_subpages,
                logger=logger,
            )
            source_path = downloaded_zip

        records = parse_notion_export(source_path, lookback_days=args.days)
        logger(f"[파싱] 노션 유효 구매건 {len(records)}건 추출 완료 (최근 {args.days}일 기준, 0=전체)")

        if args.dry_run and not gsheets_url:
            logger("[DRY-RUN] GSHEETS_URL 미설정 상태라 노션 파싱 샘플 5건만 출력합니다:")
            for r in records[-5:]:
                logger(
                    f"  - {r['구매요구번호']} | 계약번호:{r['계약번호']} | 계약금액:{r['계약금액']} | "
                    f"해외:{r['계약금액(해외)']} | 발주요청일:{r['발주요청일']} | 계약기한:{r['계약기한']} | "
                    f"업체담당자:{r['업체담당자정보'][:40]}"
                )
            return 0

        res = sync_to_gsheets(
            gsheets_url=gsheets_url,
            notion_records=records,
            update_existing_only=existing_only,
            dry_run=args.dry_run,
            logger=logger,
        )
        logger(
            f"✅ 동기화 완료 | 업데이트 {res['updated']}건 / 신규 {res['inserted']}건 / "
            f"스킵 {res['skipped']}건 / 실패 {res['failed']}건 (로그: {log_path})"
        )
        if downloaded_zip and downloaded_zip.exists():
            shutil.rmtree(DEFAULT_TMP_DL_DIR, ignore_errors=True)
        return 0 if res["failed"] == 0 else 1
    except Exception as e:
        logger(f"🚨 노션 동기화 오류: {e}")
        return 1


if __name__ == "__main__":
    sys.exit(main())
