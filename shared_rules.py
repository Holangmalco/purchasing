"""웹 앱(1_구매추출기.py)과 로컬 스크래퍼(scraper.py)가 공통으로 사용하는 핵심 업무 규칙 모듈."""

import calendar
import datetime
import difflib
import json
import os
import re
import unicodedata

KST = datetime.timezone(datetime.timedelta(hours=9))

DEFAULT_SPECIAL_PROJECTS = {
    "박재우": {"kw": ["지역혁신중심", "RISE", "라이즈"], "suffix": "(RISE사업단)"},
    "김재호": {"kw": ["사물인터넷"], "suffix": "(사물인터넷혁신융합대학사업단)"},
    "송오영": {"kw": ["SW중심대학"], "suffix": "(SW중심대학사업단)"},
    "이기학": {"kw": ["G-LAMP", "GLAMP", "대학기초연구소"], "suffix": "(G-LAMP사업단)"},
}

SAFETY_CENTER_STAFF = {
    "김수동 선생님": {
        "pi_name": "김수동 선생님",
        "pi_dept": "대학안전관리센터",
        "pi_phone": "02-3408-4081",
        "pi_email": "sudong_kim@sejong.ac.kr",
        "pi_formatted": "김수동 선생님 / 02-3408-4081 / sudong_kim@sejong.ac.kr",
    },
    "김영세 선생님": {
        "pi_name": "김영세 선생님",
        "pi_dept": "대학안전관리센터",
        "pi_phone": "02-3408-3564",
        "pi_email": "ysekim@sejong.ac.kr",
        "pi_formatted": "김영세 선생님 / 02-3408-3564 / ysekim@sejong.ac.kr",
    },
}
SAFETY_CENTER_STAFF_NAMES = list(SAFETY_CENTER_STAFF.keys())
SAFETY_CENTER_INFO = SAFETY_CENTER_STAFF["김수동 선생님"]


def get_project_root():
    return os.path.dirname(os.path.abspath(__file__))


def load_shared_app_config(default_config=None):
    cfg = dict(default_config or {})
    cfg_path = os.path.join(get_project_root(), "app_config.json")
    if os.path.exists(cfg_path):
        try:
            with open(cfg_path, "r", encoding="utf-8") as f:
                data = json.load(f)
            if isinstance(data, dict):
                cfg.update(data)
        except Exception:
            pass
    return cfg


def now_kst():
    return datetime.datetime.now(KST)


def today_kst():
    return datetime.datetime.now(KST).date()


def parse_krw_amount(val):
    """소수점(.0/.00)이 섞인 금액 문자열이 10배로 부풀려지지 않도록 정제 후 정수 반환."""
    try:
        s = str(val or "").strip()
        if not s:
            return 0
        s_no_dec = re.sub(r'\.\d{1,2}(?=\s*원?\s*$)', '', s)
        digits = re.sub(r'[^\d]', '', s_no_dec)
        return int(digits) if digits else 0
    except Exception:
        return 0


def sanitize_win_name(name_str):
    """윈도우 폴더/파일명 금지 문자 제거 및 공백 정돈."""
    cleaned = re.sub(r'[\\/*?:"<>|\r\n\t]', ' ', str(name_str or '')).strip()
    return re.sub(r'\s+', ' ', cleaned)


def extract_req_no(text):
    """rERP 본문에서 구매요구번호(10~14자리)를 추출합니다."""
    if not text:
        return ""
    clean_text = ' '.join(str(text).split())
    m = (
        re.search(r'구매요구번호\s*\*?\s*[:\s]*\s*(\d{10,14})', clean_text)
        or re.search(r'구매요구번호[^\d\n]{0,15}(\d{10,14})', str(text))
    )
    return m.group(1).strip() if m else ""


def is_safety_center_case(*texts):
    """과제담당자 또는 관리기관이 대학안전관리센터인 건인지 판별합니다."""
    combined = " ".join([str(t or "") for t in texts])
    if not combined.strip():
        return False
    clean = re.sub(r'\s+', '', combined)
    if "대학안전관리센터" in clean or "대학안전관리" in clean:
        return True
    if ("과제담당자" in clean or "관리기관" in clean) and (
        "안전관리" in clean or "김수동" in clean or "김영세" in clean
    ):
        return True
    return False


def is_safety_center_staff_name(name):
    """대학안전관리센터 등록 담당자명(김수동 선생님/김영세 선생님)인지 판별합니다."""
    s = str(name or "").strip()
    if not s:
        return False
    if s in SAFETY_CENTER_STAFF:
        return True
    return any(k.replace(" 선생님", "") in s for k in SAFETY_CENTER_STAFF)


def get_safety_center_staff(selected_name=None, *texts):
    """선택된 대학안전관리센터 담당자 정보를 반환합니다.

    selected_name이 지정되지 않은 경우, 텍스트 내 '김영세'/'ysekim'/'3564' 언급이 있으면
    김영세 선생님을 자동 선택하고, 그 외에는 기본값(김수동 선생님)을 반환합니다.
    """
    sel = str(selected_name or "").strip()
    if sel:
        if sel in SAFETY_CENTER_STAFF:
            return dict(SAFETY_CENTER_STAFF[sel])
        for k, info in SAFETY_CENTER_STAFF.items():
            short_nm = k.replace(" 선생님", "")
            if short_nm in sel or info["pi_email"].lower() in sel.lower():
                return dict(info)

    combined = " ".join([str(t or "") for t in texts]).lower()
    if combined:
        if "김영세" in combined or "ysekim" in combined or "3408-3564" in combined or "34083564" in combined:
            return dict(SAFETY_CENTER_STAFF["김영세 선생님"])
        if "김수동" in combined or "sudong_kim" in combined or "3408-4081" in combined or "34084081" in combined:
            return dict(SAFETY_CENTER_STAFF["김수동 선생님"])

    return dict(SAFETY_CENTER_INFO)


def extract_special_project_context(raw_text):
    """과제성격 구간을 우선 추출해 특수 사업단 판별 오탐을 방지합니다."""
    clean_text = str(raw_text or "").replace(" ", "")
    m = re.search(r'과제성격(.*?)(연구책임자정보|연차연구기간)', clean_text, flags=re.DOTALL)
    return m.group(1) if m else clean_text


def check_special_project_affiliation(pi_name, pi_dept, context_text="", special_projects=None):
    """특수 사업단 소속 교수님의 학과 뒤에 (사업단명)을 자동 부착합니다."""
    if not pi_name or not pi_dept:
        return pi_dept

    spec_map = special_projects if isinstance(special_projects, dict) else DEFAULT_SPECIAL_PROJECTS
    cfg_rule = spec_map.get(pi_name.strip())
    if cfg_rule:
        suffix = cfg_rule.get("suffix", "")
        if suffix and suffix not in pi_dept:
            kws = cfg_rule.get("kw", [])
            clean_ctx = str(context_text).upper().replace(" ", "")
            if any(str(kw).upper() in clean_ctx for kw in kws):
                return f"{pi_dept}{suffix}"
    return pi_dept


def build_recommended_folder_name(dept, pi_name, vendor_name, req_no="", date_obj=None, date_str=None):
    """추천 폴더명 생성: (YYYY.MM.DD) 학과 성명 - 업체명 (구매요구번호)."""
    if date_str:
        d_str = str(date_str).strip()
    else:
        dt = date_obj or now_kst()
        d_str = dt.strftime('%Y.%m.%d')

    c_dept = sanitize_win_name(dept)
    c_pi = sanitize_win_name(pi_name)
    c_ven = sanitize_win_name(vendor_name) or "업체미상"
    c_req = sanitize_win_name(req_no)
    if c_req in ["확인요망", "미검출", "없음"]:
        c_req = ""

    if c_dept and c_pi:
        if c_dept == c_pi:
            left_part = c_pi
        else:
            left_part = f"{c_dept} {c_pi}".strip()
    else:
        left_part = f"{c_dept} {c_pi}".strip()

    if left_part:
        base_folder = f"({d_str}) {left_part} - {c_ven}"
    else:
        base_folder = f"({d_str}) {c_ven}"

    if c_req:
        return f"{base_folder} ({c_req})"
    return base_folder


def get_accurate_total(text, keyword=""):
    """rERP 텍스트에서 날짜/규격 숫자를 걸러내고 정확한 금액 최대값을 추출합니다."""
    search_area = str(text or "")
    if keyword:
        search_area = search_area.split(keyword)[-1]
    search_area = re.sub(r'\b\d+(?:-\d+)+\b', '', search_area)
    search_area = re.sub(r'\b\d[\d,]*\s*(mm|cm|m|kg|g|mg|ml|l|v|hz|w|ea|u|%)\b', '', search_area, flags=re.IGNORECASE)
    search_area = re.sub(r'\b[a-zA-Z]+\d+|\d+[a-zA-Z]+\b', '', search_area)
    all_numbers = re.findall(r'\b\d[\d,]*\b', search_area)

    clean_numbers = []
    for n in all_numbers:
        num_str = n.replace(',', '')
        val = parse_krw_amount(num_str)
        if num_str.startswith('0') and len(num_str) > 1:
            continue
        if len(num_str) >= 11:
            continue
        if len(num_str) == 8 and (num_str.startswith('19') or num_str.startswith('20')):
            month = parse_krw_amount(num_str[4:6])
            day = parse_krw_amount(num_str[6:8])
            if 1 <= month <= 12 and 1 <= day <= 31:
                continue
        if val >= 1000 or val == 0:
            clean_numbers.append(val)
    return max(clean_numbers) if clean_numbers else 0


def resolve_request_total_amount(raw_req, raw_fin="", item_list=None):
    """구매요청 화면 표시 및 DB 저장에 공통 적용되는 총액 추출 (합계액 -> 총액 -> 품목합산)."""
    t_amt = get_accurate_total(raw_req, "합계액")
    if t_amt == 0 and raw_fin:
        t_amt = get_accurate_total(raw_fin, "총액")
    if t_amt == 0 and item_list:
        t_amt = sum(parse_krw_amount(itm.get('price', 0)) for itm in item_list)
    return t_amt


def my_business_prefix():
    """자사(세종대학교 산학협력단) 사업자등록번호 접두사 반환."""
    return os.getenv("MY_BUSINESS_NUMBER_PREFIX", "216-82-")


def normalize_business_number(value):
    """사업자등록번호 숫자 10자리를 000-00-00000 형식으로 정규화합니다."""
    digits = re.sub(r"\D", "", str(value or ""))
    return f"{digits[:3]}-{digits[3:5]}-{digits[5:]}" if len(digits) == 10 else digits


def is_valid_business_number(value):
    """국세청 가중치 체크섬 알고리즘으로 10자리 사업자등록번호 유효성을 검증합니다."""
    digits = re.sub(r"\D", "", str(value or ""))
    if len(digits) != 10 or len(set(digits)) == 1:
        return False
    weights = (1, 3, 7, 1, 3, 7, 1, 3, 5)
    total = sum(int(digits[i]) * weights[i] for i in range(9))
    total += (int(digits[8]) * 5) // 10
    return (10 - (total % 10)) % 10 == int(digits[9])


def repair_business_number_ocr(raw_val, own_prefix=""):
    """OCR 오인식 문자(O->0, l->1, B->8 등) 및 1자리 노이즈를 교정해 유효한 사업자등록번호를 복원합니다."""
    raw_str = str(raw_val or "").strip()
    if not raw_str:
        return ""

    own_p = re.sub(r"\D", "", own_prefix or my_business_prefix())

    trans_table = str.maketrans({
        "O": "0", "o": "0", "D": "0", "Q": "0",
        "I": "1", "l": "1", "i": "1", "|": "1",
        "Z": "2",
        "S": "5", "s": "5",
        "b": "6",
        "B": "8",
    })
    cleaned = raw_str.translate(trans_table)
    digits = re.sub(r"\D", "", cleaned)

    if len(digits) == 11:
        if is_valid_business_number(digits[1:]) and not (own_p and digits[1:].startswith(own_p)):
            return normalize_business_number(digits[1:])
        if is_valid_business_number(digits[:-1]) and not (own_p and digits[:-1].startswith(own_p)):
            return normalize_business_number(digits[:-1])

    if len(digits) != 10 or len(set(digits)) == 1:
        return ""

    if own_p and digits.startswith(own_p):
        return normalize_business_number(digits)

    norm = normalize_business_number(digits)
    if is_valid_business_number(norm):
        return norm

    # 순수 숫자로만 들어온 번호는 임의로 타 번호로 왜곡하지 않고, 영문/기호 혼동이 있었을 때만 1자리 보정
    if not re.search(r"[A-Za-z|]", raw_str):
        return norm

    confusable_map = {
        "0": ["8", "6", "9"],
        "1": ["7"],
        "2": ["7", "3"],
        "3": ["8", "2"],
        "5": ["6"],
        "6": ["5", "8", "0"],
        "7": ["1"],
        "8": ["0", "3", "6"],
        "9": ["0"],
    }
    digits_list = list(digits)
    for idx in reversed(range(10)):
        char = digits_list[idx]
        for alt in confusable_map.get(char, []):
            cand = list(digits_list)
            cand[idx] = alt
            cand_str = "".join(cand)
            if own_p and cand_str.startswith(own_p):
                continue
            cand_norm = normalize_business_number(cand_str)
            if is_valid_business_number(cand_norm):
                return cand_norm

    return norm


def classify_sejong_iacf_recipient(recipient_text):
    """견적서 수신자가 세종대학교 산학협력단인지 3단계('pass' | 'typo' | 'reject')로 판별합니다.

    - 'pass': 국문 '세종대학교 산학협력단(산단)' 또는 영문 IACF 정상 표기
    - 'typo': '세종대학교 산학렵혁단'처럼 산학협력단 의도가 명확하나 1~2글자 단순 오기/자음 뒤바뀜
    - 'reject': 본교 단독('세종대학교'/'Sejong University'), 타 기관, 미기재 등 명확한 반려 대상
    """
    raw = str(recipient_text or "").strip()
    if not raw:
        return "reject"

    # 1. 국문 정상 표기 검증
    r_clean = re.sub(r"\s+", "", raw)
    if "세종대" in r_clean and ("산학협력단" in r_clean or "산단" in r_clean):
        return "pass"

    # 2. 영문 IACF / Industry-Academic(Academy/Academia/University) Cooperation Foundation 정상 검증
    t = raw.lower()
    has_en_iacf = bool(
        re.search(r"industry[- ]?(?:academic|academia|academy|university)[\s\n]+cooperation(?:[\s\n]+foundation)?", t)
        or re.search(r"industry[- ]?(?:academic|academia|academy|university)[\s\n]+foundation", t)
        or re.search(r"\b(?:sju[-_ ]?)?iacf\b", t)
        or (re.search(r"cooperation[\s\n]+foundation", t) and ("sejong" in t or "sju" in t))
    )
    if has_en_iacf:
        return "pass"

    # 3. 국문 단순 오기(오타) 판별 (예: '세종대학교 산학렵혁단', '세종대 산학협럭단', '세종대확교 산학협력단')
    # 본교 단독('세종대학교')이나 타 대학('서울대학교 산학협력단')은 절대 typo가 아닌 reject 유지!
    has_sejong_ko = (
        "세종" in r_clean
        or any(
            difflib.SequenceMatcher(None, unicodedata.normalize("NFD", "세종대"), unicodedata.normalize("NFD", r_clean[i:i+3])).ratio() >= 0.78
            for i in range(max(0, len(r_clean) - 2))
        )
    )
    if has_sejong_ko:
        target_jamo = unicodedata.normalize("NFD", "산학협력단")
        ko_only = re.sub(r"[^가-힣]", "", r_clean)
        for win in (4, 5, 6):
            for i in range(max(0, len(ko_only) - win + 1)):
                seg = ko_only[i:i + win]
                # 반드시 '산' 또는 '단'을 포함하고 자모 유사도가 높아야 단순 오기로 인정
                if ("산" in seg or "단" in seg) and seg not in ("세종대학교", "세종대학", "대학교"):
                    ratio = difflib.SequenceMatcher(None, target_jamo, unicodedata.normalize("NFD", seg)).ratio()
                    if ratio >= 0.72:
                        return "typo"

    # 4. 영문 단순 오기 판별 (예: 'Sejong Univ. Indsutry-Academy Coperation Foundation')
    words = re.findall(r"[a-z]+", t)
    has_sejong_en = any(
        w == "sejong" or w == "sju" or (len(w) >= 5 and difflib.SequenceMatcher(None, "sejong", w).ratio() >= 0.75)
        for w in words
    )
    if has_sejong_en:
        has_coop = any(len(w) >= 7 and difflib.SequenceMatcher(None, "cooperation", w).ratio() >= 0.75 for w in words)
        has_found = any(len(w) >= 7 and difflib.SequenceMatcher(None, "foundation", w).ratio() >= 0.75 for w in words)
        has_ind = any(len(w) >= 6 and difflib.SequenceMatcher(None, "industry", w).ratio() >= 0.75 for w in words)
        if (has_coop and has_found) or (has_ind and (has_coop or has_found)):
            return "typo"

    return "reject"


def is_sejong_iacf_recipient(recipient_text):
    """견적서 수신자가 세종대학교 산학협력단(국문·영문 IACF 변형 포함) 정상 표기인지 판별합니다.

    본교(세종대학교 / Sejong University) 단독 표기는 독립 법인이므로 False를 반환합니다.
    """
    return classify_sejong_iacf_recipient(recipient_text) == "pass"


def parse_gemini_api_keys(*raw_values):
    """단일 키 또는 쉼표/줄바꿈 구분 다중 키 문자열에서 중복 없는 API 키 리스트를 추출합니다."""
    keys = []
    seen = set()
    for val in raw_values:
        if not val:
            continue
        if isinstance(val, (list, tuple)):
            parts = val
        else:
            parts = re.split(r"[,\r\n]+", str(val))
        for item in parts:
            k = str(item or "").strip().strip('"').strip("'")
            if k and k not in seen:
                seen.add(k)
                keys.append(k)
    return keys


SPLIT_PROCUREMENT_LIMIT_KRW = 22_000_000
SPLIT_PROCUREMENT_WINDOW_DAYS = 31
SPLIT_PROCUREMENT_ALERT_WINDOW_DAYS = 62

_PLACEHOLDER_VALUES = {"미검출", "없음", "확인불가", "확인 불가", "n/a", "none", "null", "-"}
_LEGAL_ENTITY_TOKENS = {
    "주", "유", "사", "자", "재", "합", "복",
    "합자", "합명", "주식회사", "유한회사", "유한책임회사",
    "사단법인", "재단법인", "농업회사법인", "영농조합법인",
    "co", "ltd", "coltd", "inc", "corp", "corporation", "llc",
}
_MONTH_ABBR_MAP = {
    "jan": 1, "feb": 2, "mar": 3, "apr": 4, "may": 5, "jun": 6,
    "jul": 7, "aug": 8, "sep": 9, "oct": 10, "nov": 11, "dec": 12,
}


def _is_placeholder_text(val):
    s = str(val or "").strip()
    if not s:
        return True
    low = s.lower()
    if low in _PLACEHOLDER_VALUES:
        return True
    if "확인 불가" in s or "확인불가" in s:
        return True
    return False


def normalize_req_no(val):
    """시트 숫자형(예: '202611170002.0'), 공백, 하이픈 등을 정제한 구매요구번호 문자열을 반환합니다."""
    s = str(val or "").strip()
    if _is_placeholder_text(s):
        return ""
    s = re.sub(r"\.0+$", "", s)
    compact = re.sub(r"[\s\-]", "", s)
    if re.fullmatch(r"\d{10,14}", compact):
        return compact
    return s


def normalize_project_no(val):
    """과제번호(예: '2026-0123-01 (RISE)')에서 비교용 정규화 키를 추출합니다."""
    s = str(val or "").strip()
    if _is_placeholder_text(s):
        return ""
    m = re.search(r"(?<!\d)(\d{4})[\-_](\d{4})[\-_](\d{2})(?!\d)", s)
    if m:
        return f"{m.group(1)}{m.group(2)}{m.group(3)}"
    return re.sub(r"[\s\-_]", "", s).upper()


def extract_date_from_req_no(req_no):
    """구매요구번호 앞 8자리(YYYYMMDD)에서 날짜를 추출합니다."""
    norm = normalize_req_no(req_no)
    if len(norm) >= 8 and norm[:8].isdigit():
        y, mo, d = int(norm[:4]), int(norm[4:6]), int(norm[6:8])
        if 2000 <= y <= 2100:
            try:
                return datetime.date(y, mo, d)
            except ValueError:
                return None
    return None


def parse_record_kst_date(val, req_no=""):
    """다양한 시트/DB 날짜 형식(ISO UTC, YYYY-MM-DD, 한글, JS Date, 시리얼번호)을 KST date로 변환합니다.

    날짜 필드가 비어 있거나 파싱할 수 없으면 구매요구번호 앞 8자리(YYYYMMDD)로 폴백합니다.
    """
    if isinstance(val, datetime.datetime):
        if val.tzinfo is not None:
            return val.astimezone(KST).date()
        return val.date()
    if isinstance(val, datetime.date):
        return val

    # 구글 시트/엑셀 직렬 날짜 숫자(예: 46336) 지원
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        if 35000 <= val <= 70000:
            return datetime.date(1899, 12, 30) + datetime.timedelta(days=int(val))

    s = str(val or "").strip()
    if s:
        # 문자열로 넘어온 시트 직렬 날짜 숫자
        if re.fullmatch(r"\d{5}(?:\.\d+)?", s):
            num = float(s)
            if 35000 <= num <= 70000:
                return datetime.date(1899, 12, 30) + datetime.timedelta(days=int(num))

        # 1. ISO 8601 타임존 포함 (예: 2026-11-10T15:30:00.000Z, +09:00)
        if re.search(r"(?:Z|[+-]\d{2}:?\d{2})$", s):
            try:
                iso_s = re.sub(r"Z$", "+00:00", s)
                dt = datetime.datetime.fromisoformat(iso_s)
                if dt.tzinfo is None:
                    dt = dt.replace(tzinfo=datetime.timezone.utc)
                return dt.astimezone(KST).date()
            except Exception:
                pass

        # 2. YYYY-MM-DD / YYYY. M. D / YYYY/MM/DD / YYYY년 M월 D일
        m_ymd = re.search(r"(\d{4})\s*[-./년]\s*(\d{1,2})\s*[-./월]\s*(\d{1,2})", s)
        if m_ymd:
            try:
                return datetime.date(int(m_ymd.group(1)), int(m_ymd.group(2)), int(m_ymd.group(3)))
            except ValueError:
                pass

        # 3. JS Date.toString() (예: Tue Nov 10 2026 10:23:45 GMT+0900)
        m_js = re.search(r"\b([A-Za-z]{3})\s+(\d{1,2})\s+(\d{4})\b", s)
        if m_js:
            mo = _MONTH_ABBR_MAP.get(m_js.group(1).lower())
            if mo:
                try:
                    return datetime.date(int(m_js.group(3)), mo, int(m_js.group(2)))
                except ValueError:
                    pass

        # 4. 영미권 슬래시 MM/DD/YYYY
        m_us = re.search(r"(?<!\d)(\d{1,2})/(\d{1,2})/(\d{4})(?!\d)", s)
        if m_us:
            try:
                return datetime.date(int(m_us.group(3)), int(m_us.group(1)), int(m_us.group(2)))
            except ValueError:
                pass

        # 5. 숫자 8자리 YYYYMMDD
        m_compact = re.match(r"^(20\d{2})(\d{2})(\d{2})(?:\D|$|\d{6}$)", s)
        if m_compact:
            try:
                return datetime.date(int(m_compact.group(1)), int(m_compact.group(2)), int(m_compact.group(3)))
            except ValueError:
                pass

    if req_no:
        return extract_date_from_req_no(req_no)
    return None


def _strip_legal_markers(text):
    """법인격 기호((주), 주), ㈜, 주식회사, Co., Ltd. 등)를 안전하게 제거합니다."""
    s = str(text or "").strip()
    if not s:
        return ""
    s = re.sub(r"[\(\[]\s*(?:주|유|사|자|재|합|복|주식회사|유한회사)\s*[\)\]]", " ", s)
    s = re.sub(r"[㈜㈲]", " ", s)
    s = re.sub(r"^(?:주|유)\s*[\)\]]\s*", "", s)
    s = re.sub(r"\s*[\(\[]\s*(?:주|유)$", "", s)
    s = re.sub(r"\bco\.?\s*,?\s*ltd\.?\b", " ", s, flags=re.IGNORECASE)
    s = re.sub(r"\b(?:corp(?:oration)?|inc|ltd|llc)\.?\b", " ", s, flags=re.IGNORECASE)
    for kw in ("유한책임회사", "농업회사법인", "영농조합법인", "주식회사", "유한회사", "합자회사", "합명회사", "사단법인", "재단법인"):
        s = s.replace(kw, " ")
    return s.strip()


def clean_vendor_name(name_str):
    """괄호 표기와 법인격 명칭을 제거한 기본 상호 문자열을 반환합니다."""
    s = _strip_legal_markers(name_str)
    s = re.sub(r"\(.*?\)|\[.*?\]", "", s)
    s = re.sub(r"[^\w가-힣]", "", s).lower()
    return s.strip()


def normalize_vendor_keep_parens(name_str):
    """법인격만 제거하고 괄호 안 상호(예: '최지운(아이맥스)')는 유지한 정규화 문자열을 반환합니다."""
    s = _strip_legal_markers(name_str)
    s = re.sub(r"[^\w가-힣]", "", s).lower()
    return s.strip()


def vendor_name_variants(name_str):
    """'JSC(제이에스씨)', '주)베라정보기술', 'ABC Co., Ltd.' 등에서 비교 후보 상호 집합을 추출합니다."""
    raw = str(name_str or "").strip()
    if _is_placeholder_text(raw):
        return set()
    variants = set()

    base = clean_vendor_name(raw)
    if len(base) >= 2 and base not in _LEGAL_ENTITY_TOKENS:
        variants.add(base)

    for inner in re.findall(r"[\(\[]([^\)\]]+)[\)\]]", raw):
        inner_clean = clean_vendor_name(inner)
        if len(inner_clean) >= 2 and inner_clean not in _LEGAL_ENTITY_TOKENS:
            if not re.match(r"^(?:대표|담당|지점|본사)", inner.strip()):
                variants.add(inner_clean)

    merged = normalize_vendor_keep_parens(raw)
    if len(merged) >= 2 and merged not in _LEGAL_ENTITY_TOKENS:
        variants.add(merged)

    return variants


def _clean_biz_digits(val):
    repaired = repair_business_number_ocr(val)
    digits = re.sub(r"[^\d]", "", repaired or str(val or ""))
    return digits if len(digits) == 10 else ""


def is_same_vendor_record(curr_name, curr_biz, rec_name, rec_biz):
    """사업자번호 우선, 미기재/변형 시 상호 변형·안전 포함 매칭으로 동일 업체 여부를 판정합니다."""
    c_biz = _clean_biz_digits(curr_biz)
    r_biz = _clean_biz_digits(rec_biz)

    if c_biz and r_biz and c_biz == r_biz:
        return True

    c_vars = vendor_name_variants(curr_name)
    r_vars = vendor_name_variants(rec_name)
    if not c_vars or not r_vars:
        return False

    # 1. 정규화 상호 변형 완전 일치 (사업자번호 OCR 오기 방어 포함)
    if c_vars & r_vars:
        return True

    # 양쪽 모두 국세청 체크섬이 유효한 서로 다른 사업자번호라면 부분 포함 오탐 차단
    if c_biz and r_biz and c_biz != r_biz:
        if is_valid_business_number(c_biz) and is_valid_business_number(r_biz):
            return False

    # 2. 지사/상사/코리아 등 접미 변형을 포착하는 안전 부분 포함 매칭 (2글자 오탐 방지)
    for vt in c_vars:
        for rt in r_vars:
            if len(vt) >= 3 and len(rt) >= 3 and (vt in rt or rt in vt):
                shorter = min(len(vt), len(rt))
                longer = max(len(vt), len(rt))
                if shorter >= 4 or (shorter / longer) >= 0.6:
                    return True
    return False


def _first_non_empty(mapping, keys):
    for k in keys:
        v = mapping.get(k)
        if v is not None and str(v).strip() != "":
            return v
    return ""


def _parse_raw_data_obj(raw_field, raw_obj=None):
    if isinstance(raw_obj, dict) and raw_obj:
        return raw_obj
    if isinstance(raw_field, dict):
        return raw_field
    if isinstance(raw_field, str) and raw_field.strip():
        try:
            parsed = json.loads(raw_field)
            if isinstance(parsed, dict):
                return parsed
        except Exception:
            return {}
    return {}


def normalize_db_record(row, raw_obj=None):
    """구글 시트 행과 로컬 캐시 meta를 통일 스키마로 정규화하고 Raw_data에서 누락 필드를 보완합니다."""
    meta = {}
    for k, v in (row or {}).items():
        clean_k = str(k).strip()
        if clean_k not in meta or (meta[clean_k] in (None, "") and v not in (None, "")):
            meta[clean_k] = v

    raw = _parse_raw_data_obj(meta.get("Raw_data"), raw_obj)
    ai_res = raw.get("ai_res") if isinstance(raw.get("ai_res"), dict) else {}
    req_input = str(raw.get("req_input") or "")
    fin_input = str(raw.get("fin_input") or "")
    item_list = raw.get("item_list") if isinstance(raw.get("item_list"), list) else []

    # 1. 구매요구번호
    req_val = _first_non_empty(meta, ("구매요구번호", "구매요구 번호", "구매요청번호", "요구번호"))
    norm_req = normalize_req_no(req_val)
    if not norm_req and req_input:
        norm_req = normalize_req_no(extract_req_no(req_input))
    if norm_req:
        meta["구매요구번호"] = norm_req
    elif req_val:
        meta["구매요구번호"] = str(req_val).strip()

    # 2. 과제번호
    pno_val = str(_first_non_empty(meta, ("과제번호", "과제 번호", "과제코드"))).strip()
    if _is_placeholder_text(pno_val) and req_input:
        m_pno = re.search(r"(\d{4}-\d{4}-\d{2})", req_input)
        if m_pno:
            pno_val = m_pno.group(1)
    if pno_val:
        meta["과제번호"] = pno_val

    # 3. 업체명
    ven_val = str(_first_non_empty(meta, ("업체명", "업체 명", "협력사명", "상호", "상호명", "협력사", "공급자"))).strip()
    if _is_placeholder_text(ven_val) and ai_res:
        ven_val = str(ai_res.get("사업자등록증_상호명") or ai_res.get("업체명") or "").strip()
    if ven_val:
        meta["업체명"] = ven_val

    # 4. 사업자번호
    biz_val = str(_first_non_empty(meta, ("사업자번호", "사업자 번호", "사업자등록번호", "사업자등록증_등록번호"))).strip()
    if _is_placeholder_text(biz_val) and ai_res:
        biz_val = str(ai_res.get("사업자등록증_등록번호") or ai_res.get("사업자번호") or "").strip()
    if biz_val:
        meta["사업자번호"] = biz_val

    # 5. 구매요청액 / 계약금액
    amt_raw = _first_non_empty(meta, ("구매요청액", "구매요청 금액", "요청금액", "총금액", "금액"))
    amt_int = parse_krw_amount(amt_raw)
    if amt_int == 0 and raw:
        amt_int = resolve_request_total_amount(req_input, fin_input, item_list)
        if amt_int == 0 and ai_res:
            amt_int = parse_krw_amount(ai_res.get("총금액", 0))
    contract_amt_raw = _first_non_empty(meta, ("계약금액", "확정계약금액"))
    contract_amt_int = parse_krw_amount(contract_amt_raw)
    if contract_amt_int > 0:
        meta["계약금액"] = f"{contract_amt_int:,}원"
    if amt_raw not in (None, "") and parse_krw_amount(amt_raw) > 0:
        meta["구매요청액"] = str(amt_raw).strip()
    elif amt_int > 0:
        meta["구매요청액"] = f"{amt_int:,}원"
    elif contract_amt_int > 0:
        meta["구매요청액"] = f"{contract_amt_int:,}원"

    # 6. 요청분석일자
    date_val = _first_non_empty(
        meta,
        ("요청분석일자", "요청분석일시", "분석일자", "분석일시", "등록일자", "등록일", "저장일자", "저장일시", "작성일자", "Timestamp", "timestamp"),
    )
    if date_val not in (None, ""):
        meta["요청분석일자"] = date_val

    # 7. 업체담당자정보 / 비고사항 키 호환
    vendor_mgr = _first_non_empty(meta, ("업체담당자정보", "업체담당자 정보"))
    if vendor_mgr:
        meta["업체담당자정보"] = vendor_mgr
        meta["업체담당자 정보"] = vendor_mgr

    remarks_val = _first_non_empty(meta, ("비고사항", "물품비고")) or raw.get("remarks", "") or ""
    if remarks_val:
        meta["비고사항"] = remarks_val
        meta["물품비고"] = remarks_val

    # 8. 노션 동기화 확장 필드 정규화 (계약번호, 계약금액(해외), 발주요청일, 계약기한, 결의완료일, 업무단계, 노션비고)
    cno_raw = _first_non_empty(meta, ("계약번호", "계약 번호"))
    if cno_raw not in (None, ""):
        cno_norm = normalize_req_no(cno_raw) or re.sub(r"\.0+$", "", str(cno_raw).strip())
        if cno_norm:
            meta["계약번호"] = cno_norm

    fx_amt_raw = str(_first_non_empty(meta, ("계약금액(해외)", "해외계약금액"))).strip()
    if fx_amt_raw and not _is_placeholder_text(fx_amt_raw):
        meta["계약금액(해외)"] = fx_amt_raw

    for d_key in ("발주요청일", "계약기한", "결의완료일"):
        d_raw = meta.get(d_key)
        if d_raw not in (None, ""):
            d_parsed = parse_record_kst_date(d_raw)
            meta[d_key] = d_parsed.strftime("%Y-%m-%d") if d_parsed else str(d_raw).strip()

    stage_val = str(_first_non_empty(meta, ("업무단계", "진행단계"))).strip()
    if stage_val:
        meta["업무단계"] = stage_val

    notion_note = str(_first_non_empty(meta, ("노션비고", "노션하단비고", "노션본문비고"))).strip()
    if notion_note:
        meta["노션비고"] = notion_note

    return meta


def merge_db_records(sheet_rows=None, local_cache_dict=None):
    """구글 시트 행 목록과 로컬 캐시를 구매요구번호별로 중복 없이 병합합니다.

    동일 구매요구번호가 시트에 여러 행 존재하면 최신 행을 우선 반영하되,
    기존 행이나 로컬 캐시에만 있는 사업자번호·요청분석일자 등은 유실되지 않도록 보완합니다.
    """
    merged_map = {}

    def _merge_into(req_key, normalized_row, prefer_new=True):
        if req_key not in merged_map:
            merged_map[req_key] = dict(normalized_row)
            merged_map[req_key]["구매요구번호"] = req_key
            return
        target = merged_map[req_key]
        for k, v in normalized_row.items():
            if v is None or str(v).strip() == "":
                continue
            cur = target.get(k)
            cur_empty = cur is None or str(cur).strip() == "" or _is_placeholder_text(cur)
            if cur_empty or (prefer_new and not _is_placeholder_text(v)):
                target[k] = v
        target["구매요구번호"] = req_key

    for row in (sheet_rows or []):
        if not isinstance(row, dict):
            continue
        norm = normalize_db_record(row)
        req_key = normalize_req_no(norm.get("구매요구번호", ""))
        if not req_key or req_key.upper().startswith("TEST"):
            continue
        _merge_into(req_key, norm, prefer_new=True)

    if isinstance(local_cache_dict, dict):
        for raw_key, entry in local_cache_dict.items():
            if not isinstance(entry, dict):
                continue
            meta_part = dict(entry.get("meta") or {})
            if not meta_part.get("구매요구번호"):
                meta_part["구매요구번호"] = raw_key
            norm = normalize_db_record(meta_part, entry.get("raw"))
            req_key = normalize_req_no(norm.get("구매요구번호", "")) or normalize_req_no(raw_key)
            if not req_key or req_key.upper().startswith("TEST"):
                continue
            # 시트 데이터를 우선하되, 시트에 누락된 필드만 로컬 캐시로 보완
            _merge_into(req_key, norm, prefer_new=False)

    return list(merged_map.values())


def evaluate_split_procurement_risk(
    records,
    project_no,
    vendor_name,
    vendor_biz,
    current_req_no,
    current_amt,
    today=None,
    limit_krw=SPLIT_PROCUREMENT_LIMIT_KRW,
    window_days=SPLIT_PROCUREMENT_WINDOW_DAYS,
    alert_window_days=SPLIT_PROCUREMENT_ALERT_WINDOW_DAYS,
):
    """요청분석일자(분석일) 기준으로 동일과제·동일업체 구매 이력을 2단계로 검증합니다.

    (임시저장 후 시차를 두고 상신되는 건을 놓치지 않도록 구매요구번호보다 요청분석일자를 최우선 사용하며,
    요청분석일자가 비어 있는 과거 행만 구매요구번호 날짜로 폴백합니다.)

    - 2개월 이내(`alert_window_days`, 기본 62일): `alert_matches`에 포함 -> 화면 경고 알람 대상
    - 1개월 이내(`window_days`, 기본 31일): `matches`·`warn_msgs`에 포함 -> 결재의견 표기 및 2,200만 원 초과 시 반려 대상
    """
    curr_req_str = normalize_req_no(current_req_no)
    curr_amt_int = parse_krw_amount(current_amt)
    ref_today = today or today_kst()
    anchor_date = ref_today
    eff_alert_days = max(int(alert_window_days), int(window_days))

    empty_res = {
        "anchor_date": anchor_date.strftime("%Y-%m-%d"),
        "matches": [],
        "extended_matches": [],
        "alert_matches": [],
        "past_total": 0,
        "past_total_2m": 0,
        "current_amt": curr_amt_int,
        "combined_total": 0,
        "combined_total_2m": 0,
        "is_over_limit": False,
        "is_over_limit_2m": False,
        "warn_msgs": [],
        "reject_reason": None,
    }
    clean_curr_pno = normalize_project_no(project_no)
    if not clean_curr_pno:
        return empty_res

    clean_curr_biz = _clean_biz_digits(vendor_biz)
    curr_ven_variants = vendor_name_variants(vendor_name)
    if not clean_curr_biz and not curr_ven_variants:
        return empty_res

    # 동일 구매요구번호가 원본 입력에 중복 포함돼도 최신/완전 레코드 1건으로 병합해 전수 검사
    deduped = {}
    for raw_r in (records or []):
        if not isinstance(raw_r, dict):
            continue
        r = normalize_db_record(raw_r)
        r_req = normalize_req_no(r.get("구매요구번호", ""))
        if not r_req or r_req.upper().startswith("TEST"):
            continue
        if curr_req_str and r_req == curr_req_str:
            continue
        if r_req not in deduped:
            deduped[r_req] = r
        else:
            existing = deduped[r_req]
            for k, v in r.items():
                if v is None or str(v).strip() == "":
                    continue
                cur_v = existing.get(k)
                if cur_v is None or str(cur_v).strip() == "" or _is_placeholder_text(cur_v) or not _is_placeholder_text(v):
                    existing[k] = v

    max_allowed_date = anchor_date + datetime.timedelta(days=2)
    matches_1m = []
    matches_2m_only = []

    for r_req, r in deduped.items():
        if "취소" in str(r.get("업무단계", "")):
            continue

        clean_r_pno = normalize_project_no(r.get("과제번호", ""))
        if not clean_r_pno or clean_r_pno != clean_curr_pno:
            continue

        if not is_same_vendor_record(vendor_name, vendor_biz, r.get("업체명", ""), r.get("사업자번호", "")):
            continue

        # 기준일 우선순위: 결의완료일 -> 계약번호 날짜 -> 요청분석일자(분석일) -> 구매요구번호 날짜(폴백)
        r_contract_date = parse_record_kst_date(r.get("결의완료일", ""))
        r_cno_date = extract_date_from_req_no(r.get("계약번호", "")) if r.get("계약번호") else None
        r_analyzed_date = parse_record_kst_date(r.get("요청분석일자", ""))
        if r_contract_date is not None:
            r_date = r_contract_date
            date_source = "contract_date"
        elif r_cno_date is not None:
            r_date = r_cno_date
            date_source = "contract_no"
        elif r_analyzed_date is not None:
            r_date = r_analyzed_date
            date_source = "analyzed_at"
        else:
            r_date = extract_date_from_req_no(r_req)
            date_source = "req_no"
        if not r_date:
            continue
        if r_date > max_allowed_date:
            continue

        diff_days = (anchor_date - r_date).days
        if diff_days < -2 or diff_days > eff_alert_days:
            continue

        tier = "1m" if diff_days <= window_days else "2m"
        amt_num = parse_krw_amount(r.get("계약금액", 0)) or parse_krw_amount(r.get("구매요청액", 0))
        entry = {
            "req_no": r_req,
            "date": r_date.strftime("%Y-%m-%d"),
            "date_source": date_source,
            "days_diff": diff_days,
            "window": tier,
            "amt": amt_num,
            "ven": str(r.get("업체명", "")).strip(),
            "biz": str(r.get("사업자번호", "")).strip(),
            "contract_no": str(r.get("계약번호", "")).strip(),
        }
        if tier == "1m":
            matches_1m.append(entry)
        else:
            matches_2m_only.append(entry)

    if not matches_1m and not matches_2m_only:
        return empty_res

    matches_1m.sort(key=lambda x: (x.get("date", ""), x.get("req_no", "")))
    matches_2m_only.sort(key=lambda x: (x.get("date", ""), x.get("req_no", "")))
    all_alert_matches = sorted(
        matches_1m + matches_2m_only,
        key=lambda x: (x.get("date", ""), x.get("req_no", "")),
    )

    past_sum_1m = sum(m["amt"] for m in matches_1m)
    combined_total_1m = (past_sum_1m + curr_amt_int) if matches_1m else 0
    is_over_limit_1m = bool(matches_1m and combined_total_1m > limit_krw)

    past_sum_2m = sum(m["amt"] for m in all_alert_matches)
    combined_total_2m = past_sum_2m + curr_amt_int
    is_over_limit_2m = combined_total_2m > limit_krw

    warn_msgs = []
    reject_reason = None
    if matches_1m:
        if len(matches_1m) == 1:
            warn_msg = (
                f"구매요구번호 {matches_1m[0]['req_no']}건 동일과제, 동일업체 / "
                f"총 구매요청액 {combined_total_1m:,}원"
            )
        else:
            req_breakdown = ", ".join(f"{m['req_no']}({m['amt']:,}원)" for m in matches_1m)
            warn_msg = (
                f"구매요구번호 {req_breakdown} (기존 {len(matches_1m)}건) 동일과제, 동일업체 / "
                f"누적 총 구매요청액 {combined_total_1m:,}원"
            )

        if is_over_limit_1m:
            warn_msg += " [1개월 이내 2,200만 원 초과 - 입찰 대상/반려]"
            past_details = ", ".join(
                f"{m['req_no']}({m['date']}, {m['amt']:,}원)" for m in matches_1m
            )
            curr_tag = (
                f"현재건 {curr_req_str}({curr_amt_int:,}원)"
                if curr_req_str
                else f"현재건({curr_amt_int:,}원)"
            )
            ven_disp = str(vendor_name or "").strip() or matches_1m[-1].get("ven") or "동일업체"
            reject_reason = (
                f"동일과제({str(project_no).strip()})·동일업체({ven_disp}) 1개월 이내 누적 구매요청액 2,200만 원 초과 "
                f"(기존 {len(matches_1m)}건: {past_details} + {curr_tag} = 총 {combined_total_1m:,}원 — "
                f"분할발주 불가 / 입찰 진행 대상)"
            )
        warn_msgs = [warn_msg]

    return {
        "anchor_date": anchor_date.strftime("%Y-%m-%d"),
        "matches": matches_1m,
        "extended_matches": matches_2m_only,
        "alert_matches": all_alert_matches,
        "past_total": past_sum_1m,
        "past_total_2m": past_sum_2m,
        "current_amt": curr_amt_int,
        "combined_total": combined_total_1m,
        "combined_total_2m": combined_total_2m,
        "is_over_limit": is_over_limit_1m,
        "is_over_limit_2m": is_over_limit_2m,
        "warn_msgs": warn_msgs,
        "reject_reason": reject_reason,
    }


# =====================================================================
# 견적서 유효기간 · 부가세 별도 · 납기 · 계약 특이사항 분석 규칙 엔진
# =====================================================================
_INDEFINITE_EXACT_TOKENS = {
    "무기한", "없음", "해당없음", "미기재", "공란", "별도 표기 없음", "별도표기없음",
    "기한없음", "기한 없음", "유효기간 없음", "유효기간없음", "제한없음", "제한 없음",
    "n/a", "none", "-", "—",
}

_EN_MONTH_MAP = {
    "jan": 1, "january": 1,
    "feb": 2, "february": 2,
    "mar": 3, "march": 3,
    "apr": 4, "april": 4,
    "may": 5,
    "jun": 6, "june": 6,
    "jul": 7, "july": 7,
    "aug": 8, "august": 8,
    "sep": 9, "sept": 9, "september": 9,
    "oct": 10, "october": 10,
    "nov": 11, "november": 11,
    "dec": 12, "december": 12,
}


def _add_months_safe(dt, months):
    total_m = (dt.month - 1) + months
    year = dt.year + total_m // 12
    month = (total_m % 12) + 1
    day = min(dt.day, calendar.monthrange(year, month)[1])
    return datetime.date(year, month, day)


def _add_business_days(dt, business_days):
    cur = dt
    added = 0
    while added < business_days:
        cur += datetime.timedelta(days=1)
        if cur.weekday() < 5:
            added += 1
    return cur


def _extract_all_full_dates(text):
    """문자열에서 (match_start, match_end, datetime.date) 목록을 순서대로 추출합니다."""
    s = str(text or "")
    found = []
    # 1. YYYY-MM-DD / YYYY. M. D / YYYY/MM/DD / YYYY년 M월 D일
    for m in re.finditer(r"(\d{4})\s*[-./년]\s*(\d{1,2})\s*[-./월]\s*(\d{1,2})\s*일?", s):
        try:
            dt = datetime.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
            found.append((m.start(), m.end(), dt))
        except ValueError:
            pass
    # 2. 영문 Mon DD, YYYY (예: Dec 15, 2026 / December 15 2026)
    for m in re.finditer(r"\b([A-Za-z]{3,9})\.?\s+(\d{1,2})(?:st|nd|rd|th)?\s*,?\s*(\d{4})\b", s):
        mo = _EN_MONTH_MAP.get(m.group(1).lower())
        if mo:
            try:
                dt = datetime.date(int(m.group(3)), mo, int(m.group(2)))
                found.append((m.start(), m.end(), dt))
            except ValueError:
                pass
    # 3. 영문 DD Mon YYYY (예: 15 Dec 2026)
    for m in re.finditer(r"\b(\d{1,2})(?:st|nd|rd|th)?\s+([A-Za-z]{3,9})\.?\s*,?\s*(\d{4})\b", s):
        mo = _EN_MONTH_MAP.get(m.group(2).lower())
        if mo:
            try:
                dt = datetime.date(int(m.group(3)), mo, int(m.group(1)))
                found.append((m.start(), m.end(), dt))
            except ValueError:
                pass
    # 4. US MM/DD/YYYY
    for m in re.finditer(r"(?<!\d)(\d{1,2})/(\d{1,2})/(\d{4})(?!\d)", s):
        try:
            dt = datetime.date(int(m.group(3)), int(m.group(1)), int(m.group(2)))
            found.append((m.start(), m.end(), dt))
        except ValueError:
            pass
    # 5. 압축 8자리 YYYYMMDD (단독 토큰)
    if not found:
        for m in re.finditer(r"(?<!\d)(20\d{2})(\d{2})(\d{2})(?!\d)", s):
            try:
                dt = datetime.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
                found.append((m.start(), m.end(), dt))
            except ValueError:
                pass
    found.sort(key=lambda x: x[0])
    return found


def parse_flexible_date(val):
    """YYYY-MM-DD, 한글 날짜, 영문 날짜 등을 datetime.date로 유연하게 파싱합니다."""
    if isinstance(val, datetime.datetime):
        return val.date()
    if isinstance(val, datetime.date):
        return val
    dates = _extract_all_full_dates(val)
    return dates[0][2] if dates else None


def extract_validity_clause_from_notes(notes_text):
    """견적서 하단 비고·특이사항 문장들 속에서 유효기간 관련 문구를 찾아 반환합니다."""
    text = str(notes_text or "").strip()
    if not text:
        return ""
    clauses = re.split(r"[\r\n]+|(?<=[.!?다요])\s+", text)
    validity_kws = (
        "유효기간", "유효기한", "유효합니다", "유효함", "유효 함", "유효",
        "만료", "견적기간", "견적유효", "valid", "validity", "expir",
    )
    anchor_kws = ("발행일", "견적일", "작성일", "금일", "당일", "이날", "오늘", "from quote", "from date", "from issue")
    for raw_c in clauses:
        c = raw_c.strip(" -•*·※▶▷1234567890.)\t")
        if not c:
            continue
        low = c.lower()
        if any(k in low for k in validity_kws):
            return c
        if any(k in low for k in anchor_kws) and re.search(r"(\d+\s*(?:일|주|개?월|달|days?|weeks?|months?)|일주일|이주일|보름|한\s*달)", low):
            return c
    return ""


def _parse_relative_duration(text, base_dt):
    """상대 기간 문구('15일간', '2주', '1개월', '보름', '10영업일', '30 days' 등)를 base_dt에 가산합니다."""
    if not base_dt or not text:
        return None
    s = str(text)
    low = s.lower()

    # 1. 개월/달 (한글 + 영문 — 단독 '12월'은 달력 월 표기이므로 반드시 '개월' 또는 '달'만 기간으로 인정)
    m_mon = re.search(r"(\d{1,2})\s*(?:개월|달)", s) or re.search(r"\b(\d{1,2})\s*months?\b", low)
    if m_mon:
        return _add_months_safe(base_dt, int(m_mon.group(1)))
    s_nospace = re.sub(r"\s+", "", s)
    if "한달" in s_nospace or "일개월" in s_nospace:
        return _add_months_safe(base_dt, 1)
    if "두달" in s_nospace or "이개월" in s_nospace:
        return _add_months_safe(base_dt, 2)
    if "세달" in s_nospace or "삼개월" in s_nospace:
        return _add_months_safe(base_dt, 3)

    # 2. 영업일 / 근무일 / business days
    m_biz = (
        re.search(r"(\d{1,3})\s*(?:영업일|근무일|평일)", s)
        or re.search(r"\b(\d{1,3})\s*(?:business|working)\s*days?\b", low)
    )
    if m_biz:
        return _add_business_days(base_dt, int(m_biz.group(1)))

    # 3. 주 (한글 + 영문)
    m_wk = re.search(r"(\d{1,2})\s*주(?:일|간)?", s) or re.search(r"\b(\d{1,2})\s*weeks?\b", low)
    if m_wk:
        return base_dt + datetime.timedelta(weeks=int(m_wk.group(1)))
    if "일주일" in s_nospace or "한주" in s_nospace:
        return base_dt + datetime.timedelta(days=7)
    if "이주일" in s_nospace or "두주" in s_nospace:
        return base_dt + datetime.timedelta(days=14)

    # 4. 보름 (15일)
    if "보름" in s_nospace:
        return base_dt + datetime.timedelta(days=15)

    # 5. 일수 (한글 + 영문)
    m_day = re.search(r"(\d{1,3})\s*일(?:간|이내|동안|후|까지|유효|\b)?", s) or re.search(r"\b(\d{1,3})\s*days?\b", low)
    if m_day:
        return base_dt + datetime.timedelta(days=int(m_day.group(1)))

    # 6. 당일 / 금일 한정
    if re.search(r"(?:견적\s*당일|당일\s*(?:유효|한정|까지)|금일\s*(?:유효|한정|까지)|same\s*day)", low):
        return base_dt

    return None


def compute_quote_expiry(issue_date_str, validity_text, notes_text=""):
    """견적서 발행일자·유효기간문구·하단 비고를 종합해 만료일자와 근거를 정확히 계산합니다.

    - '2026.11.20로부터 15일간 유효'처럼 기준일+기간이 함께 적힌 문장도 기준일을 만료일로 오인하지 않고 정확히 가산합니다.
    - '2026-11-20 ~ 2026-12-10' 구간 표기는 종료일을 만료일로 인식합니다.
    - 유효기간문구가 비어 있으면 하단 비고(notes_text)에서 유효기간 문장을 자동 탐색합니다.
    """
    issue_dt = parse_flexible_date(issue_date_str)
    issue_fmt = issue_dt.strftime("%Y-%m-%d") if issue_dt else ""

    raw_v = str(validity_text or "").strip()
    raw_v_norm = re.sub(r"\s+", " ", raw_v).strip().lower()
    if not raw_v or raw_v_norm in _INDEFINITE_EXACT_TOKENS:
        from_notes = extract_validity_clause_from_notes(notes_text)
        if from_notes:
            raw_v = from_notes
            raw_v_norm = re.sub(r"\s+", " ", raw_v).strip().lower()
        else:
            return {
                "expiry_date": "무기한",
                "source_text": "",
                "issue_date": issue_fmt,
                "is_indefinite": True,
                "is_parsed_date": False,
            }

    if raw_v_norm in _INDEFINITE_EXACT_TOKENS or re.fullmatch(r"(?:유효기간\s*)?(?:없음|무기한|별도\s*표기\s*없음|미기재|해당\s*없음)\.?", raw_v_norm):
        return {
            "expiry_date": "무기한",
            "source_text": raw_v,
            "issue_date": issue_fmt,
            "is_indefinite": True,
            "is_parsed_date": False,
        }

    # 문장 내 명시 날짜들 추출 후, 날짜 부분을 제외한 텍스트에서 상대 기간('15일간', '2주' 등) 존재 여부 확인
    inline_dates = _extract_all_full_dates(raw_v)
    stripped_for_rel = raw_v
    for start, end, _ in reversed(inline_dates):
        stripped_for_rel = stripped_for_rel[:start] + " " + stripped_for_rel[end:]
    # '12월 15일까지' 같은 월/일 표기는 상대 일수(15일)로 오인되지 않도록 제거
    stripped_for_rel = re.sub(r"\d{1,2}\s*월\s*\d{1,2}\s*일", " ", stripped_for_rel)
    stripped_for_rel = re.sub(r"\d{1,2}\s*/\s*\d{1,2}", " ", stripped_for_rel)

    # 상대 기간 기준일 결정: 문장 내 날짜 뒤에 '로부터/부터/기준/from'이 오면 그 날짜를 기준일로 사용
    anchor_dt = issue_dt
    if inline_dates:
        first_start, first_end, first_dt = inline_dates[0]
        after_first = raw_v[first_end:first_end + 12].lower()
        before_first = raw_v[max(0, first_start - 12):first_start].lower()
        if any(k in after_first for k in ("로부터", "부터", "기준", "이내", "간")) or any(k in before_first for k in ("발행일", "견적일", "작성일", "from")):
            anchor_dt = first_dt

    # 1. 상대 기간 표현 우선 계산 (단, '2026-11-20 ~ 2026-12-10' 같이 날짜 2개 범위면 종료일 우선)
    if len(inline_dates) >= 2 and re.search(r"[~\-–—]|까지|to", raw_v, flags=re.IGNORECASE):
        exp_dt = inline_dates[-1][2]
        return {
            "expiry_date": exp_dt.strftime("%Y-%m-%d"),
            "source_text": raw_v,
            "issue_date": issue_fmt,
            "is_indefinite": False,
            "is_parsed_date": True,
        }

    rel_dt = _parse_relative_duration(stripped_for_rel, anchor_dt)
    if rel_dt:
        return {
            "expiry_date": rel_dt.strftime("%Y-%m-%d"),
            "source_text": raw_v,
            "issue_date": (anchor_dt.strftime("%Y-%m-%d") if anchor_dt else issue_fmt),
            "is_indefinite": False,
            "is_parsed_date": True,
        }

    # 2. 명시적 전체 날짜 (YYYY-MM-DD / Dec 15, 2026 등)
    if inline_dates:
        exp_dt = inline_dates[-1][2]
        return {
            "expiry_date": exp_dt.strftime("%Y-%m-%d"),
            "source_text": raw_v,
            "issue_date": issue_fmt,
            "is_indefinite": False,
            "is_parsed_date": True,
        }

    # 3. 연+월 말일 (예: '2026년 12월 말까지', '2026.12 말일')
    m_ym_end = re.search(r"(20\d{2})\s*[-./년]\s*(\d{1,2})\s*월?\s*(?:말일?|말까지|까지)", raw_v)
    if m_ym_end:
        y, mo = int(m_ym_end.group(1)), int(m_ym_end.group(2))
        if 1 <= mo <= 12:
            last_d = calendar.monthrange(y, mo)[1]
            return {
                "expiry_date": datetime.date(y, mo, last_d).strftime("%Y-%m-%d"),
                "source_text": raw_v,
                "issue_date": issue_fmt,
                "is_indefinite": False,
                "is_parsed_date": True,
            }

    # 4. 연도 생략 월/일 또는 월말 (발행일 또는 오늘 기준 연도 추론)
    ref_dt = issue_dt or today_kst()
    m_md = re.search(r"(\d{1,2})\s*월\s*(\d{1,2})\s*일", raw_v) or re.search(r"(?<!\d)(\d{1,2})\s*/\s*(\d{1,2})(?!\d)", raw_v)
    if m_md:
        mo, d = int(m_md.group(1)), int(m_md.group(2))
        if 1 <= mo <= 12 and 1 <= d <= 31:
            y = ref_dt.year
            if mo < ref_dt.month and (ref_dt.month - mo) >= 6:
                y += 1
            try:
                return {
                    "expiry_date": datetime.date(y, mo, d).strftime("%Y-%m-%d"),
                    "source_text": raw_v,
                    "issue_date": issue_fmt,
                    "is_indefinite": False,
                    "is_parsed_date": True,
                }
            except ValueError:
                pass

    m_m_end = re.search(r"(\d{1,2})\s*월\s*말", raw_v)
    if m_m_end:
        mo = int(m_m_end.group(1))
        if 1 <= mo <= 12:
            y = ref_dt.year + (1 if (mo < ref_dt.month and (ref_dt.month - mo) >= 6) else 0)
            last_d = calendar.monthrange(y, mo)[1]
            return {
                "expiry_date": datetime.date(y, mo, last_d).strftime("%Y-%m-%d"),
                "source_text": raw_v,
                "issue_date": issue_fmt,
                "is_indefinite": False,
                "is_parsed_date": True,
            }

    if any(kw in raw_v for kw in ("당월", "월말", "이달 말", "금월 말")):
        last_d = calendar.monthrange(ref_dt.year, ref_dt.month)[1]
        return {
            "expiry_date": datetime.date(ref_dt.year, ref_dt.month, last_d).strftime("%Y-%m-%d"),
            "source_text": raw_v,
            "issue_date": issue_fmt,
            "is_indefinite": False,
            "is_parsed_date": True,
        }

    if any(kw in raw_v for kw in ("연말", "올해 말", "금년 말")):
        return {
            "expiry_date": datetime.date(ref_dt.year, 12, 31).strftime("%Y-%m-%d"),
            "source_text": raw_v,
            "issue_date": issue_fmt,
            "is_indefinite": False,
            "is_parsed_date": True,
        }

    return {
        "expiry_date": raw_v,
        "source_text": raw_v,
        "issue_date": issue_fmt,
        "is_indefinite": False,
        "is_parsed_date": False,
    }


def normalize_currency_code(val, notes_text=""):
    """통화 표기('US $', 'USD', '$', 'EUR', '€', 'JPY', '¥', '원', 'KRW' 등)를 ISO 코드로 정규화합니다."""
    raw = str(val or "").strip()
    low = raw.lower()
    if not raw or low in ("krw", "원", "원화", "₩", "won", "korean won"):
        # 명시 통화가 비었더라도 notes_text가 순수 영문 외화 기호만 포함하는지 확인하지 않고 기본 KRW 반환
        if raw:
            return "KRW"
    if re.search(r"\busd\b|us\s*\$|u\.s\.?\s*\$|dollar|\$", low):
        return "USD"
    if re.search(r"\beur\b|euro|€", low):
        return "EUR"
    if re.search(r"\bjpy\b|yen|엔|¥", low):
        return "JPY"
    if re.search(r"\bgbp\b|pound|£", low):
        return "GBP"
    if re.search(r"\bcny\b|\brmb\b|위안", low):
        return "CNY"
    if re.search(r"\bchf\b", low):
        return "CHF"
    if re.search(r"\b(?:aud|cad|sgd|hkd)\b", low):
        return re.search(r"\b(aud|cad|sgd|hkd)\b", low).group(1).upper()
    if re.fullmatch(r"[A-Za-z]{3}", raw):
        return raw.upper()
    return "KRW"


def parse_decimal_amount(val):
    """외화 소수점 금액('$2,547.05', '509.41', 2547.05)과 원화 금액('9,680,000원')을 손실 없이 float으로 파싱합니다."""
    if isinstance(val, bool) or val is None:
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip()
    if not s:
        return 0.0
    m = re.search(r"-?\d[\d,]*(?:\.\d+)?", s)
    if not m:
        return 0.0
    try:
        return float(m.group(0).replace(",", ""))
    except ValueError:
        return 0.0


def format_quote_amount(amount, currency="KRW"):
    """통화에 맞춰 금액을 포맷합니다 (KRW -> '9,680,000원', USD -> 'USD 2,547.05')."""
    cur = normalize_currency_code(currency)
    val = parse_decimal_amount(amount)
    if cur == "KRW":
        return f"{int(round(val)):,}원"
    if cur == "JPY":
        return f"JPY {int(round(val)):,}"
    return f"{cur} {val:,.2f}"


def resolve_quote_vat_and_total(supply, vat, total, vat_status_str="", notes_text="", item_sum=0, currency="KRW", is_overseas=False):
    """견적서 부가세 별도/포함/면세 여부를 판별하고 부가세 누락 시 10%를 가산한 최종 총액을 산출합니다.

    해외 외화 견적(currency != 'KRW' 또는 is_overseas=True)은 소수점 금액을 보존하고 국내 10% 부가세를 임의 가산하지 않습니다.
    """
    cur = normalize_currency_code(currency)
    overseas_flag = bool(is_overseas or cur != "KRW")
    if overseas_flag:
        sup_f = parse_decimal_amount(supply)
        vat_f = parse_decimal_amount(vat)
        tot_f = parse_decimal_amount(total)
        sum_f = parse_decimal_amount(item_sum)
        if tot_f > 0:
            final_f = tot_f
        elif sup_f > 0 and vat_f > 0:
            final_f = round(sup_f + vat_f, 2)
        else:
            final_f = sup_f if sup_f > 0 else sum_f
        return {
            "currency": cur,
            "is_overseas": True,
            "vat_status": "해외외화",
            "stated_total": round(final_f, 2),
            "final_total": round(final_f, 2),
            "vat_added": False,
            "added_vat_amt": 0,
        }

    sup = parse_krw_amount(supply)
    v_amt = parse_krw_amount(vat)
    tot = parse_krw_amount(total)
    i_sum = parse_krw_amount(item_sum)

    explicit = str(vat_status_str or "").strip().lower()
    notes_low = str(notes_text or "").lower()

    def _detect_status(src):
        if not src:
            return ""
        if re.search(r"면세|영세율|영세|부가세\s*면제|비과세|tax[\s\-]*(?:free|exempt)|zero[\s\-]*rated", src):
            return "면세/영세"
        if re.search(
            r"(?:부가(?:가치)?세|v\.?a\.?t\.?|세액)\s*(?:은|는|이|가|:)?\s*(?:별도|미포함|제외)"
            r"|excl(?:uding|\.)?\s*v\.?a\.?t\.?|v\.?a\.?t\.?\s*excl(?:uded|\.)?|(?:plus|\+)\s*v\.?a\.?t\.?",
            src,
        ):
            return "별도"
        if re.search(
            r"(?:부가(?:가치)?세|v\.?a\.?t\.?|세액)\s*(?:은|는|이|가|:)?\s*포함"
            r"|incl(?:uding|\.)?\s*v\.?a\.?t\.?|v\.?a\.?t\.?\s*incl(?:uded|\.)?",
            src,
        ):
            return "포함"
        if src in ("별도", "포함", "면세/영세"):
            return src
        return ""

    status = _detect_status(explicit)
    if not status:
        status = _detect_status(notes_low)
    if not status:
        status = "미기재"

    # 1. 공급가액과 부가세가 모두 명시되어 있는 경우
    if sup > 0 and v_amt > 0:
        if tot == 0 or abs(tot - sup) <= 10:
            final_tot = sup + v_amt
            return {
                "currency": "KRW",
                "is_overseas": False,
                "vat_status": "포함" if status == "미기재" else status,
                "stated_total": tot or sup,
                "final_total": final_tot,
                "vat_added": True,
                "added_vat_amt": v_amt,
            }
        return {
            "currency": "KRW",
            "is_overseas": False,
            "vat_status": "포함" if status in ("미기재", "별도") and abs(tot - (sup + v_amt)) <= 10 else (status if status != "미기재" else "포함"),
            "stated_total": tot,
            "final_total": tot,
            "vat_added": False,
            "added_vat_amt": 0,
        }

    # 2. 부가세가 0원(또는 미기재)인 경우
    base = tot if tot > 0 else (sup if sup > 0 else i_sum)
    if status == "별도" and base > 0:
        added_vat = round(base * 0.1)
        return {
            "currency": "KRW",
            "is_overseas": False,
            "vat_status": "별도",
            "stated_total": base,
            "final_total": base + added_vat,
            "vat_added": True,
            "added_vat_amt": added_vat,
        }

    return {
        "currency": "KRW",
        "is_overseas": False,
        "vat_status": status,
        "stated_total": base,
        "final_total": base,
        "vat_added": False,
        "added_vat_amt": 0,
    }


def estimate_delivery_date(delivery_text, today=None):
    """납기조건 문구('발주 후 4~6주', '2026-12-20', '30일 이내' 등)에서 보수적 예상 납품일을 추정합니다."""
    s = str(delivery_text or "").strip()
    if not s or _is_placeholder_text(s):
        return None
    ref_today = today or today_kst()

    # 1. 명시적 납기일
    explicit = parse_flexible_date(s)
    if explicit:
        return explicit

    low = s.lower()
    # 범위 표기('4~6주', '10-14일', '2~3개월')에서는 보수적으로 최대 기간을 채택
    m_mon = re.search(r"(?:\d+\s*[~\-]\s*)?(\d{1,2})\s*(?:개월|달)", s) or re.search(r"(?:\d+\s*[~\-]\s*)?(\d{1,2})\s*months?\b", low)
    if m_mon:
        return _add_months_safe(ref_today, int(m_mon.group(1)))

    m_biz = (
        re.search(r"(?:\d+\s*[~\-]\s*)?(\d{1,3})\s*(?:영업일|근무일|평일)", s)
        or re.search(r"(?:\d+\s*[~\-]\s*)?(\d{1,3})\s*(?:business|working)\s*days?\b", low)
    )
    if m_biz:
        return _add_business_days(ref_today, int(m_biz.group(1)))

    m_wk = re.search(r"(?:\d+\s*[~\-]\s*)?(\d{1,2})\s*주(?:일|간)?", s) or re.search(r"(?:\d+\s*[~\-]\s*)?(\d{1,2})\s*weeks?\b", low)
    if m_wk:
        return ref_today + datetime.timedelta(weeks=int(m_wk.group(1)))

    m_day = re.search(r"(?:\d+\s*[~\-]\s*)?(\d{1,3})\s*일", s) or re.search(r"(?:\d+\s*[~\-]\s*)?(\d{1,3})\s*days?\b", low)
    if m_day:
        return ref_today + datetime.timedelta(days=int(m_day.group(1)))

    return None


def analyze_quote_contract_caveats(ai_data, project_end_str="", today=None):
    """견적서에서 추출된 납기·선금·부가세별도·금액변동·계약 특이사항을 분석해 경고/참고 항목으로 정리합니다."""
    if not isinstance(ai_data, dict):
        return {"alerts": [], "details": [], "raw_notes": "", "has_any": False}

    ref_today = today or today_kst()
    delivery = str(ai_data.get("납기조건") or "").strip()
    payment = str(ai_data.get("결제조건") or "").strip()
    price_risk = str(ai_data.get("금액변동조건") or "").strip()
    vat_status = str(ai_data.get("부가세별도여부") or "").strip()
    vat_added = bool(ai_data.get("부가세자동가산여부", False))
    stated_total = parse_krw_amount(ai_data.get("표기총금액", 0))
    final_total = parse_krw_amount(ai_data.get("총금액", 0))
    added_vat = parse_krw_amount(ai_data.get("가산부가세액", 0))
    raw_notes = str(ai_data.get("비고_원문") or "").strip()

    raw_caveats = ai_data.get("계약특이사항_목록") or []
    if isinstance(raw_caveats, str):
        raw_caveats = [raw_caveats]
    caveats = [str(c).strip() for c in raw_caveats if str(c or "").strip() and not _is_placeholder_text(c)]

    combined_text = "\n".join([delivery, payment, price_risk, *caveats, raw_notes])
    alerts = []
    details = []

    currency = normalize_currency_code(ai_data.get("통화") or "KRW")
    is_overseas = bool(ai_data.get("해외업체여부") or currency != "KRW")

    # 1. 해외 외화 견적 또는 부가세 별도/누락 자동 환산
    if is_overseas:
        fx_disp = format_quote_amount(ai_data.get("총금액", 0), currency)
        details.append(f"🌐 **해외 외화 견적**: `{fx_disp}` (환율 적용액·해외송금수수료·관세/통관비 별도 여부 확인)")
    elif vat_added and final_total > 0:
        alerts.append(
            f"💰 **부가세 별도/누락 자동 환산**: 견적서 표기액 `{stated_total:,}원`에 부가세(`{added_vat:,}원`)를 가산한 "
            f"**총 계약요청 기준액 `{final_total:,}원`**으로 비교·검증했습니다."
        )
    elif vat_status == "면세/영세":
        details.append("🧾 **부가세 구분**: 면세 / 영세율 건 (부가세 0원)")

    # 2. 선금 / 선급금 / 특수 결제조건 감지
    def _has_advance_payment(txt):
        if not txt:
            return False
        for seg in re.split(r"[\r\n]+|(?<=[.!?])\s+", txt):
            low = seg.lower()
            if re.search(r"(?:선금|선급금|계약금|착수금|중도금|선입금|선결제)\s*(?:은|는|이|가)?\s*(?:없음|불필요|미요구)", seg):
                continue
            if re.search(
                r"선금|선급금|계약금|착수금|중도금|선입금|선결제|선납|현금\s*결제|카드\s*(?:결제\s*)?불가"
                r"|advance\s*payment|prepayment|payment\s*in\s*advance|upfront|deposit\s*required|prior\s*to\s*(?:shipment|work|start)",
                low,
            ):
                return True
        return False

    if _has_advance_payment(payment) or _has_advance_payment("\n".join([*caveats, raw_notes])):
        pay_disp = payment or "견적서 특이사항 참조"
        alerts.append(
            f"🚨 **선금·특수 결제조건 감지**: `{pay_disp}` — 산학협력단 납품·검수 후 대금 지급 원칙과 상충 여부를 계약 전 반드시 확인하세요."
        )

    # 3. 최종 금액 변동 / 별도 추가비용 / 해외 공급사 일방 약관 소지 감지
    def _has_price_fluctuation(txt):
        if not txt:
            return False
        for seg in re.split(r"[\r\n]+|(?<=[.!?])\s+", txt):
            low = seg.lower()
            if re.search(r"(?:추가\s*비용|변동|별도\s*비용)\s*(?:은|는|이|가)?\s*없", seg):
                continue
            if re.search(
                r"환율|싯가|시세|단가\s*변동|가격\s*변동|금액\s*변동|재견적|실비\s*정산"
                r"|추가\s*(?:비용|금액|청구|발생|지급)|별도\s*(?:청구|부과|발생|협의)"
                r"|(?:운송|배송|택배|설치|시운전|하차|관세|통관|출장|폐기|자재|인건|철거|송금\s*수수료)비?\s*(?:은|는|이|가)?\s*별도"
                r"|subject\s*to\s*change|fluctuat|additional\s*(?:cost|charge|fee|payment)|new\s*quotation"
                r"|excluding\s*(?:shipping|delivery|installation|customs|duties|freight|tax)",
                low,
            ):
                return True
        return False

    if (price_risk and not _is_placeholder_text(price_risk) and not re.search(r"변동\s*없음|추가\s*비용\s*없음", price_risk)) or _has_price_fluctuation("\n".join([*caveats, raw_notes])):
        risk_disp = price_risk or "견적서 특이사항 내 금액 변동/추가비용 문구 확인"
        alerts.append(
            f"⚠️ **최종 금액 변동·별도 비용 소지**: `{risk_disp}` — 계약 체결 전 최종 확정 금액(추가비용 없음)을 반드시 확인하세요."
        )

    if re.search(r"purchaser\s*shall\s*have\s*no\s*effect|governed\s*by\s*the\s*terms\s*and\s*conditions|발주처\s*조건\s*무효|공급사\s*약관\s*우선", combined_text, flags=re.IGNORECASE):
        alerts.append(
            "📜 **공급사 일방 약관(T&C) 우선 조항 감지**: 발주처 계약 조건 무효·공급사 표준약관 우선 적용 문구가 포함되어 있습니다. 외자 계약 시 유의하세요."
        )

    # 4. 납기일 ↔ 과제 연차 종료일 초과/임박 검증
    est_deliv = estimate_delivery_date(delivery, today=ref_today) if delivery else None
    if not est_deliv and raw_notes:
        # 납기 필드가 비었더라도 비고에 '납기: ...'가 있으면 보조 탐색
        m_deliv = re.search(r"납기[^\r\n:：]*[:：]?\s*([^\r\n]+)", raw_notes)
        if m_deliv:
            if not delivery:
                delivery = m_deliv.group(1).strip()
            est_deliv = estimate_delivery_date(delivery, today=ref_today)

    if delivery and not _is_placeholder_text(delivery):
        details.append(f"📦 **납기 조건**: {delivery}")
        prj_end_dt = parse_flexible_date(project_end_str) if project_end_str else None
        if est_deliv and prj_end_dt:
            gap_days = (prj_end_dt - est_deliv).days
            if gap_days < 0:
                alerts.append(
                    f"⏰ **납기 ↔ 과제 종료일 초과 위험**: 견적 납기(`{delivery}`, 예상 `{est_deliv.strftime('%Y-%m-%d')}`)가 "
                    f"과제 연차 종료일(`{prj_end_dt.strftime('%Y-%m-%d')}`)보다 **{abs(gap_days)}일 늦습니다**! 납기 단축 가능 여부를 확인하세요."
                )
            elif gap_days <= 5:
                alerts.append(
                    f"⏰ **납기 ↔ 과제 종료일 촉박**: 예상 납품일(`{est_deliv.strftime('%Y-%m-%d')}`)이 "
                    f"과제 종료일(`{prj_end_dt.strftime('%Y-%m-%d')}`)까지 **{gap_days}일**밖에 여유가 없습니다."
                )

    if payment and not _is_placeholder_text(payment):
        details.append(f"💳 **결제 조건**: {payment}")

    if price_risk and not _is_placeholder_text(price_risk):
        details.append(f"💱 **금액/비용 조건**: {price_risk}")

    # 기타 계약 특이사항 (중복 문구 제거)
    seen_norm = {re.sub(r"\s+", "", x) for x in (delivery, payment, price_risk) if x}
    for c in caveats:
        norm_c = re.sub(r"\s+", "", c)
        if norm_c and norm_c not in seen_norm:
            seen_norm.add(norm_c)
            details.append(f"📌 {c}")

    return {
        "alerts": alerts,
        "details": details,
        "raw_notes": raw_notes if not _is_placeholder_text(raw_notes) else "",
        "has_any": bool(alerts or details or (raw_notes and not _is_placeholder_text(raw_notes))),
    }




