"""shared_rules.py 핵심 규칙 및 이식 로직 단위 테스트 (표준 라이브러리 + pytest 전용)."""

import datetime
import json

from shared_rules import (
    analyze_quote_contract_caveats,
    build_recommended_folder_name,
    classify_sejong_iacf_recipient,
    compute_quote_expiry,
    estimate_delivery_date,
    evaluate_split_procurement_risk,
    format_quote_amount,
    get_safety_center_staff,
    is_safety_center_case,
    is_safety_center_staff_name,
    is_same_vendor_record,
    is_sejong_iacf_recipient,
    is_valid_business_number,
    merge_db_records,
    normalize_business_number,
    normalize_currency_code,
    parse_decimal_amount,
    parse_gemini_api_keys,
    parse_krw_amount,
    parse_record_kst_date,
    repair_business_number_ocr,
    resolve_quote_vat_and_total,
)


def test_business_number_checksum_and_normalize():
    # 실제 유효한 사업자등록번호 체크섬 검증 (예: 214-86-85034, 162-81-01174)
    assert normalize_business_number("2148685034") == "214-86-85034"
    assert is_valid_business_number("214-86-85034") is True
    assert is_valid_business_number("162-81-01174") is True
    assert is_valid_business_number("214-86-85035") is False
    assert is_valid_business_number("000-00-00000") is False
    assert is_valid_business_number("12345") is False


def test_repair_business_number_ocr():
    # O->0, l->1, B->8 등 OCR 오인식 교정
    assert repair_business_number_ocr("2l4-B6-85O34") == "214-86-85034"
    # 앞/뒤 1자리 노이즈 제거
    assert repair_business_number_ocr("1214-86-85034") == "214-86-85034"
    assert repair_business_number_ocr("214-86-850349") == "214-86-85034"
    # 순수 숫자 10자리는 체크섬이 달라도 타 번호로 임의 왜곡하지 않음
    assert repair_business_number_ocr("214-86-85035") == "214-86-85035"
    # 자사 접두사(216-82-) 보호
    assert repair_business_number_ocr("216-82-00001") == "216-82-00001"


def test_sejong_iacf_recipient_korean_and_english():
    # 국문 정상
    assert is_sejong_iacf_recipient("세종대학교 산학협력단") is True
    assert is_sejong_iacf_recipient("세종대 산단") is True
    # 국문 본교 단독 -> 반려(False)
    assert is_sejong_iacf_recipient("세종대학교") is False
    assert is_sejong_iacf_recipient("세종대학교 화학과") is False

    # 영문 외자 견적서 정상 (구 test_foreign_quotes.py 핵심 케이스)
    assert is_sejong_iacf_recipient("Sejong University Industry-Academy Cooperation\nFoundation") is True
    assert is_sejong_iacf_recipient("SJU-IACF (Prof. Kim)") is True
    assert is_sejong_iacf_recipient("Sejong University Industry-Academic Cooperation Foundation") is True
    assert is_sejong_iacf_recipient("Industry-Academia Cooperation Foundation of Sejong University") is True
    assert is_sejong_iacf_recipient("IACF") is True

    # 영문 본교 단독 -> 반려(False)
    assert is_sejong_iacf_recipient("Sejong University (Department of Chemistry)") is False
    assert is_sejong_iacf_recipient("") is False


def test_parse_gemini_api_keys():
    assert parse_gemini_api_keys("key1, key2, key1", "key2\nkey3") == ["key1", "key2", "key3"]
    assert parse_gemini_api_keys('"single_key"', None, "") == ["single_key"]
    assert parse_gemini_api_keys(None, "") == []


def test_existing_shared_rules_smoke():
    assert parse_krw_amount("1,234,500.00원") == 1234500
    folder = build_recommended_folder_name("컴퓨터공학과", "홍길동", "테스트상사", "202611230001", date_str="2026.11.23")
    assert folder == "(2026.11.23) 컴퓨터공학과 홍길동 - 테스트상사 (202611230001)"


def test_parse_record_kst_date_all_formats_and_req_fallback():
    # ISO UTC 자정 넘김 -> KST 다음날
    assert parse_record_kst_date("2026-11-10T16:30:00.000Z") == datetime.date(2026, 11, 11)
    assert parse_record_kst_date("2026-11-05 14:20:00") == datetime.date(2026, 11, 5)
    assert parse_record_kst_date("2026년 11월 3일") == datetime.date(2026, 11, 3)
    assert parse_record_kst_date("Tue Nov 10 2026 10:23:45 GMT+0900 (Korean Standard Time)") == datetime.date(2026, 11, 10)
    assert parse_record_kst_date("11/12/2026") == datetime.date(2026, 11, 12)
    # Google Sheets serial date (2026-11-10 == 46336)
    assert parse_record_kst_date(46336) == datetime.date(2026, 11, 10)
    assert parse_record_kst_date("46336.25") == datetime.date(2026, 11, 10)
    # 요청분석일자 누락 시 구매요구번호 YYYYMMDD 폴백
    assert parse_record_kst_date("", req_no="202611020004") == datetime.date(2026, 11, 2)
    assert parse_record_kst_date("invalid", req_no="202611080001.0") == datetime.date(2026, 11, 8)


def test_split_procurement_pulls_all_records_and_rejects_over_22m():
    today = datetime.date(2026, 11, 24)
    records = [
        # 1) 과거건 1: 요청분석일자 누락(구매요구번호 폴백), 최상위 사업자번호 누락(Raw_data 복구), float .0 번호, '주)' 변형 상호
        {
            "구매요구번호": 202611020001.0,
            "과제번호": "2026-0123-01",
            "업체명": "주)베라정보기술",
            "구매요청액": "6,000,000원",
            "요청분석일자": "",
            "Raw_data": json.dumps({"ai_res": {"사업자등록증_등록번호": "214-86-85034"}}, ensure_ascii=False),
        },
        # 2) 과거건 2: JS Date 형식, 공백 포함 헤더키, 지사 접미 상호
        {
            "구매요구번호": "202611100003",
            "과제번호 ": "2026-0123-01 (RISE)",
            "업체명": "베라정보기술 서울지사",
            "구매요청액": "7,500,000원",
            "요청분석일자": "Tue Nov 10 2026 09:30:00 GMT+0900",
        },
        # 3) 과거건 3: ISO UTC 날짜, 동일 업체 법인명 표기
        {
            "구매요구번호": "202611200005",
            "과제번호": "2026-0123-01",
            "업체명": "주식회사 베라정보기술",
            "사업자번호": "214-86-85034",
            "구매요청액": 5000000,
            "요청분석일자": "2026-11-20T16:30:00.000Z",
        },
        # 제외 1: 현재 진행 중인 동일 구매요구번호 (이중 합산 방지)
        {
            "구매요구번호": "202611240009",
            "과제번호": "2026-0123-01",
            "업체명": "(주)베라정보기술",
            "사업자번호": "214-86-85034",
            "구매요청액": "4,500,000원",
            "요청분석일자": "2026-11-24 10:00:00",
        },
        # 제외 2: 1개월(31일) 초과 과거건
        {
            "구매요구번호": "202610100001",
            "과제번호": "2026-0123-01",
            "업체명": "(주)베라정보기술",
            "사업자번호": "214-86-85034",
            "구매요청액": "15,000,000원",
            "요청분석일자": "2026-10-10 10:00:00",
        },
        # 제외 3: 다른 과제번호
        {
            "구매요구번호": "202611150002",
            "과제번호": "2026-9999-01",
            "업체명": "(주)베라정보기술",
            "사업자번호": "214-86-85034",
            "구매요청액": "9,000,000원",
            "요청분석일자": "2026-11-15 10:00:00",
        },
        # 제외 4: 다른 업체 (유효한 타 사업자번호)
        {
            "구매요구번호": "202611180004",
            "과제번호": "2026-0123-01",
            "업체명": "루미컴퓨터",
            "사업자번호": "162-81-01174",
            "구매요청액": "12,000,000원",
            "요청분석일자": "2026-11-18 10:00:00",
        },
    ]

    # 현재 요청액 4,500,000원 -> 기존 3건(6,000,000 + 7,500,000 + 5,000,000 = 18,500,000) + 4,500,000 = 23,000,000원 (2,200만원 초과 -> 반려!)
    res_over = evaluate_split_procurement_risk(
        records=records,
        project_no="2026-0123-01",
        vendor_name="(주)베라정보기술",
        vendor_biz="214-86-85034",
        current_req_no="202611240009",
        current_amt=4_500_000,
        today=today,
    )
    assert [m["req_no"] for m in res_over["matches"]] == ["202611020001", "202611100003", "202611200005"]
    assert res_over["past_total"] == 18_500_000
    assert res_over["combined_total"] == 23_000_000
    assert res_over["is_over_limit"] is True
    assert res_over["reject_reason"] is not None
    assert "2,200만 원 초과" in res_over["reject_reason"]
    for req_no in ("202611020001", "202611100003", "202611200005"):
        assert req_no in res_over["reject_reason"]
        assert req_no in res_over["warn_msgs"][0]
    assert "23,000,000원" in res_over["reject_reason"]

    # 경계값: 현재 요청액 3,500,000원 -> 누적 정확히 22,000,000원 (초과 아님 -> 반려 사유 없음, 3건 모두 경고는 유지)
    res_exact = evaluate_split_procurement_risk(
        records=records,
        project_no="2026-0123-01",
        vendor_name="(주)베라정보기술",
        vendor_biz="214-86-85034",
        current_req_no="202611240009",
        current_amt=3_500_000,
        today=today,
    )
    assert len(res_exact["matches"]) == 3
    assert res_exact["combined_total"] == 22_000_000
    assert res_exact["is_over_limit"] is False
    assert res_exact["reject_reason"] is None


def test_merge_db_records_preserves_fields_across_duplicates_and_local_cache():
    sheet_rows = [
        # 최초 저장 행 (요청분석일자, 사업자번호 보유)
        {
            "구매요구번호": "202611050001.0",
            "과제번호": "2026-0123-01",
            "업체명": "(주)베라정보기술",
            "사업자번호": "214-86-85034",
            "구매요청액": "5,000,000원",
            "요청분석일자": "2026-11-05 11:00:00",
        },
        # 대시보드 수정 등으로 재저장된 최신 행 (금액 변경, 요청분석일자/사업자번호 공란)
        {
            "구매요구번호": "202611050001",
            "과제번호": "2026-0123-01",
            "업체명": "(주)베라정보기술",
            "사업자번호": "",
            "구매요청액": "8,000,000원",
            "요청분석일자": "",
        },
    ]
    local_cache = {
        "202611120002": {
            "meta": {"과제번호": "2026-0123-01", "업체명": "베라정보기술", "구매요청액": "4,000,000원"},
            "raw": {"ai_res": {"사업자번호": "214-86-85034"}},
        }
    }
    merged = merge_db_records(sheet_rows, local_cache)
    by_req = {r["구매요구번호"]: r for r in merged}
    assert set(by_req.keys()) == {"202611050001", "202611120002"}
    assert by_req["202611050001"]["구매요청액"] == "8,000,000원"
    assert by_req["202611050001"]["요청분석일자"] == "2026-11-05 11:00:00"
    assert by_req["202611050001"]["사업자번호"] == "214-86-85034"
    assert by_req["202611120002"]["사업자번호"] == "214-86-85034"


def test_vendor_matching_avoids_false_positives():
    # 짧은 2글자 일반 단어가 다른 회사명에 포함된다고 동일 업체로 오탐하지 않음
    assert is_same_vendor_record("한국", "", "한국전자통신", "") is False
    # 서로 다른 유효한 10자리 사업자번호를 가진 별개 법인은 부분 상호 겹침으로 오탐하지 않음
    assert is_same_vendor_record("베라정보기술", "214-86-85034", "베라정보기술코리아", "162-81-01174") is False
    # 동일 법인 표기 변형은 정상 매칭
    assert is_same_vendor_record("주식회사 베라정보기술", "", "베라정보기술 Co., Ltd.", "") is True
    assert is_same_vendor_record("JSC(제이에스씨)", "", "제이에스씨", "") is True


def test_compute_quote_expiry_relative_notes_and_edge_cases():
    # 1. 하단 비고에 숨어 있는 문장형 유효기간 자동 탐색 + 계산
    r1 = compute_quote_expiry(
        "2026-11-20",
        "",
        notes_text="1. 납기: 발주 후 2주\n2. 본 견적서는 이날로부터 15일간 유효합니다.\n3. 부가세 별도",
    )
    assert r1["expiry_date"] == "2026-12-05"
    assert "15일" in r1["source_text"]

    # 2. 기준일 + 상대 기간이 함께 적힌 문장 (기준일을 만료일로 오인하던 버그 방지)
    r2 = compute_quote_expiry("2026-11-25", "2026.11.20로부터 15일간 유효합니다")
    assert r2["expiry_date"] == "2026-12-05"

    # 3. 문장 내 '없음' 포함 시 무기한으로 오판하지 않음
    r3 = compute_quote_expiry("2026-11-20", "발행일로부터 15일간 유효 (변동 없음)")
    assert r3["expiry_date"] == "2026-12-05"

    # 4. 한글 구어/영업일/당일/구간/월말/영문 표현
    assert compute_quote_expiry("2026-11-20", "견적일로부터 일주일간 유효")["expiry_date"] == "2026-11-27"
    assert compute_quote_expiry("2026-11-20", "보름간 유효")["expiry_date"] == "2026-12-05"
    assert compute_quote_expiry("2026-11-20", "발행일로부터 10영업일")["expiry_date"] == "2026-12-04"
    assert compute_quote_expiry("2026-11-20", "견적 당일 유효")["expiry_date"] == "2026-11-20"
    assert compute_quote_expiry("2026-11-20", "2026-11-20 ~ 2026-12-10")["expiry_date"] == "2026-12-10"
    assert compute_quote_expiry("2026-11-20", "2026년 12월 말까지")["expiry_date"] == "2026-12-31"
    assert compute_quote_expiry("2026-11-20", "12/15까지")["expiry_date"] == "2026-12-15"
    assert compute_quote_expiry("2026-11-20", "Valid for 30 days from quote date")["expiry_date"] == "2026-12-20"
    assert compute_quote_expiry("2026-11-20", "Valid until Dec 15, 2026")["expiry_date"] == "2026-12-15"

    # 5. 문서 어디에도 유효기간 언급 없을 때만 무기한
    r_none = compute_quote_expiry("2026-11-20", "", notes_text="납기 2주, 설치비 포함")
    assert r_none["expiry_date"] == "무기한"
    assert r_none["is_indefinite"] is True


def test_resolve_quote_vat_and_total():
    # 부가세 별도 -> 10% 자동 가산
    v1 = resolve_quote_vat_and_total(supply=10_000_000, vat=0, total=10_000_000, vat_status_str="별도")
    assert v1["vat_status"] == "별도"
    assert v1["vat_added"] is True
    assert v1["added_vat_amt"] == 1_000_000
    assert v1["final_total"] == 11_000_000

    # 부가세별도여부 칸은 비었으나 비고 원문에 VAT 별도 기재 -> 자동 감지 및 가산
    v2 = resolve_quote_vat_and_total(
        supply=5_000_000, vat=0, total=5_000_000, vat_status_str="", notes_text="※ 상기 금액은 VAT 별도입니다."
    )
    assert v2["vat_added"] is True
    assert v2["final_total"] == 5_500_000

    # 설치비 별도 + 부가세 포함 -> 부가세 중복 가산 금지!
    v3 = resolve_quote_vat_and_total(
        supply=10_000_000, vat=0, total=11_000_000, vat_status_str="", notes_text="부가세 포함 / 설치비 별도"
    )
    assert v3["vat_status"] == "포함"
    assert v3["vat_added"] is False
    assert v3["final_total"] == 11_000_000

    # 면세/영세 -> 10% 가산 금지
    v4 = resolve_quote_vat_and_total(supply=3_000_000, vat=0, total=3_000_000, vat_status_str="면세")
    assert v4["vat_status"] == "면세/영세"
    assert v4["vat_added"] is False
    assert v4["final_total"] == 3_000_000


def test_analyze_quote_contract_caveats():
    today = datetime.date(2026, 11, 25)
    assert estimate_delivery_date("발주 후 4~6주", today=today) == datetime.date(2027, 1, 6)

    ai_sample = {
        "납기조건": "발주 후 4~6주 소요 (해외직수입)",
        "결제조건": "계약 시 선금 50%, 납품 후 잔금 50%",
        "금액변동조건": "환율 변동 시 단가 재견적 / 운송비 별도",
        "부가세별도여부": "별도",
        "부가세자동가산여부": True,
        "표기총금액": 10_000_000,
        "가산부가세액": 1_000_000,
        "총금액": 11_000_000,
        "계약특이사항_목록": ["주문제작 품목으로 발주 후 취소/반품 불가", "무상 A/S 1년"],
        "비고_원문": "1. 발주 후 4~6주 소요\n2. 선금 50%\n3. 부가세 별도",
    }
    res = analyze_quote_contract_caveats(ai_sample, project_end_str="2026-12-31", today=today)
    alerts_joined = "\n".join(res["alerts"])
    details_joined = "\n".join(res["details"])
    assert "부가세 별도" in alerts_joined and "11,000,000원" in alerts_joined
    assert "선금" in alerts_joined
    assert "금액 변동" in alerts_joined
    assert "과제 종료일 초과 위험" in alerts_joined
    assert "취소/반품 불가" in details_joined
    assert "무상 A/S 1년" in details_joined

    # 부정 표현('선금 없음', '추가비용 없음')은 오탐하지 않음
    safe_ai = {
        "납기조건": "발주 후 5일 이내",
        "결제조건": "선금 없음, 납품 검수 후 후불",
        "금액변동조건": "추가비용 없음",
        "계약특이사항_목록": ["무상 보증 1년"],
        "비고_원문": "선금 없음. 추가비용 없음.",
    }
    res_safe = analyze_quote_contract_caveats(safe_ai, project_end_str="2026-12-31", today=today)
    assert res_safe["alerts"] == []
    assert any("무상 보증 1년" in d for d in res_safe["details"])


def test_recipient_typo_vs_reject_classification():
    # 정상 통과
    assert classify_sejong_iacf_recipient("세종대학교 산학협력단") == "pass"
    assert classify_sejong_iacf_recipient("Sejong University Industry-Academy Cooperation Foundation") == "pass"
    # 단순 오기 -> 반려가 아니라 육안 확인('typo')
    assert classify_sejong_iacf_recipient("세종대학교 산학렵혁단 귀중") == "typo"
    assert classify_sejong_iacf_recipient("세종대학교 산학협럭단") == "typo"
    assert classify_sejong_iacf_recipient("Sejong University Indsutry-Academy Coperation Foundation") == "typo"
    # 본교 단독 / 타 기관 / 미기재 -> 명확한 반려('reject') 유지
    assert classify_sejong_iacf_recipient("세종대학교") == "reject"
    assert classify_sejong_iacf_recipient("Sejong University") == "reject"
    assert classify_sejong_iacf_recipient("서울대학교 산학협력단") == "reject"
    assert classify_sejong_iacf_recipient("") == "reject"


def test_overseas_foreign_currency_quote_and_terms():
    assert normalize_currency_code("US $") == "USD"
    assert normalize_currency_code("EUR") == "EUR"
    assert parse_decimal_amount("$2,547.05") == 2547.05
    assert format_quote_amount(2547.05, "USD") == "USD 2,547.05"
    assert format_quote_amount(9680000, "KRW") == "9,680,000원"

    # 해외 외화 견적은 소수점 보존 + 국내 부가세 10% 미가산
    fx_res = resolve_quote_vat_and_total(
        supply=2547.05, vat=0, total=2547.05, vat_status_str="", currency="USD", is_overseas=True
    )
    assert fx_res["is_overseas"] is True
    assert fx_res["currency"] == "USD"
    assert fx_res["final_total"] == 2547.05
    assert fx_res["vat_added"] is False

    # Reaction Biology Corp. 실제 영문 약관(공급사 약관 우선 + 재시험 추가비용) 감지
    rbc_ai = {
        "통화": "USD",
        "해외업체여부": True,
        "총금액": 2547.05,
        "금액변동조건": "재시험 요청 시 신규 견적 및 추가 비용 발생",
        "계약특이사항_목록": ["공급사 표준 약관 우선 적용 및 발주처 조건 무효"],
        "비고_원문": (
            "THIS ORDER IS GOVERNED BY THE TERMS AND CONDITIONS AVAILABLE AT http://example.com; "
            "ANY NEW OR DIFFERENT TERMS OR CONDITIONS PROVIDED BY PURCHASER SHALL HAVE NO EFFECT. "
            "RETEST REQUESTS WILL REQUIRE A NEW QUOTATION AND ADDITIONAL PAYMENT."
        ),
    }
    caveats = analyze_quote_contract_caveats(rbc_ai)
    alerts_txt = "\n".join(caveats["alerts"])
    details_txt = "\n".join(caveats["details"])
    assert "USD 2,547.05" in details_txt
    assert "최종 금액 변동" in alerts_txt
    assert "공급사 일방 약관" in alerts_txt


def test_split_procurement_two_month_alert_vs_one_month_opinion_by_analyzed_date():
    today = datetime.date(2026, 12, 2)
    records = [
        # 1) 1개월 이내(31일 경계): 분석일 2026-11-01 (31일 전) -> 결재의견 + 경고알람 둘 다 포함
        {
            "구매요구번호": "202611010001",
            "과제번호": "2026-0555-01",
            "업체명": "(주)테스트사이언스",
            "사업자번호": "214-86-85034",
            "구매요청액": "5,000,000원",
            "요청분석일자": "2026-11-01 10:00:00",
        },
        # 2) 임시저장 후 1달 넘게 지나서 상신·분석된 건! 구매요구번호는 9/20(73일 전)이지만 분석일은 11/25(7일 전) -> 1개월 이내(결재의견 포함)!
        {
            "구매요구번호": "202609200002",
            "과제번호": "2026-0555-01",
            "업체명": "(주)테스트사이언스",
            "사업자번호": "214-86-85034",
            "구매요청액": "6,000,000원",
            "요청분석일자": "2026-11-25 15:00:00",
        },
        # 3) 1~2개월 이내(32일 경계): 분석일 2026-10-31 (32일 전) -> 경고알람만 포함 (결재의견 제외)
        {
            "구매요구번호": "202610310003",
            "과제번호": "2026-0555-01",
            "업체명": "(주)테스트사이언스",
            "사업자번호": "214-86-85034",
            "구매요청액": "10,000,000원",
            "요청분석일자": "2026-10-31 09:00:00",
        },
        # 4) 2개월(62일) 경계: 분석일 2026-10-01 (62일 전) -> 경고알람만 포함
        {
            "구매요구번호": "202610010004",
            "과제번호": "2026-0555-01",
            "업체명": "(주)테스트사이언스",
            "사업자번호": "214-86-85034",
            "구매요청액": "4,000,000원",
            "요청분석일자": "2026-10-01 09:00:00",
        },
        # 5) 2개월(62일) 초과(63일 전): 분석일 2026-09-30 -> 경고알람·결재의견 모두 제외
        {
            "구매요구번호": "202609300005",
            "과제번호": "2026-0555-01",
            "업체명": "(주)테스트사이언스",
            "사업자번호": "214-86-85034",
            "구매요청액": "9,000,000원",
            "요청분석일자": "2026-09-30 09:00:00",
        },
    ]

    # Case A: 혼합(1개월 2건 + 1~2개월 2건) / 현재건도 임시저장 후 1달 뒤 상신(구매요구번호 202610150099, 오늘 분석)
    # - 1개월 누적: (5M + 6M) + 3M = 14M (반려 X, 결재의견엔 202611010001·202609200002만 표기!)
    # - 2개월 누적: (5M + 6M + 10M + 4M) + 3M = 28M (>22M 경고 강조!)
    res_mixed = evaluate_split_procurement_risk(
        records=records,
        project_no="2026-0555-01",
        vendor_name="(주)테스트사이언스",
        vendor_biz="214-86-85034",
        current_req_no="202610150099",
        current_amt=3_000_000,
        today=today,
    )
    assert res_mixed["anchor_date"] == "2026-12-02"
    assert [m["req_no"] for m in res_mixed["matches"]] == ["202611010001", "202609200002"]
    assert [m["req_no"] for m in res_mixed["extended_matches"]] == ["202610010004", "202610310003"]
    assert [m["req_no"] for m in res_mixed["alert_matches"]] == [
        "202610010004", "202610310003", "202611010001", "202609200002"
    ]
    assert res_mixed["combined_total"] == 14_000_000
    assert res_mixed["combined_total_2m"] == 28_000_000
    assert res_mixed["is_over_limit"] is False
    assert res_mixed["is_over_limit_2m"] is True
    assert res_mixed["reject_reason"] is None
    assert len(res_mixed["warn_msgs"]) == 1
    assert "202611010001" in res_mixed["warn_msgs"][0]
    assert "202609200002" in res_mixed["warn_msgs"][0]
    assert "202610310003" not in res_mixed["warn_msgs"][0]
    assert "202610010004" not in res_mixed["warn_msgs"][0]

    # Case B: 1~2개월 건만 존재(1개월 건 없음) + 2개월 누적 2,200만 원 초과 -> 경고알람만 뜨고 결재의견·반려는 비어있어야 함
    records_2m_only = [records[2], records[3], records[4]]
    res_2m_only = evaluate_split_procurement_risk(
        records=records_2m_only,
        project_no="2026-0555-01",
        vendor_name="(주)테스트사이언스",
        vendor_biz="214-86-85034",
        current_req_no="202612020001",
        current_amt=9_000_000,
        today=today,
    )
    assert res_2m_only["matches"] == []
    assert [m["req_no"] for m in res_2m_only["extended_matches"]] == ["202610010004", "202610310003"]
    assert [m["req_no"] for m in res_2m_only["alert_matches"]] == ["202610010004", "202610310003"]
    assert res_2m_only["warn_msgs"] == []
    assert res_2m_only["reject_reason"] is None
    assert res_2m_only["is_over_limit"] is False
    assert res_2m_only["combined_total_2m"] == 23_000_000
    assert res_2m_only["is_over_limit_2m"] is True

    # Case C: 요청분석일자가 비어 있는 과거 DB 행은 구매요구번호 날짜로 안전하게 폴백
    res_fallback = evaluate_split_procurement_risk(
        records=[
            {
                "구매요구번호": "202611150009",
                "과제번호": "2026-0555-01",
                "업체명": "(주)테스트사이언스",
                "사업자번호": "214-86-85034",
                "구매요청액": "4,000,000원",
                "요청분석일자": "",
            },
            {
                "구매요구번호": "202610150001",
                "과제번호": "2026-0555-01",
                "업체명": "(주)테스트사이언스",
                "사업자번호": "214-86-85034",
                "구매요청액": "3,000,000원",
                "요청분석일자": "",
            },
        ],
        project_no="2026-0555-01",
        vendor_name="(주)테스트사이언스",
        vendor_biz="214-86-85034",
        current_req_no="202612020001",
        current_amt=2_000_000,
        today=today,
    )
    assert [m["req_no"] for m in res_fallback["matches"]] == ["202611150009"]
    assert res_fallback["matches"][0]["date_source"] == "req_no"
    assert [m["req_no"] for m in res_fallback["extended_matches"]] == ["202610150001"]
    assert res_fallback["combined_total"] == 6_000_000
    assert res_fallback["combined_total_2m"] == 9_000_000


def test_split_procurement_uses_notion_contract_date_amount_and_skips_cancelled():
    today = datetime.date(2026, 12, 10)
    records = [
        # 1) 노션 동기화 건: 분석일은 11/5(35일 전 -> 1~2m)이지만 실제 계약일(결의완료일)은 11/20(20일 전 -> 1m!) + 확정 계약금액 우선!
        {
            "구매요구번호": "202611010001",
            "과제번호": "2026-0700-01",
            "업체명": "(주)노션테스트",
            "사업자번호": "214-86-85034",
            "구매요청액": "15,000,000원",
            "계약번호": "20261120003",
            "계약금액": "14,000,000원",
            "결의완료일": "2026-11-20",
            "요청분석일자": "2026-11-05 09:00:00",
            "업무단계": "발주/계약",
        },
        # 2) 구매취소 건: 1개월 이내지만 취소된 건이므로 분할발주 합산에서 자동 제외!
        {
            "구매요구번호": "202612010002",
            "과제번호": "2026-0700-01",
            "업체명": "(주)노션테스트",
            "사업자번호": "214-86-85034",
            "구매요청액": "12,000,000원",
            "요청분석일자": "2026-12-01 09:00:00",
            "업무단계": "구매취소, 아카이브",
        },
    ]
    res = evaluate_split_procurement_risk(
        records=records,
        project_no="2026-0700-01",
        vendor_name="(주)노션테스트",
        vendor_biz="214-86-85034",
        current_req_no="202612100001",
        current_amt=9_000_000,
        today=today,
    )
    # 취소건(12M)은 제외, 노션 계약건(14M) + 현재건(9M) = 23M (>22M -> 반려!)
    assert [m["req_no"] for m in res["matches"]] == ["202611010001"]
    assert res["matches"][0]["date"] == "2026-11-20"
    assert res["matches"][0]["date_source"] == "contract_date"
    assert res["matches"][0]["amt"] == 14_000_000
    assert res["combined_total"] == 23_000_000
    assert res["is_over_limit"] is True


def test_safety_center_two_staff_selection_and_autodetect():
    # 1. 대학안전관리센터 감지 (김수동 / 김영세 모두 인식)
    assert is_safety_center_case("과제담당자 대학안전관리센터") is True
    assert is_safety_center_case("관리기관 김영세") is True
    assert is_safety_center_case("과제담당자 김수동") is True
    assert is_safety_center_case("컴퓨터공학과 홍길동") is False

    # 2. 등록 담당자명 판별
    assert is_safety_center_staff_name("김수동 선생님") is True
    assert is_safety_center_staff_name("김영세 선생님") is True
    assert is_safety_center_staff_name("홍길동") is False

    # 3. 기본값(김수동 선생님) 및 명시 선택(김영세 선생님)
    s_default = get_safety_center_staff(None, "과제담당자 대학안전관리센터")
    assert s_default["pi_name"] == "김수동 선생님"
    assert s_default["pi_phone"] == "02-3408-4081"
    assert s_default["pi_email"] == "sudong_kim@sejong.ac.kr"

    s_sel = get_safety_center_staff("김영세 선생님")
    assert s_sel["pi_name"] == "김영세 선생님"
    assert s_sel["pi_dept"] == "대학안전관리센터"
    assert s_sel["pi_phone"] == "02-3408-3564"
    assert s_sel["pi_email"] == "ysekim@sejong.ac.kr"
    assert s_sel["pi_formatted"] == "김영세 선생님 / 02-3408-3564 / ysekim@sejong.ac.kr"

    # 4. ERP 텍스트에 김영세/이메일/내선 언급 시 자동 선택
    s_auto = get_safety_center_staff(None, "과제담당자 대학안전관리센터 김영세 ysekim@sejong.ac.kr")
    assert s_auto["pi_name"] == "김영세 선생님"
    assert s_auto["pi_phone"] == "02-3408-3564"






