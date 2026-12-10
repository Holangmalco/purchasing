"""local_tools/notion_sync.py 파서 및 안전한 구글 시트 차분 동기화 단위 테스트."""

import datetime
import pathlib
import sys
import zipfile

_ROOT = pathlib.Path(__file__).resolve().parent.parent
if str(_ROOT) not in sys.path:
    sys.path.insert(0, str(_ROOT))

from local_tools.notion_sync import (
    clean_notion_contract_no,
    clean_notion_date,
    clean_notion_krw,
    parse_notion_export,
    parse_notion_md_body,
    plan_sheet_sync,
)


def test_clean_notion_helpers():
    assert clean_notion_date("2026년 12월 7일") == "2026-12-07"
    assert clean_notion_date("2026년 10월 28일 오후 2:11", with_time=True) == "2026-10-28 14:11:00"
    assert clean_notion_date("2026년 10월 28일 오전 9:05", with_time=True) == "2026-10-28 09:05:00"
    assert clean_notion_krw("₩12,800,000") == "12,800,000원"
    assert clean_notion_krw("₩0") == ""
    assert clean_notion_contract_no("20261202004.0") == "20261202004"


def test_parse_notion_md_body_strips_properties_and_attachments():
    md_text = (
        "# 202610230005\n\n"
        "업무단계: 아카이브\n"
        "과제번호: 2026-0148-01\n"
        "메모: -물품내역\n"
        "1) 물품등록여부 : 아니오 -> 예\n"
        "생성 일시: 2026년 10월 26일 오후 2:11\n"
        "추가조치: No\n\n"
        "[사업자등록증_(주)원퓨트.pdf](%EC%82%AC%EC%97%85.pdf)\n\n"
        "[통장사본.png](bank.png)\n\n"
        "실사용자 : 홍길동 조교수 / 010-1234-5678 / [hong@sejong.ac.kr](mailto:hong@sejong.ac.kr)\n\n"
        "업체담당자 박연현 / 010-2252-0266 / \n"
        "yhpark@onepute.com\n\n"
        "자산관리번호 : 20260407840000100001\n"
    )
    parsed = parse_notion_md_body(md_text)
    assert parsed["req_no"] == "202610230005"
    assert parsed["user_contact"] == "홍길동 조교수 / 010-1234-5678 / hong@sejong.ac.kr"
    assert parsed["vendor_contact"] == "박연현 / 010-2252-0266 / yhpark@onepute.com"
    assert "사업자등록증" not in parsed["bottom_note"]
    assert "물품등록여부" not in parsed["bottom_note"]
    assert "자산관리번호 : 20260407840000100001" in parsed["bottom_note"]


def test_parse_notion_export_zip_and_plan_sync_preserves_existing_raw_data(tmp_path):
    csv_content = (
        "구매요청번호,과제번호,협력사명,구매요청액,계약번호,계약금액,계약금액(해외),발주요청일,계약기한,결의완료일,업무단계,연구책임자,학과(부서),생성일시,최종편집일시,메모\n"
        '202611230004,2026-0581-01,Reaction Biology Corp.,"₩13,000,000",20261202004,"₩12,800,000","$9,077.40",2026년 12월 3일,2026년 12월 31일,2026년 12월 2일,발주/계약,박황서,바이오융합공학과,2026년 11월 25일 오전 10:00,2026년 12월 7일 오후 2:00,해외송금건\n'
        '202612070001,2022-0401-02,케이투엠플러스,"₩2,178,000",,,,2026년 12월 8일,2026년 12월 20일,,접수완료,김용선,물리학과,2026년 12월 7일 오후 3:35,2026년 12월 7일 오후 4:14,\n'
        '취-2026-0001,2026-0001-01,취득상사,"₩500,000",,,,,,,아카이브,김교수,화학과,2026년 12월 1일 오전 9:00,2026년 12월 1일 오전 9:00,\n'
    )
    md_content = (
        "# 202611230004\n\n"
        "업무단계: 발주/계약\n"
        "추가조치: No\n\n"
        "실사용자 박황서 / 02-3408-0000 / hspark@sejong.ac.kr\n\n"
        "업체담당자 John Doe / 1-610-722-0247 / [sales@rbc.com](mailto:sales@rbc.com)\n"
    )
    zip_path = tmp_path / "notion_export.zip"
    with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("구매 검수 총괄 DB abc_all.csv", ("\ufeff" + csv_content).encode("utf-8"))
        zf.writestr("202611230004 abc123.md", md_content.encode("utf-8"))

    records = parse_notion_export(zip_path, lookback_days=90, today=datetime.date(2026, 12, 10))
    # 취득신고(취-2026-0001)는 구매요구번호가 아니므로 제외, 유효 2건만 추출
    assert [r["구매요구번호"] for r in records] == ["202611230004", "202612070001"]
    r0 = records[0]
    assert r0["계약번호"] == "20261202004"
    assert r0["계약금액"] == "12,800,000원"
    assert r0["계약금액(해외)"] == "$9,077.40"
    assert r0["발주요청일"] == "2026-12-03"
    assert r0["계약기한"] == "2026-12-31"
    assert r0["결의완료일"] == "2026-12-02"
    assert r0["업체담당자정보"] == "John Doe / 1-610-722-0247 / sales@rbc.com"
    assert "John Doe" in r0["노션비고"]

    # 기존 시트 행(Raw_data, 사업자번호, 상세 연구책임자정보 보유)과 안전 병합 검증
    existing_sheet = [
        {
            "요청분석일자": "2026-11-25 11:00:00",
            "구매요구번호": "202611230004",
            "과제번호": "2026-0581-01",
            "업체명": "Reaction Biology Corp.",
            "사업자번호": "해외업체",
            "연구책임자정보": "박황서 / 생명과학대학 / 바이오융합공학과 / 02-3408-0000 / hspark@sejong.ac.kr",
            "구매요청액": "13,000,000원",
            "Raw_data": '{"ai_res":{"총금액":"9077.40"}}',
        }
    ]
    plan = plan_sheet_sync(records, existing_sheet, update_existing_only=False)
    assert len(plan["updates"]) == 1
    assert len(plan["inserts"]) == 1
    upd_payload = plan["updates"][0]["payload"]
    # 기존 상세 데이터 보존 확인!
    assert upd_payload["Raw_data"] == '{"ai_res":{"총금액":"9077.40"}}'
    assert upd_payload["요청분석일자"] == "2026-11-25 11:00:00"
    assert "생명과학대학" in upd_payload["연구책임자정보"]
    # 노션 확정 필드 업데이트 확인!
    assert upd_payload["계약번호"] == "20261202004"
    assert upd_payload["계약금액"] == "12,800,000원"
    assert upd_payload["계약금액(해외)"] == "$9,077.40"
    assert upd_payload["발주요청일"] == "2026-12-03"
    assert upd_payload["계약기한"] == "2026-12-31"
    assert upd_payload["업체담당자정보"] == "John Doe / 1-610-722-0247 / sales@rbc.com"

    # 동일 데이터로 재실행 시 변경 없음(0 updates, 0 inserts) 멱등성 확인!
    after_sheet = [upd_payload, plan["inserts"][0]["payload"]]
    plan_again = plan_sheet_sync(records, after_sheet, update_existing_only=False)
    assert plan_again["updates"] == []
    assert plan_again["inserts"] == []
    assert plan_again["skipped"] == 2
