"""구매 업무 보조 Streamlit 앱 내 '📊 지출결의서 엑셀정리' 화면 모듈."""

from __future__ import annotations

from io import BytesIO
import os
from pathlib import Path
import zipfile

import openpyxl
import pandas as pd
import streamlit as st

from expense_converter import (
    DEFAULT_BUDGET_SPECS,
    ExpenseItem,
    ParsedExpensePDF,
    export_parsed_to_bytes,
    load_budget_code_map,
    merge_parsed_by_budget_code,
    parse_exp_pdf_detailed,
    resolve_template_bytes,
)


def _safe_filename(name: str) -> str:
    return "".join(ch if ch not in r'\/:*?"<>|' else "_" for ch in name).strip()


def _format_budget_option(code: int | None, code_to_name: dict[int, str]) -> str:
    if code is None:
        return "미분류 (양식 기본 문구 유지)"
    name = code_to_name.get(code) or DEFAULT_BUDGET_SPECS.get(code, ("기타", "", ""))[0]
    return f"{code} ({name})"


def _items_to_dataframe(items: list[ExpenseItem]) -> pd.DataFrame:
    rows = []
    for idx, it in enumerate(items, start=1):
        source_badge = "카드전표 대조" if it.vendor_source == "card_slip" else "줄바꿈 정제"
        rows.append(
            {
                "순번": idx,
                "증빙일자": it.date,
                "사용금액": it.amount,
                "품목": it.desc,
                "사용처": it.vendor,
                "사용인": it.person,
                "지출인": it.person,
                "거래처 출처": source_badge,
                "원본 거래처": it.raw_vendor or it.vendor,
            }
        )
    return pd.DataFrame(rows)


def _dataframe_to_items(df: pd.DataFrame) -> list[ExpenseItem]:
    items: list[ExpenseItem] = []
    for idx, row in enumerate(df.to_dict(orient="records"), start=1):
        if pd.isna(row.get("증빙일자")) or pd.isna(row.get("사용금액")):
            continue
        items.append(
            ExpenseItem(
                seq=idx,
                date=int(row["증빙일자"]),
                amount=int(row["사용금액"]),
                desc="" if pd.isna(row.get("품목")) else str(row["품목"]),
                vendor="" if pd.isna(row.get("사용처")) else str(row["사용처"]),
                person="" if pd.isna(row.get("사용인")) else str(row["사용인"]),
            )
        )
    return items


def render_expense_converter_page() -> None:
    """'📊 지출결의서 엑셀정리' Streamlit 화면을 렌더링합니다."""
    st.caption(
        "세종대 산학협력단 지출결의서 PDF의 '지급명세서'를 추출하고 뒷장 '카드매출전표' 가맹점명과 대조한 뒤, "
        "기존 엑셀 양식의 서식·병합셀·합계 수식을 유지한 채 비목별로 자동 저장합니다."
    )

    is_windows_local = os.name == "nt"

    # 1. 엑셀 양식 & 저장 옵션 카드
    with st.container(border=True):
        c_tpl, c_opt = st.columns([3, 2])
        with c_tpl:
            st.markdown("#### 📑 1. 엑셀 양식 파일")
            uploaded_template = st.file_uploader(
                "기존 엑셀 양식 업로드 (.xlsx, 미업로드 시 기본 양식 자동 적용)",
                type=["xlsx"],
                key="exp_template_uploader",
            )
            if uploaded_template is not None:
                template_bytes = uploaded_template.getvalue()
                template_label = f"업로드 양식 사용: {uploaded_template.name}"
            else:
                template_bytes, found_label = resolve_template_bytes()
                template_label = f"기본 양식 사용: {found_label}"
            st.info(template_label)

        with c_opt:
            st.markdown("#### ⚙️ 2. 저장 옵션")
            output_mode = st.radio(
                "엑셀 생성 방식",
                options=["PDF별 개별 생성", "동일 비목코드별 취합 생성"],
                index=0,
                key="exp_output_mode",
            )
            sort_by_date = st.checkbox(
                "비목 취합 시 증빙일자순 정렬",
                value=True,
                disabled=(output_mode != "동일 비목코드별 취합 생성"),
                key="exp_sort_by_date",
            )

    wb_meta = openpyxl.load_workbook(BytesIO(template_bytes), read_only=True, data_only=True)
    code_map, name_to_code = load_budget_code_map(wb_meta)
    wb_meta.close()
    code_to_name = {code: name for name, code in name_to_code.items()}

    with st.expander("📋 비목코드별 제목·하단 문구 매핑 확인", expanded=False):
        mapping_df = pd.DataFrame(
            [
                {
                    "비목코드": code,
                    "비목명": code_to_name.get(code, ""),
                    "상단 제목(A1)": title,
                    "하단 문구(D열)": footer.replace("\n", " / "),
                }
                for code, (title, footer) in sorted(code_map.items())
            ]
        )
        st.dataframe(mapping_df, hide_index=True, width="stretch")

    # 2. PDF 입력 영역 (업로드 / Windows 로컬 폴더)
    pdf_inputs: list[tuple[str, bytes]] = []
    local_save_dir = ""

    with st.container(border=True):
        st.markdown("#### 📥 3. 지출결의서 PDF 입력")
        input_choices = (
            ["📤 PDF 파일 업로드", "📁 로컬 폴더에서 불러오기"]
            if is_windows_local
            else ["📤 PDF 파일 업로드"]
        )
        input_mode = st.radio(
            "PDF 입력 방식",
            options=input_choices,
            horizontal=True,
            key="exp_input_mode",
        )

        if input_mode == "📤 PDF 파일 업로드":
            uploaded_pdfs = st.file_uploader(
                "지출결의서 PDF 파일을 선택하세요 (여러 개 동시 선택 가능)",
                type=["pdf"],
                accept_multiple_files=True,
                key="exp_pdf_uploader",
            )
            if uploaded_pdfs:
                for f in uploaded_pdfs:
                    pdf_inputs.append((f.name, f.getvalue()))
        else:
            col_dir, col_rec = st.columns([4, 1])
            with col_dir:
                folder_str = st.text_input(
                    "지출결의서 PDF가 들어있는 로컬 폴더 경로",
                    placeholder=r"예: C:\Users\user\Desktop\지출결의서",
                    key="exp_local_folder",
                )
            with col_rec:
                recursive = st.checkbox("하위 폴더 포함", value=False, key="exp_local_recursive")

            local_save_dir = st.text_input(
                "결과 엑셀 로컬 저장 폴더 (선택 — 입력 시 폴더에 직접 저장 버튼 활성화)",
                placeholder=r"예: C:\Users\user\Desktop\지출결의서\엑셀결과",
                key="exp_local_save_dir",
            )

            if folder_str.strip():
                folder_path = Path(folder_str.strip())
                if folder_path.is_dir():
                    pattern = "**/*.pdf" if recursive else "*.pdf"
                    found = sorted(p for p in folder_path.glob(pattern) if p.is_file())
                    st.success(f"폴더에서 PDF {len(found)}건을 불러왔습니다.")
                    for p in found:
                        pdf_inputs.append((p.name, p.read_bytes()))
                else:
                    st.error(f"유효한 폴더 경로가 아닙니다: {folder_str}")

    if not pdf_inputs:
        return

    # 3. PDF 파싱
    parsed_list: list[ParsedExpensePDF] = []
    parse_errors: list[tuple[str, str]] = []

    with st.spinner(f"지출결의서 PDF {len(pdf_inputs)}건 분석 중..."):
        for name, data in pdf_inputs:
            try:
                parsed = parse_exp_pdf_detailed(
                    BytesIO(data),
                    source_name=name,
                    name_to_code=name_to_code,
                )
                parsed_list.append(parsed)
            except Exception as exc:
                parse_errors.append((name, str(exc)))

    for fname, err in parse_errors:
        st.error(f"**{fname}** 파싱 실패: {err}")

    if not parsed_list:
        return

    # 4. 요약 메트릭
    total_items_cnt = sum(len(p.items) for p in parsed_list)
    total_amount_sum = sum(p.calc_total for p in parsed_list)
    mismatch_cnt = sum(1 for p in parsed_list if not p.is_total_matched)
    slip_matched_cnt = sum(
        sum(1 for it in p.items if it.vendor_source == "card_slip") for p in parsed_list
    )

    m1, m2, m3, m4 = st.columns(4)
    m1.metric("분석 PDF", f"{len(parsed_list)}건")
    m2.metric("추출 지출내역", f"{total_items_cnt}건")
    m3.metric("총 사용금액", f"{total_amount_sum:,}원")
    m4.metric(
        "금액 검증 / 카드전표 대조",
        "전체 일치" if mismatch_cnt == 0 else f"불일치 {mismatch_cnt}건",
        delta=f"전표 대조 {slip_matched_cnt}/{total_items_cnt}건",
    )

    # 5. 출력 대상 구성
    targets: list[tuple[str, ParsedExpensePDF]] = []
    if output_mode == "동일 비목코드별 취합 생성":
        try:
            merged_map = merge_parsed_by_budget_code(parsed_list, sort_by_date=sort_by_date)
            for code, group_parsed in merged_map.items():
                b_name = code_to_name.get(code, "미분류") if code else "미분류"
                out_name = _safe_filename(f"지출내역_{b_name}_{code or '미분류'}.xlsx")
                targets.append((out_name, group_parsed))
        except AssertionError as exc:
            st.error(f"비목별 취합 중 합계 검증 오류가 발생했습니다: {exc}")
            return
    else:
        for parsed in parsed_list:
            stem = Path(parsed.source_name).stem
            b_name = code_to_name.get(parsed.budget_code, "미분류") if parsed.budget_code else "미분류"
            out_name = _safe_filename(f"{stem}_{b_name}.xlsx")
            targets.append((out_name, parsed))

    generated_files: dict[str, bytes] = {}
    budget_options: list[int | None] = [None] + sorted(code_map.keys())

    for idx, (out_name, parsed) in enumerate(targets):
        with st.container(border=True):
            header_col, select_col = st.columns([3, 2])
            with header_col:
                st.subheader(f"{idx + 1}. {parsed.source_name}")
                if parsed.is_total_matched:
                    st.success(
                        f"✅ 금액 검증 일치 — PDF 합계 {parsed.pdf_total:,}원 == 추출 합계 {parsed.calc_total:,}원"
                    )
                else:
                    st.error(
                        f"❌ 금액 검증 불일치 — PDF 합계 {parsed.pdf_total:,}원 vs 추출 합계 {parsed.calc_total:,}원"
                    )

            with select_col:
                default_idx = (
                    budget_options.index(parsed.budget_code)
                    if parsed.budget_code in budget_options
                    else 0
                )
                selected_code = st.selectbox(
                    "적용 비목코드",
                    options=budget_options,
                    index=default_idx,
                    format_func=lambda c: _format_budget_option(c, code_to_name),
                    key=f"exp_budget_select_{idx}_{out_name}",
                )

            if parsed.warnings:
                with st.expander(f"⚠️ 참고 및 대조 알림 ({len(parsed.warnings)}건)", expanded=False):
                    for w in parsed.warnings:
                        st.warning(w)

            if not parsed.items:
                st.warning("추출된 지출내역 행이 없어 엑셀을 생성할 수 없습니다.")
                continue

            df_orig = _items_to_dataframe(parsed.items)
            edited_df = st.data_editor(
                df_orig,
                width="stretch",
                hide_index=True,
                disabled=["순번", "지출인", "거래처 출처", "원본 거래처"],
                column_config={
                    "증빙일자": st.column_config.NumberColumn("증빙일자 (YYYYMMDD)", format="%d"),
                    "사용금액": st.column_config.NumberColumn("사용금액 (원)", format="%d"),
                    "지출인": st.column_config.TextColumn("지출인 (사용인 동일)"),
                },
                key=f"exp_editor_{idx}_{out_name}",
            )

            edited_items = _dataframe_to_items(edited_df)
            edited_sum = sum(x.amount for x in edited_items)
            was_edited = not edited_df[["증빙일자", "사용금액", "품목", "사용처", "사용인"]].equals(
                df_orig[["증빙일자", "사용금액", "품목", "사용처", "사용인"]]
            )

            if was_edited:
                st.caption(
                    f"편집 반영됨 — 현재 표 합계: **{edited_sum:,}원** (PDF 합계: {parsed.pdf_total:,}원)"
                )

            can_export = bool(edited_items) and (parsed.is_total_matched or was_edited)
            if can_export:
                try:
                    xlsx_bytes = export_parsed_to_bytes(
                        BytesIO(template_bytes),
                        parsed,
                        items_override=edited_items if was_edited else None,
                        budget_code_override=selected_code,
                        verify_total=not was_edited,
                    )
                    b_name = code_to_name.get(selected_code, "미분류") if selected_code else "미분류"
                    base_filename = (
                        _safe_filename(f"지출내역_{b_name}_{selected_code or '미분류'}.xlsx")
                        if output_mode == "동일 비목코드별 취합 생성"
                        else _safe_filename(f"{Path(parsed.source_name).stem}_{b_name}.xlsx")
                    )
                    final_filename = base_filename
                    dup = 2
                    while final_filename in generated_files:
                        final_filename = f"{Path(base_filename).stem}_{dup}.xlsx"
                        dup += 1
                    generated_files[final_filename] = xlsx_bytes

                    st.download_button(
                        label=f"⬇️ {final_filename} 다운로드",
                        data=xlsx_bytes,
                        file_name=final_filename,
                        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                        key=f"exp_dl_{idx}_{final_filename}",
                    )
                except AssertionError as exc:
                    st.error(f"합계 검증 실패로 저장이 차단되었습니다: {exc}")
                except Exception as exc:
                    st.error(f"엑셀 생성 오류: {exc}")
            else:
                st.warning(
                    "PDF 합계와 추출 합계가 일치하지 않아 자동 저장이 차단되었습니다. 표를 검토·수정하세요."
                )

    if generated_files:
        st.divider()
        action_col1, action_col2 = st.columns(2)
        with action_col1:
            if len(generated_files) > 1:
                zip_buf = BytesIO()
                with zipfile.ZipFile(zip_buf, "w", zipfile.ZIP_DEFLATED) as zf:
                    for fname, fbytes in generated_files.items():
                        zf.writestr(fname, fbytes)
                zip_buf.seek(0)
                st.download_button(
                    label=f"📦 전체 엑셀 파일 ZIP 다운로드 ({len(generated_files)}개)",
                    data=zip_buf.getvalue(),
                    file_name="지출내역_일괄정리.zip",
                    mime="application/zip",
                    type="primary",
                    width="stretch",
                    key="exp_zip_dl",
                )
        with action_col2:
            if local_save_dir.strip():
                if st.button(
                    f"💾 지정 로컬 폴더에 모두 저장 ({len(generated_files)}개)",
                    width="stretch",
                    key="exp_local_save_btn",
                ):
                    save_root = Path(local_save_dir.strip())
                    save_root.mkdir(parents=True, exist_ok=True)
                    for fname, fbytes in generated_files.items():
                        (save_root / fname).write_bytes(fbytes)
                    st.success(f"{save_root} 에 {len(generated_files)}개 파일을 저장했습니다.")
