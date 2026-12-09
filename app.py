import streamlit as st
import pdfplumber
import pandas as pd
import re
import os
import io
from datetime import datetime
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter

# 1. 페이지 설정 및 버전 정의
APP_VERSION = "V 1.1"
LAST_UPDATE = "2026.12.09"

st.set_page_config(page_title=f"SMG CP BOM&Checksheet {APP_VERSION}", layout="wide")

def show_updates():
    st.info(f"""
    **🚀 {APP_VERSION} A204A MAIN POWER 사양 자동 추출 추가 ({LAST_UPDATE})**
- **기본 사양 추출**: 현장명(공사명), 호기번호 및 `A204A` 블록 내 `MAIN POWER` 사양 자동 감지
- **체크시트 반영**: 추출된 `MAIN POWER` 사양이 상단 요약 카드 및 엑셀 체크시트(.xlsx)에 자동 반영
    """)

def extract_a204a_main_power(df, all_text):
    """A204A 블록에서 MAIN POWER 사양을 정밀 추출"""
    # 1순위: 테이블(df) 내 A204A가 포함된 행에서 추출
    a204a_rows = df[df.astype(str).apply(lambda x: x.str.contains('A204A', case=False, na=False)).any(axis=1)]
    if not a204a_rows.empty:
        row_texts = []
        for _, row in a204a_rows.iterrows():
            cells = [str(v).replace('\n', ' ').strip() for v in row.values if pd.notna(v) and str(v).strip() not in ['', 'None']]
            row_texts.append(" | ".join(cells))
        combined = " / ".join(row_texts)

        # MAIN POWER 뒤의 사양 문구 추출 시도
        mp_match = re.search(r"MAIN\s*POWER\s*[:\-\s]*([^|/]+)", combined, re.IGNORECASE)
        if mp_match and mp_match.group(1).strip():
            return mp_match.group(1).strip()

        # 명시적 키워드가 없거나 다른 열에 분리된 경우, A204A와 무관한 숫자/코드 제외 후 사양 텍스트 반환
        cleaned_cells = [
            str(v).replace('\n', ' ').strip()
            for v in a204a_rows.iloc[0].values
            if pd.notna(v) and str(v).strip() not in ['', 'None'] and 'A204A' not in str(v).upper()
        ]
        # 보통 자재내역/규격 컬럼에 MAIN POWER 사양이 들어있음
        for c in cleaned_cells:
            if any(k in c.upper() for k in ['MAIN POWER', 'POWER', 'V', 'HZ', 'PH', '상', '전원']):
                return re.sub(r'^MAIN\s*POWER\s*[:\-\s]*', '', c, flags=re.IGNORECASE).strip()
        if cleaned_cells:
            return " / ".join(cleaned_cells)

    # 2순위: 전체 텍스트에서 A204A 주변 라인 검색
    text_match = re.search(r"A204A[^\n]*?(?:MAIN\s*POWER\s*[:\-\s]*)?([^\n]+)", all_text, re.IGNORECASE)
    if text_match:
        return text_match.group(1).strip()

    return "미확인"

def build_checksheet_excel(project, unit, summary_rows, df_core_parts):
    wb = Workbook()
    ws = wb.active
    ws.title = "CP_ASSY_체크시트"

    font_title = Font(name="맑은 고딕", size=16, bold=True)
    font_sec = Font(name="맑은 고딕", size=11, bold=True)
    font_th = Font(name="맑은 고딕", size=10, bold=True, color="FFFFFF")
    font_td = Font(name="맑은 고딕", size=10)
    font_td_bold = Font(name="맑은 고딕", size=10, bold=True)

    fill_header = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    fill_sub = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    fill_warn = PatternFill(start_color="FCE4D6", end_color="FCE4D6", fill_type="solid")

    thin = Side(style="thin", color="808080")
    border_all = Border(left=thin, right=thin, top=thin, bottom=thin)

    align_center = Alignment(horizontal="center", vertical="center", wrap_text=True)
    align_left = Alignment(horizontal="left", vertical="center", wrap_text=True)

    # 1. 타이틀 및 결재란
    ws.merge_cells("A1:D2")
    ws["A1"] = "SMG CP ASSY 생산 사양 및 품질 체크시트"
    ws["A1"].font = font_title
    ws["A1"].alignment = align_center

    ws["E1"] = "작성"
    ws["F1"] = "검토"
    ws["G1"] = "승인"
    for col_idx in range(5, 8):
        c1 = ws.cell(row=1, column=col_idx)
        c2 = ws.cell(row=2, column=col_idx)
        c1.font = font_td_bold
        c1.fill = fill_sub
        c1.alignment = align_center
        c1.border = border_all
        c2.border = border_all

    ws.row_dimensions[1].height = 22
    ws.row_dimensions[2].height = 32

    # 2. 기본 정보 바 (현장명, 호기번호 기본 반영)
    today_str = datetime.now().strftime("%Y-%m-%d")
    info_grid = [
        ("현장명(공사명)", project, "호기번호", unit),
        ("작성일자", today_str, "검사자", "")
    ]
    for idx, (k1, v1, k2, v2) in enumerate(info_grid, start=4):
        ws.row_dimensions[idx].height = 22
        ws.cell(row=idx, column=1, value=k1).font = font_td_bold
        ws.cell(row=idx, column=1).fill = fill_sub
        ws.cell(row=idx, column=1).alignment = align_center

        ws.merge_cells(start_row=idx, start_column=2, end_row=idx, end_column=4)
        ws.cell(row=idx, column=2, value=v1).font = font_td
        ws.cell(row=idx, column=2).alignment = align_left

        ws.cell(row=idx, column=5, value=k2).font = font_td_bold
        ws.cell(row=idx, column=5).fill = fill_sub
        ws.cell(row=idx, column=5).alignment = align_center

        ws.merge_cells(start_row=idx, start_column=6, end_row=idx, end_column=7)
        ws.cell(row=idx, column=6, value=v2).font = font_td
        ws.cell(row=idx, column=6).alignment = align_center

        for c in range(1, 8):
            ws.cell(row=idx, column=c).border = border_all

    # 3. 섹션 1: 중요 사양 체크리스트
    cur_row = 7
    ws.cell(row=cur_row, column=1, value="1. CP ASSY 중요 사양 및 주의사항 확인").font = font_sec
    cur_row += 1

    headers_sec1 = ["No", "구분", "검사항목", "BOM 기준 사양", "확인", "판정", "비고 / 특이사항"]
    ws.row_dimensions[cur_row].height = 24
    for col_idx, h in enumerate(headers_sec1, start=1):
        cell = ws.cell(row=cur_row, column=col_idx, value=h)
        cell.font = font_th
        cell.fill = fill_header
        cell.alignment = align_center
        cell.border = border_all
    cur_row += 1

    for i, item in enumerate(summary_rows, start=1):
        ws.row_dimensions[cur_row].height = 22
        val_str = str(item["추출값"])
        is_warn = (item["구분"] == "주의사항" and val_str not in ["해당 없음", "미적용"])

        row_vals = [i, item["구분"], item["항목"], val_str, "□", "OK / NG", ""]
        for col_idx, val in enumerate(row_vals, start=1):
            cell = ws.cell(row=cur_row, column=col_idx, value=val)
            cell.font = font_td_bold if (is_warn and col_idx in [3, 4]) else font_td
            cell.alignment = align_left if col_idx in [3, 4, 7] else align_center
            cell.border = border_all
            if is_warn and col_idx in [2, 3, 4]:
                cell.fill = fill_warn
        cur_row += 1

    # 4. 섹션 2: 중요 자재 실물 확인 리스트
    cur_row += 1
    ws.cell(row=cur_row, column=1, value="2. 중요 자재 투입 확인 (실물 대조)").font = font_sec
    cur_row += 1

    if not df_core_parts.empty:
        core_cols = list(df_core_parts.columns)[:6]
        headers_sec2 = core_cols + ["실물확인"]
        ws.row_dimensions[cur_row].height = 24
        for col_idx, h in enumerate(headers_sec2, start=1):
            cell = ws.cell(row=cur_row, column=col_idx, value=h)
            cell.font = font_th
            cell.fill = fill_header
            cell.alignment = align_center
            cell.border = border_all
        cur_row += 1

        for _, r in df_core_parts.iterrows():
            ws.row_dimensions[cur_row].height = 22
            vals = [str(r[c]) if pd.notna(r[c]) else "" for c in core_cols] + ["□"]
            for col_idx, val in enumerate(vals, start=1):
                cell = ws.cell(row=cur_row, column=col_idx, value=val)
                cell.font = font_td
                cell.alignment = align_center if col_idx in [1, len(vals)] else align_left
                cell.border = border_all
            cur_row += 1

    col_widths = {1: 8, 2: 15, 3: 24, 4: 38, 5: 10, 6: 12, 7: 22}
    for col_idx, width in col_widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = width

    ws.page_setup.orientation = ws.ORIENTATION_PORTRAIT
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


if os.path.exists("logo.png"):
    st.image("logo.png", width=150)

st.title(f"SMG CP BOM&Checksheet {APP_VERSION}")
show_updates()

uploaded_file = st.file_uploader("분석할 CP ASSY BOM PDF 파일을 선택하세요", type="pdf")

if uploaded_file:
    with pdfplumber.open(uploaded_file) as pdf:
        all_text = ""
        all_tables = []
        for page in pdf.pages:
            content = page.extract_text() or ""
            all_text += content + "\n"
            table = page.extract_table()
            if table:
                all_tables.extend(table)

    # 기본 정보 추출 (공사명 또는 현장명 모두 대응)
    proj_m = re.search(r"(?:공사명|현장명)\s*[:\s]+([^\n]+)", all_text)
    project = proj_m.group(1).strip() if proj_m else "미확인"

    unit_m = re.search(r"호기번호\s*[:\s]+([A-Z0-9-]+)", all_text)
    unit = unit_m.group(1).strip() if unit_m else "미확인"

    if all_tables:
        df_raw = pd.DataFrame(all_tables)
        header_idx = 0
        for i, row in df_raw.iterrows():
            if any(k in str(row.values) for k in ['BLOCK', '자재번호', '자재내역']):
                header_idx = i
                break

        df_raw.columns = df_raw.iloc[header_idx]
        df = df_raw.iloc[header_idx+1:].reset_index(drop=True).dropna(axis=1, how='all')
        df.columns = [str(c).replace('\n', ' ') for c in df.columns]

        # A204A MAIN POWER 추출
        main_power_val = extract_a204a_main_power(df, all_text)

        # 체크시트 요약 항목 구성
        summary_rows = [
            {"구분": "기본정보", "항목": "현장명(공사명)", "추출값": project},
            {"구분": "기본정보", "항목": "호기번호", "추출값": unit},
            {"구분": "전원사양", "항목": "MAIN POWER (A204A)", "추출값": main_power_val},
        ]

        # 주요 자재 필터링 키워드 (추후 지정해주실 중요 자재 키워드로 교체 예정)
        target_mask = df.astype(str).apply(
            lambda x: x.str.contains('INV|PCB|BOARD|MC|NFB|TR|REACTOR|FILTER|RELAY|SMPS', case=False, na=False)
        ).any(axis=1)
        df_core_parts = df[target_mask]

        excel_bytes = build_checksheet_excel(project, unit, summary_rows, df_core_parts)
        safe_project = re.sub(r'[\\/*?:"<>|]', "", project).strip()
        safe_unit = re.sub(r'[\\/*?:"<>|]', "", unit).strip()
        excel_filename = f"SMG_CP_Checksheet_{safe_project}_{safe_unit}.xlsx"

        # 상단 헤더 + 엑셀 다운로드 버튼
        head_col1, head_col2 = st.columns([3, 1])
        with head_col1:
            st.header(f"📊 {project} ({unit})")
        with head_col2:
            st.write("")
            st.download_button(
                label="📋 체크시트 엑셀 다운로드 (.xlsx)",
                data=excel_bytes,
                file_name=excel_filename,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True
            )

        st.divider()

        # 핵심 사양 카드 영역
        c1, c2, c3 = st.columns(3)
        with c1:
            st.info(f"🏢 **현장명**\n\n{project}")
        with c2:
            st.info(f"🔢 **호기번호**\n\n{unit}")
        with c3:
            st.warning(f"⚡ **MAIN POWER (A204A)**\n\n{main_power_val}")

        st.divider()

        # 주요 자재 투입 명세
        st.subheader("🔘 주요 자재 투입 명세 (임시 필터)")
        st.dataframe(df_core_parts, use_container_width=True, hide_index=True)

        # 전체 자재 리스트
        st.subheader("📦 전체 자재 리스트")
        st.dataframe(df, use_container_width=True, hide_index=True)

        # 로직 설계용 원본 텍스트 확인창
        with st.expander("🔍 PDF 원본 텍스트 확인 (사양 추출 규칙 추가용)"):
            st.text(all_text)
