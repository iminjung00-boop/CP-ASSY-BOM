import streamlit as st
import pdfplumber
import pandas as pd

st.set_page_config(page_title="MGD CP ASSY BOM 시스템 V 1.0", layout="wide")

st.title("MGD CP ASSY 생산 BOM 분석 및 체크시트 시스템 V 1.0")
st.info("🚀 CP ASSY BOM PDF를 업로드하면 중요 사양 추출 및 체크시트(엑셀) 변환을 수행합니다.")

uploaded_file = st.file_uploader("분석할 CP ASSY BOM PDF 파일을 선택하세요", type="pdf")

if uploaded_file:
    with pdfplumber.open(uploaded_file) as pdf:
        all_text = ""
        for idx, page in enumerate(pdf.pages, start=1):
            all_text += f"\n--- [PAGE {idx}] ---\n" + (page.extract_text() or "")

    st.success(f"파일 로드 완료: {uploaded_file.name}")
    with st.expander("📄 추출된 원본 텍스트 미리보기 (로직 설계용)", expanded=True):
        st.text(all_text[:3000])
