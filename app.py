"""
Streamlit: 엑셀 업로드 → A4 가로 2열 명찰 PPT/PDF 다운로드
"""
from __future__ import annotations

import streamlit as st

from nametag_a4_builder import (
    build_a4_two_up_pptx_bytes,
    load_employees_excel,
    slide_count_for_n_people,
)

st.set_page_config(
    page_title="명찰 PPT·PDF (A4 2열)",
    page_icon="🪪",
    layout="centered",
    initial_sidebar_state="collapsed",
)

st.markdown(
    """
    <style>
    .stApp {
        background: linear-gradient(165deg, #0d1117 0%, #161b22 42%, #1c2128 100%);
    }
    [data-testid="stHeader"] {
        background: rgba(13, 17, 23, 0.92);
        border-bottom: 1px solid #30363d;
    }
    h1 { color: #58a6ff !important; font-weight: 700 !important; }
    h2, h3 { color: #8b949e !important; }
    div[data-testid="stExpander"] {
        background: #21262d;
        border: 1px solid #30363d;
        border-radius: 10px;
    }
    .preview-caption { color: #8b949e; font-size: 0.9rem; }
    div[data-testid="stDataFrame"] {
        border: 1px solid #30363d;
        border-radius: 10px;
    }
    hr { border-color: #30363d !important; }
    </style>
    """,
    unsafe_allow_html=True,
)

for key, default in [
    ("preview_df", None),
    ("excel_key", None),
    ("pptx_bytes", None),
    ("pdf_bytes", None),
    ("pdf_message", None),
    ("gen_error", None),
]:
    if key not in st.session_state:
        st.session_state[key] = default

st.title("명찰 PPT · PDF 생성")
st.markdown(
    "**A4 가로** 한 장에 명찰 **2개** · 재단선 · **좌상단 작은 로고** · `bg.png` 또는 기하학 배경"
)

excel_file = st.file_uploader("엑셀 (.xlsx) — 부서, 이름 컬럼", type=["xlsx"])
logo_file = st.file_uploader("로고 (선택, 명찰 왼쪽 위)", type=["png", "jpg", "jpeg", "webp"])
bg_file = st.file_uploader("배경 이미지 bg.png 대체 (선택)", type=["png", "jpg", "jpeg", "webp"])

if excel_file is not None:
    key = f"{excel_file.name}-{excel_file.size}"
    if st.session_state.excel_key != key:
        st.session_state.excel_key = key
        st.session_state.pptx_bytes = None
        st.session_state.pdf_bytes = None
        st.session_state.gen_error = None
        st.session_state.pdf_message = None
        try:
            st.session_state.preview_df = load_employees_excel(excel_file)
        except ValueError as e:
            st.session_state.preview_df = None
            st.error(str(e))
        except Exception as e:
            st.session_state.preview_df = None
            st.error(f"엑셀 오류: {e}")
elif excel_file is None:
    st.session_state.excel_key = None
    st.session_state.preview_df = None
    st.session_state.pptx_bytes = None
    st.session_state.pdf_bytes = None
    st.session_state.gen_error = None
    st.session_state.pdf_message = None

if st.session_state.preview_df is not None:
    df = st.session_state.preview_df
    n = len(df)
    sc = slide_count_for_n_people(n)
    st.markdown('<p class="preview-caption">미리보기 (중복 제거 후)</p>', unsafe_allow_html=True)
    st.dataframe(df, use_container_width=True, hide_index=True, height=min(400, 40 + n * 34))
    st.caption(f"**{n}**명 → 슬라이드 **{sc}**장 (2명/장)")

st.divider()

logo_b = logo_file.getvalue() if logo_file else None
bg_b = bg_file.getvalue() if bg_file else None

if st.button("명찰 PPT / PDF 만들기", type="primary", disabled=st.session_state.preview_df is None):
    st.session_state.gen_error = None
    st.session_state.pptx_bytes = None
    st.session_state.pdf_bytes = None
    st.session_state.pdf_message = None
    try:
        st.session_state.pptx_bytes = build_a4_two_up_pptx_bytes(
            st.session_state.preview_df,
            logo_bytes=logo_b,
            bg_bytes=bg_b,
        )
    except Exception as e:
        st.session_state.gen_error = f"PPT 생성 실패: {e}"

    if st.session_state.pptx_bytes:
        try:
            from pdf_export_windows import pptx_bytes_to_pdf_bytes

            st.session_state.pdf_bytes = pptx_bytes_to_pdf_bytes(st.session_state.pptx_bytes)
            st.session_state.pdf_message = None
        except Exception as e:
            st.session_state.pdf_bytes = None
            st.session_state.pdf_message = (
                f"PDF 자동 변환을 건너뜁니다: {e}\n"
                "— Windows + PowerPoint + comtypes 필요. PPT 저장 후 PowerPoint에서 PDF로보내기도 가능합니다."
            )

if st.session_state.gen_error:
    st.error(st.session_state.gen_error)

if st.session_state.pdf_message:
    st.warning(st.session_state.pdf_message)

if st.session_state.pptx_bytes:
    st.success("생성 완료.")
    c1, c2 = st.columns(2)
    with c1:
        st.download_button(
            "명찰_A4.pptx 다운로드",
            data=st.session_state.pptx_bytes,
            file_name="명찰_A4.pptx",
            mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
            use_container_width=True,
        )
    with c2:
        if st.session_state.pdf_bytes:
            st.download_button(
                "명찰_A4.pdf 다운로드",
                data=st.session_state.pdf_bytes,
                file_name="명찰_A4.pdf",
                mime="application/pdf",
                use_container_width=True,
            )
        else:
            st.caption("PDF는 변환 실패 시 PPT만 이용")

st.caption("CLI: `python nametag_a4_builder.py` (data.xlsx) · 웹: `streamlit run app.py`")
