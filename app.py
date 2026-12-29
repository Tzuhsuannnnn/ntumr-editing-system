import streamlit as st

from utils.page_text import (
    CONSISTENCY_DESCRIPTION,
    CONSISTENCY_ICON,
    CONSISTENCY_TITLE,
    REFERENCE_DESCRIPTION,
    REFERENCE_ICON,
    REFERENCE_TITLE,
)

st.set_page_config(page_title="論叢校對工具", page_icon="🏠")
st.title("論叢校對工具")
st.write("請選擇你要使用的功能：")

# 每個功能一個連結，點擊直接跳轉到對應程式，下方列出檢查內容
st.page_link(
    "pages/1_consistency.py",
    label=f"**{CONSISTENCY_TITLE}**",
    icon=CONSISTENCY_ICON,
)
st.markdown(CONSISTENCY_DESCRIPTION)

st.page_link(
    "pages/2_reference_checker.py",
    label=f"**{REFERENCE_TITLE}**",
    icon=REFERENCE_ICON,
)
st.markdown(REFERENCE_DESCRIPTION)
