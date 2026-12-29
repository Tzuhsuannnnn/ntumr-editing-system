import streamlit as st

st.set_page_config(page_title="論叢校對工具", page_icon="🏠")
st.title("論叢校對工具")
st.write("請選擇你要使用的功能：")

# 建立三個類似按鈕的區塊，點擊直接跳轉到對應程式
st.page_link("pages/1_consistency.py", label="開啟內文引註與文獻一致性（前往後＋後往前）", icon="1️⃣")
st.page_link("pages/2_reference_checker.py", label="文獻格式一致性", icon="2️⃣")