import streamlit as st

st.set_page_config(page_title="論叢校對工具", page_icon="🏠")
st.title("論叢校對工具")
st.write("請選擇你要使用的功能：")

# 每個功能一個連結，點擊直接跳轉到對應程式，下方列出檢查內容
st.page_link(
    "pages/1_consistency.py",
    label="**內文引註與文獻一致性（上傳 Word）**",
    icon="1️⃣",
)
st.markdown(
    """
- 前往後：內文引用的，後面 reference 有沒有。
- 後往前：reference 列出的，內文有沒有引用。
- 內文格式：內文細則第 1–11、54、55 條已完成。
- et al. 的使用時機。
"""
)

st.page_link(
    "pages/2_reference_checker.py",
    label="**文獻格式及正確性（上傳 Excel 或 CSV，每筆一列）**",
    icon="2️⃣",
)
st.markdown(
    """
- 和 Crossref 比對 DOI、標題、作者、年份、期刊、卷期、頁碼。書籍另外比對出版社、版本等。
- 文獻細則：標點、空格、斜體、排序、Article 編號等。
"""
)
