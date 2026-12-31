"""首頁和各功能頁共用的標題與說明，改這裡就會一起更新。"""

CONSISTENCY_NAME = "內文引註與文獻一致性"
CONSISTENCY_TITLE = f"{CONSISTENCY_NAME}（上傳 Word）"
CONSISTENCY_ICON = "1️⃣"
CONSISTENCY_DESCRIPTION = """
- 前往後：內文引用的，後面 reference 有沒有。
- 後往前：reference 列出的，內文有沒有引用。
- 內文格式：內文細則第 1–11、54、55 條已完成。
- et al. 的使用時機。
"""

REFERENCE_NAME = "文獻格式及正確性"
REFERENCE_TITLE = f"{REFERENCE_NAME}（上傳 Word）"
REFERENCE_ICON = "2️⃣"
REFERENCE_DESCRIPTION = """
- 和 Crossref 比對 DOI、標題、作者、年份、期刊、卷期、頁碼。書籍另外比對出版社、版本等。
- 文獻細則：標點、空格、斜體、排序、Article 編號等。
"""

# 兩個功能頁的上傳區上方都會顯示
HEADING_REMINDER = (
    "**上傳前請先設定左側欄位：** 依照文稿裡的確切文字，"
    "在「References 章節標題」填入文獻清單的標題"
    "（例如 References、參考文獻），"
    "在「References 結束標題」填入作者簡介的標題"
    "（例如 Author Biography、About the authors），"
    "系統才能確定 References 的範圍。"
)
