import re
from typing import Iterable

import pandas as pd

from utils.lang import is_chinese
from utils.years import collapse_years


RULES = {
    1: "作者和年份一起提及時，注意年份之前有否縮寫",
    2: "三人（含）以上作者和年份一起提及時，and 前和年份前要有逗號，年份要有省略",
    3: "作者和年份一起提及時，要有逗號",
    4: "只有年份有括號時，括號前要空一格",
    5: "只有年份有括號時，and 前面要有逗號",
    6: "有兩位英文作者引註時，中間使用半形分號",
    7: "有兩位中文作者引註時，中間使用全形分號",
    8: "只有年份括號時，括號前要空一格，不要有逗號",
    9: "et al. 在內文括號內要使用「（人名 et al., 年份）」；括號外使用「人名 et al. (年份)」，且 et al. 前面不能有逗號",
    10: "只有年份括號時，中文名字中間的表示方式是「、」與「與」",
    11: "有多篇文獻一起括號引註時，每一篇文獻中間是半形分號；不同作者可能是逗號分開；前一篇文獻與後一篇文獻之間要用分號",
    54: "英文撇號應使用彎引號「’」，不可使用直撇號「'」",
    55: "非引註的括號：括號內有中文用全形括號、前後不空格；全為英文用半形括號、前後空半格（後面接全形標點則不空格）",
}


YEAR_PATTERN = r"(?:19|20)\d{2}[a-z]?"


def _text(row):
    return str(
        row.get("Citation in Text")
        or row.get("Citation")
        or ""
    ).strip()


def _author_part_from_text(text):
    text = str(text or "").strip().strip("（()）")
    year_match = re.search(
        r"民國\s*\d{1,3}\s*年|"
        r"(?:19|20)\d{2}[a-z]?|"
        r"n\.d\.|出版中|in\s+press",
        text,
        re.I,
    )
    return text[:year_match.start()] if year_match else text


def _strip_brackets(text):
    """拿掉外層的半形或全形括號。"""
    return str(text or "").strip().strip("（()）")


def _separator_after_segment(row):
    """回傳括號內這一筆引註後面接的分號（; 或 ；），最後一筆回傳 None。"""
    citation = str(row.get("Citation") or "").strip()
    parts = re.split(r"([;；])", _strip_brackets(_text(row)))
    for index in range(0, len(parts), 2):
        if parts[index].strip() == citation:
            return parts[index + 1] if index + 1 < len(parts) else None
    return None


def _citation_author_part(row):
    return _author_part_from_text(
        row.get("Citation") or _text(row)
    )


def _issue(row, rule_number, problem):
    return {
        "Rule": rule_number,
        "Rule Name": RULES[rule_number],
        "Status": "需檢查",
        "Citation": str(row.get("Citation") or "").strip(),
        "Citation in Text": _text(row),
        "Citation Type": str(row.get("Citation Type") or "").strip(),
        "Context": str(row.get("Context") or "").strip(),
        "Page": row.get("Page"),
        "Problem": problem,
    }


def check_rule_1(row):
    text = _text(row)
    if not re.search(YEAR_PATTERN, text):
        return []

    if re.search(r"\bet\s+al\.\s*,\s*" + YEAR_PATTERN, text, re.I):
        return []

    if re.search(r"\([A-Z]\.\s+[A-Z][a-z]+,\s*" + YEAR_PATTERN, text):
        return [_issue(row, 1, "作者和年份一起提及時，年份前不應使用姓名縮寫")]

    return []


def _ampersand_problem(author_part):
    """英文作者之間不可用 &，要用 and；三位以上作者時 and 前還要有逗號。"""
    if "&" not in author_part or is_chinese(author_part):
        return None
    before_amp = author_part.split("&")[0].rstrip()
    three_or_more = "," in before_amp.rstrip(",")
    if three_or_more and not before_amp.endswith(","):
        return "英文作者之間應使用 and，不可使用 &（三位以上作者時，and 前也要有逗號）"
    return "英文作者之間應使用 and，不可使用 &"


def check_rule_2(row):
    text = _text(row)
    citation_type = str(row.get("Citation Type") or "")
    uses_et_al = bool(row.get("Uses Et Al"))

    if uses_et_al or not re.search(YEAR_PATTERN, text):
        return []

    if citation_type == "Parenthetical":
        # 只看這一筆引註的作者，混排括號裡別筆的 & 不算在這筆
        problem = _ampersand_problem(_citation_author_part(row))
        if problem:
            return [_issue(row, 2, problem)]

        # 只看這一筆，同一括號裡別筆的錯由別筆自己報
        for work in [_strip_brackets(row.get("Citation") or text)]:
            names = re.split(r",", work)
            if len(names) >= 3:
                if re.search(r"\band\b", work, re.I):
                    if not re.search(r",\s*and\s+", work, re.I):
                        return [_issue(row, 2, "三人以上作者引用中，and 前應有逗號")]
                if re.search(YEAR_PATTERN, work):
                    if not re.search(r",\s*" + YEAR_PATTERN + r"[a-z]?\s*$", work, re.I):
                        return [_issue(row, 2, "三人以上作者引用中，年份前應有逗號")]

    return []


def check_rule_3(row):
    if str(row.get("Citation Type") or "") != "Parenthetical":
        return []

    # 只看這一筆，同一括號裡別筆的錯由別筆自己報
    for work in [_strip_brackets(row.get("Citation") or _text(row))]:
        work = work.strip()
        if re.search(YEAR_PATTERN, work) and re.search(r"[A-Za-z\u3400-\u9fff]", work):
            # 中文作者用全形「，」，英文作者用半形「,」
            if is_chinese(_author_part_from_text(work)):
                if not re.search(r"，\s*" + YEAR_PATTERN + r"[a-z]?\s*$", work, re.I):
                    return [_issue(row, 3, "中文作者和年份之間應使用全形逗號「，」")]
            elif not re.search(r",\s*" + YEAR_PATTERN + r"[a-z]?\s*$", work, re.I):
                return [_issue(row, 3, "作者和年份之間應使用逗號")]

    return []


def _narrative_bracket(row):
    """敘述式引註（作者在括號外）的年份括號位置，例如 Smith (2020) 的「(」。"""
    if str(row.get("Citation Type") or "") != "Narrative":
        return None
    return re.search(r"[（(]\s*[^（()）]*\s*[）)]\s*$", _text(row))


def check_rule_4(row):
    # 只有年份在括號裡（Smith (2020)）時，半形括號前要空一格；
    # 全形括號（王大明（2020））前不空格，不檢查。
    bracket = _narrative_bracket(row)
    if not bracket or bracket.group(0)[0] != "(":
        return []

    before = _text(row)[:bracket.start()]
    if before and not before[-1].isspace():
        return [_issue(row, 4, "只有年份的括號前應空一格")]

    return []


def check_rule_5(row):
    # 只有年份在括號裡、三位以上英文作者時，and 前要有逗號：
    # Junni, Sarala, Taras, and Tarba (2013)；兩位作者 Helfat and Peteraf (2003) 不用。
    bracket = _narrative_bracket(row)
    if not bracket:
        return []

    author_part = _text(row)[:bracket.start()]
    if is_chinese(author_part):
        return []

    problem = _ampersand_problem(author_part)
    if problem:
        return [_issue(row, 5, problem)]

    if (
        re.search(r"\band\b", author_part, re.I)
        and "," in author_part.split(" and ")[0]
        and not re.search(r",\s*and\b", author_part, re.I)
    ):
        return [_issue(row, 5, "三位以上作者時，and 前應有逗號")]

    return []


def check_rule_6(row):
    text = _text(row)
    if str(row.get("Citation Type") or "") != "Parenthetical":
        return []

    # 只看這一筆後面的分號，不看整個括號
    if (
        not is_chinese(_citation_author_part(row))
        and _separator_after_segment(row) == "；"
    ):
        return [_issue(row, 6, "兩位英文作者引註之間應使用半形分號")]

    return []


def check_rule_7(row):
    text = _text(row)
    if not is_chinese(_citation_author_part(row)):
        return []

    if _separator_after_segment(row) == ";":
        return [_issue(row, 7, "中文作者引註之間應使用全形分號")]

    return []


def check_rule_8(row):
    # 只有年份在括號裡時，括號前不要有逗號：Smith, (2020)、王大明，（2020）
    bracket = _narrative_bracket(row)
    if bracket and re.search(r"[,，]\s*$", _text(row)[:bracket.start()]):
        return [_issue(row, 8, "只有年份的括號前不應有逗號")]

    if re.search(r"[（(]\s*[,，]", _text(row)):
        return [_issue(row, 8, "只有年份括號內不應有逗號")]

    return []


def check_rule_9(row):
    text = _text(row)
    citation_type = str(row.get("Citation Type") or "")

    if not re.search(r"\bet\s+al\.?", text, re.I):
        return []

    if citation_type == "Narrative":
        if not re.search(
            rf"\bet\s+al\.\s*\(\s*{YEAR_PATTERN}\s*\)",
            text,
            re.I,
        ):
            return [_issue(row, 9, "括號外引用應寫成「人名 et al. (年份)」")]

    if citation_type == "Parenthetical":
        # 只看這一筆，同一括號裡別筆的錯由別筆自己報
        text = str(row.get("Citation") or text)
        for work in [_strip_brackets(text)]:
            work = work.strip()
            if not re.search(r"\bet\s+al\.?", work, re.I):
                continue
            if not re.search(
                rf"\bet\s+al\.\s*,\s*{YEAR_PATTERN}[a-z]?\s*$",
                work,
                re.I,
            ):
                return [
                    _issue(
                        row,
                        9,
                        "括號內引用應寫成「人名 et al., 年份」",
                    )
                ]

    if re.search(r",\s*et\s+al\.?", text, re.I):
        return [_issue(row, 9, "et al. 前面不能有逗號")]

    return []


def check_rule_10(row):
    # 中文作者之間只能用「、」和「與」，不能用「和」「及」、逗號、and、&
    author_part = _citation_author_part(row)
    if not is_chinese(author_part):
        return []

    # 拿掉年份前的逗號、括號和「等人」，只留下作者之間的連接方式
    author_part = re.sub(r"[\s，,（(]*$", "", author_part)
    author_part = re.sub(r"等人?$", "", author_part)
    # 先把已知的作者姓名拿掉，避免名字裡的「和」「及」被誤判
    for name in row.get("Chinese Authors") or []:
        author_part = author_part.replace(name, "|")
    if re.search(r"和|及|[,，]|&|\band\b", author_part, re.I):
        return [_issue(row, 10, "中文作者姓名中間應使用「、」或「與」")]

    return []


def check_rule_54(row):
    # 只看這一筆引註本身，混排括號裡別筆的撇號不算在這筆
    segment = str(row.get("Citation") or _text(row))
    if "'" in segment and not is_chinese(_author_part_from_text(segment)):
        return [_issue(row, 54, "英文撇號應使用彎引號「’」，例如 O’Reilly")]
    return []


def check_rule_11(row):
    text = _text(row)
    if str(row.get("Citation Type") or "") != "Parenthetical":
        return []

    if ";" not in text and "；" not in text:
        return []

    works = re.split(r"[;；]", _strip_brackets(text))
    for work in works:
        work = work.strip()
        if not re.search(YEAR_PATTERN, work):
            return [_issue(row, 11, "括號內多篇文獻中，每篇文獻都應保留年份")]

        if not re.search(r"[A-Za-zÀ-ÖØ-öø-ÿ\u3400-\u9fff]", work):
            return [_issue(row, 11, "括號內多篇文獻中，每篇文獻都應保留作者")]

    # 分號依前一筆決定：前一筆是英文用「;」，是中文用「；」
    separator = _separator_after_segment(row)
    is_chinese_citation = is_chinese(_citation_author_part(row))
    if separator == "；" and not is_chinese_citation:
        return [_issue(row, 11, "前一筆為英文文獻，後面應使用半形分號「;」")]
    if separator == ";" and is_chinese_citation:
        return [_issue(row, 11, "前一筆為中文文獻，後面應使用全形分號「；」")]

    return []


def _single_year_row(row):
    """合寫多個年份（Smith, 2020, 2024）時只留一個，其他規則照一般引註檢查。

    年份之間的寫法與作者是否相同，由「內文引註與文獻一致性」對照 References 檢查。
    """
    return {
        **row,
        "Citation": collapse_years(row.get("Citation")),
        "Citation in Text": collapse_years(_text(row)),
    }


def check_citation_format(row):
    original = row
    row = _single_year_row(row)
    issues = []
    for check in (
        check_rule_1,
        check_rule_2,
        check_rule_3,
        check_rule_4,
        check_rule_5,
        check_rule_6,
        check_rule_7,
        check_rule_8,
        check_rule_9,
        check_rule_10,
        check_rule_11,
        check_rule_54,
    ):
        issues.extend(check(row))
    for issue in issues:
        # 規則 1、8 和 11 的部分檢查是看整個括號，同一括號只算一處
        whole_bracket = issue["Rule"] in {1, 8} or issue[
            "Problem"
        ].startswith("括號內多篇文獻中")
        issue["_place"] = (
            original.get("Paragraph"),
            issue["Context"]
            if whole_bracket
            else (original.get("Position"), str(original.get("Citation"))),
        )
        issue["_order"] = (
            original.get("Paragraph") or 0,
            original.get("Position") or 0,
        )
        # 報告仍顯示原本的寫法
        issue["Citation"] = str(original.get("Citation") or "").strip()
        issue["Citation in Text"] = _text(original)
    return issues


def create_content_format_report(
    citations: Iterable[dict],
    paragraphs=(),
    page_numbers=None,
) -> pd.DataFrame:
    """內文格式問題，依頁碼排序，同一頁內依內文出現的順序。

    有給 paragraphs 時，正文的撇號與括號（細則 54、55）也一起檢查。
    """
    citations = list(citations)
    rows = []
    for citation in citations:
        rows.extend(check_citation_format(citation))
    for row in _body_text_rows(paragraphs, page_numbers, citations):
        rows.append({**row, "_place": row["_order"]})
    rows.sort(key=lambda row: (row["Page"] or 0, row["_order"]))

    columns = [
        "Rule",
        "Rule Name",
        "Status",
        "Citation",
        "Citation in Text",
        "Citation Type",
        "Context",
        "Page",
        "Problem",
    ]

    if not rows:
        return pd.DataFrame(columns=columns)

    # 每錯一處列一列；只去掉同一處的重複（合寫多個年份時，同一處會讀成好幾筆）
    return (
        pd.DataFrame(rows)
        .drop_duplicates(
            subset=[
                "_place",
                "Rule",
                "Citation in Text",
                "Problem",
            ]
        )
        .drop(columns=["_place", "_order"])
        .reset_index(drop=True)
    )


# ============================================================
# 全文檢查（不只看引註）：細則 54 撇號、細則 55 非引註括號
# ============================================================

HAN_PATTERN = r"[\u3400-\u4dbf\u4e00-\u9fff\uf900-\ufaff]"
FULL_WIDTH_PUNCTUATION = "，。、；：！？「」『』（）《》〈〉…—"
HALF_WIDTH_PUNCTUATION = ".,;:!?\"'’”"
URL_PATTERN = r"https?://\S+|www\.\S+|(?:dx\.)?doi\.org/\S+"
# 括號裡有年份就當成引註（包含清單沒列、沒被讀到的引註），交給規則 1–11
# 年份要在括號結尾或分號、逗號前面才算，「（2010 年至 2020 年的樣本）」不算引註
CITATION_LIKE_PATTERN = (
    r"(?:(?:19|20)\d{2}[a-z]?|n\.d\.|出版中|in\s+press|民國\s*\d{1,3}\s*年)"
    r"\s*(?:[;；,，]|[）)]$)"
)
BRACKET_PATTERN = r"[（(][^（）()]*[）)]"


def _citation_spans(paragraph, citation_texts):
    """找出段落裡引註所在的位置，全文檢查時略過這些位置。"""
    spans = []
    for citation_text in citation_texts:
        start = paragraph.find(citation_text)
        while start != -1:
            spans.append((start, start + len(citation_text)))
            start = paragraph.find(citation_text, start + 1)
    return spans


def _inside(position_start, position_end, spans):
    return any(start <= position_start and position_end <= end for start, end in spans) or any(
        position_start <= start and end <= position_end for start, end in spans
    )


def _body_issue(rule_number, target, paragraph, start, page, problem):
    return {
        "_start": start,
        "Rule": rule_number,
        "Rule Name": RULES[rule_number],
        "Status": "需檢查",
        "Citation": target,
        "Citation in Text": target,
        "Citation Type": "正文",
        "Context": paragraph[max(0, start - 40): start + len(target) + 40],
        "Page": page,
        "Problem": problem,
    }


def check_body_apostrophes(paragraph, citation_spans=(), page=None):
    """細則 54：正文裡英文字旁邊的直撇號「'」要改成「’」。網址和引註略過。"""
    issues = []
    skip = list(citation_spans) + [m.span() for m in re.finditer(URL_PATTERN, paragraph)]
    for match in re.finditer(r"[A-Za-z]*'[A-Za-z]*", paragraph):
        word = match.group(0)
        if word == "'" or _inside(match.start(), match.end(), skip):
            continue
        issues.append(
            _body_issue(54, word, paragraph, match.start(), page,
                        f"「{word}」的直撇號「'」應改為彎引號「’」")
        )
    return issues


def _bracket_problems(paragraph, match):
    """回傳一個非引註括號違反細則 55 的地方。"""
    text = match.group(0)
    open_mark, close_mark, content = text[0], text[-1], text[1:-1]
    before = paragraph[match.start() - 1] if match.start() > 0 else ""
    after = paragraph[match.end()] if match.end() < len(paragraph) else ""
    problems = []

    if re.search(HAN_PATTERN, content):
        if open_mark != "（" or close_mark != "）":
            return ["括號內有中文，應使用全形括號「（）」，前後不空格"]
        if before in (" ", "\u3000") or after in (" ", "\u3000"):
            problems.append("括號內有中文，括號前後不應空格")
        return problems

    # 「全為英文」：至少有兩個連續英文字母，避免 (1)、(a)、(x) 這類編號或算式
    if not re.search(r"[A-Za-z]{2,}", content):
        return problems

    if open_mark != "(" or close_mark != ")":
        # 改成半形括號時順便提醒空格，不另外報空格問題
        return ["括號內全為英文，應使用半形括號「()」，前後空半格（後面接全形標點則不空格）"]
    if before and not before.isspace() and before not in FULL_WIDTH_PUNCTUATION + "「『（([":
        problems.append("半形括號前應空半格")
    if after in FULL_WIDTH_PUNCTUATION:
        pass
    elif after and not after.isspace() and after not in HALF_WIDTH_PUNCTUATION + ")]":
        problems.append("半形括號後應空半格")
    if after.isspace() and match.end() + 1 < len(paragraph) and paragraph[match.end() + 1] in FULL_WIDTH_PUNCTUATION:
        problems.append("括號後面接全形標點時不空格")
    return problems


def check_body_brackets(paragraph, citation_spans=(), page=None):
    """細則 55：非引註括號的全形、半形與空格。引註括號交給規則 1–11。"""
    issues = []
    for match in re.finditer(BRACKET_PATTERN, paragraph):
        if _inside(match.start(), match.end(), citation_spans):
            continue
        if re.search(CITATION_LIKE_PATTERN, match.group(0), re.I):
            continue
        problems = _bracket_problems(paragraph, match)
        if problems:
            issues.append(_body_issue(55, match.group(0), paragraph, match.start(), page, "；".join(problems)))
    return issues


def _body_text_rows(paragraphs, page_numbers=None, citations=()):
    """逐段檢查全文（細則 54、55）。citations 是一致性頁讀到的引註，用來略過引註。"""
    citation_texts_by_paragraph = {}
    for citation in citations or ():
        number = citation.get("Paragraph")
        text = str(citation.get("Citation in Text") or "")
        if number and text:
            citation_texts_by_paragraph.setdefault(number, set()).add(text)

    rows = []
    for index, paragraph in enumerate(paragraphs, start=1):
        paragraph = str(paragraph or "")
        page = page_numbers[index - 1] if page_numbers and index - 1 < len(page_numbers) else index
        spans = _citation_spans(paragraph, citation_texts_by_paragraph.get(index, ()))
        for issue in (
            check_body_apostrophes(paragraph, spans, page)
            + check_body_brackets(paragraph, spans, page)
        ):
            issue["_order"] = (index, issue.pop("_start"))
            rows.append(issue)
    return rows


def create_body_text_report(paragraphs, page_numbers=None, citations=()):
    """只列正文的問題（細則 54、55）。"""
    rows = _body_text_rows(paragraphs, page_numbers, citations)
    columns = ["Rule", "Rule Name", "Status", "Citation", "Citation in Text",
               "Citation Type", "Context", "Page", "Problem"]
    return pd.DataFrame(rows, columns=columns)
