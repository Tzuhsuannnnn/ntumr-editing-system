import re

from utils.lang import is_chinese, reference_author_part


URL_PATTERN = re.compile(r"(?:https?://|10\.\d{4,9}/)\S+", flags=re.I)
YEAR_PATTERN = r"(?<![A-Za-z0-9])(?:19|20)\d{2}[a-z]?(?![A-Za-z0-9])"
VOLUME_ISSUE_PATTERN = re.compile(
    r"(?P<volume>[A-Za-z]?\d+[A-Za-z]?)"
    r"(?P<spacing>\s*)"
    r"(?P<issue>\([^()]+\))",
    flags=re.I,
)
ISSUE_RANGE_PATTERN = re.compile(
    r"[A-Za-z]?\d+[A-Za-z]?(?:\s*[-‐‑‒–—−]\s*[A-Za-z]?\d+[A-Za-z]?)+",
    flags=re.I,
)
# 作者之間的 &：前面或後面要有名字縮寫（或前面是省略作者的 ...），
# 才不會誤報 Johnson & Johnson 這類機構名稱
_INITIALS = r"[^\W\d_](?:\.|\b)(?:[\s\-‐‑]*[^\W\d_](?:\.|\b)){0,5}"
AUTHOR_AMPERSAND_PATTERN = re.compile(
    rf",\s*{_INITIALS}(?:,?\s*(?:Jr|Sr|II|III|IV)\b\.?)?"
    r"\s*(?P<comma>,?)\s*[&＆]"
    r"|(?:\.\s*\.\s*\.|…)\s*(?P<comma3>,?)\s*[&＆]"
    # & 後面是「姓, 縮寫.」：Yeh, Yu Ho, & Hsu, J.
    r"|(?P<comma4>,?)\s*[&＆]\s*[^\W\d_][^,&＆]*,\s*[A-Z]\."
    # 姓與縮寫間漏逗號：Burtscher J, & Lee K
    r"|[^\W\d_]{2,}\s+[A-Z]{1,3}\.?\s*(?P<comma2>,?)\s*[&＆]"
    r"(?=\s*[^\W\d_][^,&＆]*(?:,\s*[A-Z]\b|\s[A-Z]{1,3}\.?\s*[(（]?\s*$))",
    flags=re.UNICODE,
)
# 名字縮寫之間的連字號：Z.-L.、Z-L.；姓氏的連字號（Graf-Drasch）前後不是單一字母，不會符合
HYPHENATED_INITIALS_PATTERN = re.compile(
    r"(?<![^\W_])(?<![-‐‑‒–—−])"
    r"[^\W\d_]\.?(?:\s*[-‐‑‒–—−]\s*[^\W\d_]\.?)+"
    r"(?![^\W_]|[-‐‑‒–—−])"
)
RETRIEVAL_DATE_PATTERN = re.compile(
    r"(?:\b(?:retrieved|accessed|search date|date accessed)\b|"
    r"檢索日期|搜尋日期|查閱日期|取用日期)"
    r"[^\n]{0,80}(?:(?:19|20)\d{2}|\d{1,2}[/-]\d{1,2}[/-]\d{2,4})",
    flags=re.I,
)


def _result(detail):
    return {"status": "ISSUE", "detail": detail}


def _range_has_underline(runs, start, end):
    position = 0
    for run in runs:
        run_end = position + len(run["text"])
        if (
            max(start, position) < min(end, run_end)
            and run.get("underline", False)
        ):
            return True
        position = run_end
    return False


def _has_lowercase_after_colon(title_text):
    for colon in re.finditer(r"[:：]", title_text):
        following = title_text[colon.end():].lstrip()
        while following and not following[0].isalnum():
            following = following[1:]
        if following and following[0].isalpha() and not following[0].isupper():
            return True
    return False


def _title_question_mark_issues(text, title_texts):
    issues = []
    for title in title_texts or ():
        title = str(title or "").rstrip()
        if not title or "?" not in title:
            continue

        title_start = text.rfind(title)
        if title_start < 0:
            continue

        for question_index, character in enumerate(title):
            if character != "?":
                continue
            at_title_end = not title[question_index + 1:].strip()
            following_character = text[
                title_start + question_index + 1:
                title_start + question_index + 2
            ]
            if at_title_end and following_character != ".":
                issues.append("論文名稱結尾的問號後應加句點（?.）。")
            elif not at_title_end and following_character == ".":
                issues.append("論文名稱中間的問號後不應加句點。")
            if issues:
                return issues
    return issues


def common_format_checks(
    raw_text,
    doc_type,
    rich_text_runs=None,
    journal_name="",
    title_texts=None,
    issue_value="",
):
    """Return conservative NTU format findings from text and available Excel styling."""
    text = str(raw_text or "").strip()
    author_part = reference_author_part(text)
    findings = []

    retrieval_date_match = RETRIEVAL_DATE_PATTERN.search(text)
    year_match = next(
        (
            match
            for match in re.finditer(YEAR_PATTERN, text, flags=re.I)
            if not retrieval_date_match
            or not (
                retrieval_date_match.start()
                <= match.start()
                < retrieval_date_match.end()
            )
        ),
        None,
    )
    if year_match:
        before_year = text[:year_match.start()]
        after_year = text[year_match.end():]
        punctuation = (
            "，"
            if is_chinese(author_part)
            else "."
        )
        punctuation_name = "逗號" if punctuation == "，" else "句點"
        if re.search(r"[(（]\s*$", before_year) and re.match(
            r"\s*[)）]", after_year
        ):
            example = (
                "王大明，2013，"
                if punctuation == "，"
                else "Tushman, M. L. 2013."
            )
            findings.append(
                _result(
                    "【格式需查核】References 中年份不能有括號，"
                    f"年份前後應接{punctuation_name}。例：{example}"
                )
            )
        else:
            if not before_year.rstrip().endswith(punctuation):
                findings.append(
                    _result(f"【格式需查核】年份前應接{punctuation_name}。")
                )
            if not re.match(r"\s*" + re.escape(punctuation), after_year):
                findings.append(
                    _result(f"【格式需查核】年份後應接{punctuation_name}。")
                )

    author_block = text[:year_match.start()] if year_match else text
    if re.search(r"\band\b", author_block, flags=re.I):
        if not re.search(r",\s*and\b", author_block, flags=re.I):
            findings.append(_result("【格式需查核】兩位或兩位以上作者的 and 前面應有逗號。"))

    ampersand = AUTHOR_AMPERSAND_PATTERN.search(author_block)
    if ampersand:
        if any(ampersand.groupdict().values()):
            findings.append(
                _result("【格式需查核】作者之間應使用 and，不能使用 &。")
            )
        else:
            findings.append(
                _result(
                    "【格式需查核】作者之間應使用 and，不能使用 &，"
                    "且 and 前面應有逗號。"
                )
            )

    if year_match:
        corrections = dict.fromkeys(
            f"{match.group(0)} 應改為 "
            + " ".join(
                f"{letter}."
                for letter in re.findall(r"[^\W\d_]", match.group(0))
            )
            for match in HYPHENATED_INITIALS_PATTERN.finditer(author_block)
            # 沒有句點時，前面要是「姓, 」才算縮寫
            if "." in match.group(0)
            or author_block[:match.start()].rstrip().endswith(",")
        )
        if corrections:
            findings.append(
                _result(
                    "【格式需查核】作者名字縮寫之間不應使用連字號，"
                    "應使用半形空格。" + "；".join(corrections)
                )
            )

    # 主副標題之間用了連續連字號「--」（網址、DOI 內的不算）
    if re.search(r"-{2,}", URL_PATTERN.sub("", text)):
        findings.append(_result("【格式需查核】主、副標題之間應使用冒號或長破折號。"))

    if re.search(r"(?<!:)/{2}", text):
        findings.append(_result("【格式需查核】網址以外不可使用連續連字號或斜線替代標點。"))

    if any(
        _has_lowercase_after_colon(str(title or ""))
        for title in title_texts or ()
    ):
        findings.append(
            _result("【格式需查核】標題冒號後第一個字母應大寫。")
        )

    findings.extend(
        _result(f"【格式需查核】{issue}")
        for issue in _title_question_mark_issues(text, title_texts)
    )

    # 網址和 DOI 裡的直撇號不算，只拿掉那一段，其他文字照樣檢查
    text_without_links = re.sub(
        r"https?://\S+|(?:dx\.)?doi\.org/\S+|\bdoi\s*:\s*\S+|www\.\S+",
        "",
        text,
        flags=re.I,
    )
    if "'" in text_without_links:
        findings.append(_result("【格式需查核】英文撇號應使用彎引號 ’。"))

    if re.search(r"\bdoi\s*:\s*10\.\d{4,9}/", text, flags=re.I):
        findings.append(
            _result(
                "【格式需查核】DOI 應使用 https://doi.org/ 格式，"
                "不應寫成 doi:10.…。"
            )
        )

    if doc_type == "journal-article":
        journal_tail = text
        if journal_name:
            journal_start = text.rfind(journal_name)
            if journal_start >= 0:
                journal_tail = text[journal_start + len(journal_name):]

        volume_issue = VOLUME_ISSUE_PATTERN.search(journal_tail)
        if volume_issue:
            if volume_issue.group("spacing") != " ":
                findings.append(
                    _result("【格式需查核】Volume 與 Issue 括號之間應有半形空格。")
                )

            after_issue = journal_tail[volume_issue.end():]
            if re.match(r"\s+:", after_issue):
                findings.append(
                    _result("【格式需查核】Issue 括號後的冒號前不應有空格。")
                )
            elif re.match(r"\s*,", after_issue) and not re.match(
                r"\s*,\s*Article\s", after_issue, flags=re.I
            ):
                # 「, Article 編號」是電子期刊的正確寫法（文獻細則 34），不報
                findings.append(
                    _result("【格式需查核】Issue 括號後應使用冒號，不能使用逗號。")
                )
            else:
                colon = re.match(r":(?P<spacing>\s*)(?=\S)", after_issue)
                if colon and colon.group("spacing") != " ":
                    findings.append(
                        _result(
                            "【格式需查核】Issue 括號後接冒號，冒號後應有半形空格。"
                            "若為電子期刊論文，括號後改為接 “, Article + 編號.”"
                        )
                    )
        issue_value = str(issue_value or "").strip()
        if (
            len(re.findall(r"\d+", issue_value)) > 1
            and not ISSUE_RANGE_PATTERN.fullmatch(issue_value)
        ):
            findings.append(
                _result("【格式需查核】期數跨期應使用 dash（例如 2-3）。")
            )
        if journal_name:
            journal_start = text.rfind(journal_name)
            if journal_start >= 0:
                before_journal = text[:journal_start].rstrip()
                after_journal = text[journal_start + len(journal_name):]
                remaining_text = after_journal.strip(" \t\r\n.,;:。")
                if before_journal and not before_journal.endswith("."):
                    findings.append(
                        _result(
                            "【格式需查核】期刊名前應以句點與文章標題分隔。"
                        )
                    )
                if (
                    remaining_text
                    and not after_journal.lstrip().startswith((",", "，"))
                ):
                    findings.append(
                        _result(
                            "【格式需查核】期刊名後若有其他文字，"
                            "期刊名與後續文字間應以逗號分隔。"
                        )
                    )

    doi_or_url = URL_PATTERN.search(text)
    if doi_or_url and rich_text_runs:
        for url_match in URL_PATTERN.finditer(text):
            url_end = url_match.end()
            while url_end > url_match.start() and text[url_end - 1] in ".,;:。":
                url_end -= 1
            if _range_has_underline(rich_text_runs, url_match.start(), url_end):
                findings.append(_result("【格式需查核】DOI 或網址不應加底線。"))
                break

    has_retrieval_date = bool(retrieval_date_match)
    url_is_terminal = bool(
        doi_or_url and not text[doi_or_url.end():].strip()
    )
    url_has_trailing_punctuation = bool(
        doi_or_url
        and doi_or_url.group().endswith((".", ",", ";", ":", "。"))
    )

    if doi_or_url and url_is_terminal and not has_retrieval_date:
        if url_has_trailing_punctuation:
            findings.append(
                _result("【格式需查核】DOI 或網址後方不應加句點或其他標點。")
            )
    elif text.endswith(
        "。" if is_chinese(author_part) else "."
    ):
        return findings
    else:
        punctuation = "。" if is_chinese(author_part) else "."
        findings.append(
            _result(f"【格式需查核】除非結尾為網址，否則文獻最後應有句點 “{punctuation}”。")
        )

    return findings
