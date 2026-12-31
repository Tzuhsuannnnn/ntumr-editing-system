"""同一筆引註合寫多個年份，例如 (Smith, 2020, 2024)。"""
import regex as reg


YEAR = r"(?:19|20)\d{2}[a-z]?"
# 英文規定用「, 」、中文規定用「，」；其他寫法也讀進來，才報得出分隔符號錯誤
_SEPARATOR = (
    r"\s*(?:,\s*(?:and|&)|，\s*(?:與|和|及)|[,，、;；&＆]|and|與|和|及)\s*"
)


# 省略寫法的後綴：2020a, b 的 b。後面要接分隔符號或結尾，才不會誤認其他文字
_SUFFIX = (
    r"(?<![A-Za-z0-9])[b-z]"
    r"(?=\s*(?:[,，、;；&＆)）]|and\b|與|和|及|$))"
)


def _year_with_suffixes(year):
    """一個年份，有後綴時可再接其他後綴：2020a, b, c。"""
    return rf"(?:{year})(?:(?<=\d[a-z])(?:{_SEPARATOR}{_SUFFIX})+)?"


def year_list(year=YEAR):
    """年份後面可再接其他年份的 pattern。"""
    item = _year_with_suffixes(year)
    return rf"{item}(?:{_SEPARATOR}{item}(?![A-Za-z0-9]))*"


def segment_split_pattern(year=YEAR):
    """括號內分開各筆引註的分號；分號兩邊都只是年份時（2020; 2024）不切開。"""
    return (
        rf"(?<!(?:{_year_with_suffixes(year)})\s*)[;；]"
        rf"|[;；](?!\s*(?:{year_list(year)}|{_SUFFIX})\s*(?:[,，、;；&＆]|and|$))"
    )


def collapse_years(text):
    """把合寫的多個年份縮成第一個，讓格式規則當成一般引註檢查。"""
    return reg.sub(
        rf"(?<![A-Za-z0-9]){year_list()}",
        lambda match: reg.match(YEAR, match.group(0), flags=reg.I).group(0),
        str(text or ""),
        flags=reg.I,
    )


def join_years(years_text, separator, year=YEAR):
    """把合寫的年份改成用規定的分隔符號連接。"""
    return separator.join(_year_tokens(years_text, year))


def expand_years(years_text, year=YEAR):
    """2020a, b, 2024 讀成 2020a、2020b、2024。"""
    years = []
    for token in _year_tokens(years_text, year):
        if len(token) == 1:
            token = years[-1][:-1] + token
        years.append(token)
    return years


def _year_tokens(years_text, year):
    return reg.findall(rf"{year}|{_SUFFIX}", str(years_text), flags=reg.I)
