"""学科判别：按项目根目录《学科规则.xlsx》把学院名、被引刊名对到中图分类号前缀。"""

import re
from pathlib import Path

from openpyxl import load_workbook

RULES_PATH = Path(__file__).parent / "学科规则.xlsx"
SCHOLAR_SHEET = "学院"
JOURNAL_SHEET = "刊名"

ITEM_SEPARATOR = re.compile(r"[、,，;；\s]+")
CLC_PATTERN = re.compile(r"中\s*图\s*分\s*类\s*号[】\]）)]?\s*[:：]?\s*([A-Z][A-Z0-9.\-/+;；,，、 ]{0,40})")
JOURNAL_EDITION = re.compile(r"[（(].*")


def split_items(text: str) -> list[str]:
    return [item for item in ITEM_SEPARATOR.split(text) if item]


def load_rules() -> dict:
    """读出两张表，每行是（关键词列表，中图前缀列表）；表格尾部的空行不算规则。"""
    book = load_workbook(RULES_PATH, read_only=True)
    rules = {
        sheet: [
            (split_items(str(keywords)), split_items(str(prefixes)))
            for keywords, prefixes in book[sheet].iter_rows(min_row=2, max_col=2, values_only=True)
            if keywords and prefixes
        ]
        for sheet in (SCHOLAR_SHEET, JOURNAL_SHEET)
    }
    book.close()
    return rules


def classify(text: str, rules: list) -> list[str]:
    """文字里出现某行任一关键词，就取该行的中图前缀；多行命中取并集。"""
    prefixes = []
    for keywords, rule_prefixes in rules:
        if any(keyword in text for keyword in keywords):
            prefixes += [prefix for prefix in rule_prefixes if prefix not in prefixes]
    return prefixes


def journal_classes(journal: str, rules: list) -> list[str]:
    """刊名括号里的版别（如“哲学社会科学版”）不代表学科，先去掉再判断。"""
    return classify(JOURNAL_EDITION.sub("", journal), rules)


def read_clc(lines: list[str]) -> str:
    """从本刊文章的文字里读出中图分类号；一篇多个号用分号连接，没写则为空。"""
    match = CLC_PATTERN.search("\n".join(lines))
    if not match:
        return ""
    return ";".join(item for item in split_items(match.group(1)) if item[0].isupper())


def compatible(first: list[str], second: list[str]) -> bool:
    """两组中图号只要有一对互为前缀就算同一学科，如 D9 与 D922.17。"""
    return any(a.startswith(b) or b.startswith(a) for a in first for b in second)
