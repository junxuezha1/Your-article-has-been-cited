"""
第二阶段：在本地作者库里按姓名找被引作者，标出第几作者；同名的学者全部列出，并标学科是否相符
"""

import os
import re

import pandas as pd

from db_lookup import AuthorDatabase, create_database
from discipline import JOURNAL_SHEET, compatible, journal_classes, load_rules, split_items


def lookup_emails(references_csv: str, config: dict, author_db: AuthorDatabase = None) -> pd.DataFrame:
    """
    读取参考文献 CSV，逐条通过本地数据库检索作者邮箱。
    同一篇参考文献有多个作者时，每个找到邮箱的作者单独生成一行；同名的多个学者各生成一行。
    返回包含邮箱信息的 DataFrame。
    """
    if author_db is None:
        db_dir = config.get("paths", {}).get("local_db_dir", "数据")
        if os.path.exists(db_dir):
            author_db = create_database(db_dir)
        else:
            print(f"[警告] 本地数据库目录不存在: {db_dir}，所有记录将标记为未找到邮箱")

    df = pd.read_csv(references_csv, encoding="utf-8-sig")
    df[["journal", "article_clc"]] = df[["journal", "article_clc"]].fillna("")
    journal_rules = load_rules()[JOURNAL_SHEET]
    print(f"共加载 {len(df)} 条参考文献记录")

    result_rows = []

    for idx, row in df.iterrows():
        authors = str(row.get("authors", "")).strip()
        title = str(row.get("title", "")).strip()

        if not authors:
            new_row = row.to_dict()
            new_row.update({"corresponding_author": "", "email": "", "matched_name": "",
                            "lookup_source": "", "lookup_status": "跳过：作者字段为空"})
            result_rows.append(new_row)
            continue

        print(f"  [{idx + 1}/{len(df)}] 检索: {title[:50]}...")

        found_any = False
        if author_db:
            target, basis = _discipline_target(row["journal"], row["article_clc"], journal_rules)
            for position, author_name in _parse_author_names(authors):
                candidates = author_db.candidates(author_name)
                _mark_discipline(candidates, target)
                # 同名的学者每人一行，默认都发通知；到预览通知一步再挑其中一个。
                for candidate in candidates:
                    new_row = row.to_dict()
                    new_row.update({
                        "matched_name": author_name, "corresponding_author": author_name,
                        "email": candidate["email"],
                        "matched_institution": candidate["institution"],
                        "matched_source_url": candidate["source_url"],
                        "author_position": position,
                        "same_name_count": len(candidates),
                        "discipline_verdict": candidate["verdict"],
                        "lookup_source": "本地数据库",
                        "lookup_status": "成功" if len(candidates) == 1 else f"同名 {len(candidates)} 人",
                        "lookup_basis": basis,
                    })
                    result_rows.append(new_row)
                    found_any = True
                if candidates:
                    print(f"    ✓ {author_name}（{position}）找到 {len(candidates)} 个邮箱")

        if not found_any:
            new_row = row.to_dict()
            new_row.update({"corresponding_author": "", "email": "", "matched_name": "",
                            "lookup_source": "", "lookup_status": "未找到邮箱"})
            result_rows.append(new_row)

    result_df = pd.DataFrame(result_rows)
    for col in ["corresponding_author", "email", "matched_name", "lookup_source", "lookup_status"]:
        if col not in result_df.columns:
            result_df[col] = ""
    return result_df


def _discipline_target(journal: str, article_clc: str, journal_rules: list) -> tuple[list[str], str]:
    """被引论文的学科：刊名看得出就用刊名，综合性刊物退回本刊文章的中图分类号。"""
    from_journal = journal_classes(journal, journal_rules)
    if from_journal:
        return from_journal, f"被引刊名《{journal}》→ {'、'.join(from_journal)}"
    if article_clc:
        return split_items(article_clc), f"本刊文章中图分类号 {article_clc}"
    return [], "刊名看不出学科，本刊文章也没读到中图分类号"


def _mark_discipline(candidates: list[dict], target: list[str]):
    """给每个候选标学科是否相符，供挑选同名作者时参考，不决定发不发。"""
    for candidate in candidates:
        if not target:
            candidate["verdict"] = "学科无法判断"
        elif not candidate["clc"]:
            candidate["verdict"] = "学者未标学科"
        elif compatible(candidate["clc"], target):
            candidate["verdict"] = "学科相符"
        else:
            candidate["verdict"] = "学科不符"


POSITION_NUMERALS = "一二三四五六七八九十"


def _position_label(position: int) -> str:
    if position <= len(POSITION_NUMERALS):
        return f"{POSITION_NUMERALS[position - 1]}作"
    return f"第{position}作者"


def _parse_author_names(authors_str: str) -> list[tuple[str, str]]:
    """将 authors 字段拆成（第几作者，姓名），按著录顺序排位，支持分号或逗号分隔"""
    if not authors_str or authors_str.strip() in ("", "nan"):
        return []
    names = [n.strip() for n in re.split(r"[;,，；、]", authors_str)]
    # 过滤无意义的占位词
    skip_tokens = {"等", "et al", "et al.", "others"}
    names = [name for name in names if name and name.lower() not in skip_tokens]
    seen = set()
    result = []
    for position, name in enumerate(names, 1):
        if name not in seen:
            seen.add(name)
            result.append((_position_label(position), name))
    return result


def save_results(df: pd.DataFrame, emails_csv: str, failed_csv: str):
    """保存检索结果：成功的和失败的分别存储"""
    dir_name = os.path.dirname(emails_csv)
    if dir_name:
        os.makedirs(dir_name, exist_ok=True)

    found = df[df["email"] != ""].copy()
    not_found = df[df["email"] == ""].copy()

    found.to_csv(emails_csv, index=False, encoding="utf-8-sig")
    not_found.to_csv(failed_csv, index=False, encoding="utf-8-sig")

    print(f"\n检索完成:")
    print(f"  ✓ 找到邮箱: {len(found)} 条 → {emails_csv}")
    print(f"  ✗ 未找到邮箱: {len(not_found)} 条 → {failed_csv}")

    return found, not_found


def merge_manual_supplement(emails_csv: str, supplement_csv: str) -> pd.DataFrame:
    """将人工补充的邮箱数据合并到主数据"""
    df_main = pd.read_csv(emails_csv, encoding="utf-8-sig")

    if not os.path.exists(supplement_csv):
        print(f"未找到人工补充文件: {supplement_csv}")
        return df_main

    df_supp = pd.read_csv(supplement_csv, encoding="utf-8-sig")
    print(f"加载 {len(df_supp)} 条人工补充记录")

    required_cols = {"title", "email"}
    if not required_cols.issubset(set(df_supp.columns)):
        print(f"错误：补充文件需要包含以下列: {required_cols}")
        return df_main

    new_rows = []
    for _, row in df_supp.iterrows():
        if pd.notna(row["email"]) and str(row["email"]).strip():
            new_rows.append(row.to_dict())

    if new_rows:
        df_new = pd.DataFrame(new_rows)
        df_merged = pd.concat([df_main, df_new], ignore_index=True)
        df_merged.to_csv(emails_csv, index=False, encoding="utf-8-sig")
        print(f"✓ 合并完成，总计 {len(df_merged)} 条有邮箱的记录")
        return df_merged

    print("补充文件中没有有效的邮箱记录")
    return df_main
