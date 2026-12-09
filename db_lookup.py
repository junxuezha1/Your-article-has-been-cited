"""
db_lookup.py - Local Excel database lookup module for author email queries.
Loads local `.xls` author databases and queries them by name.
"""

import os
import sqlite3
import warnings
from difflib import SequenceMatcher
from pathlib import Path
from typing import Optional

import pandas as pd

from discipline import SCHOLAR_SHEET, classify, load_rules


class AuthorDatabase:
    """Loads and queries local Excel author databases."""

    def __init__(self, data_dir: str):
        self.data_dir = data_dir
        self.df: pd.DataFrame = pd.DataFrame()
        self.load()

    def load(self):
        """Load all xls files from data_dir into a unified DataFrame."""
        frames = []
        self.df = pd.DataFrame()
        self._exact_matches = {}
        self.has_scholar_catalog = False

        catalog = Path(self.data_dir).expanduser() / "scholar-emails.sqlite"
        if catalog.is_file():
            with sqlite3.connect(catalog.resolve().as_uri() + "?mode=ro", uri=True) as connection:
                frame = pd.read_sql_query(
                    "SELECT name, email, school, college, unit, source_url, observed_at FROM scholars",
                    connection,
                ).fillna("")
            frame["institution"] = frame.apply(
                lambda row: " · ".join(dict.fromkeys(str(row[k]).strip() for k in ("school", "college", "unit") if str(row[k]).strip())),
                axis=1,
            )
            frame["address"] = ""
            frame["phone"] = ""
            # 学科只看学院和补充单位；校名里的“财经”“师范”“政法”不代表个人学科。
            frame["discipline_text"] = frame["college"] + " " + frame["unit"]
            frames.append(frame)
            self.has_scholar_catalog = True
            print(f"[db_lookup] Loaded {len(frame)} scholar email records")

        # --- Format A: persons (1).xls, persons (2).xls, persons (3).xls ---
        # Row 0 = title row "人员列表" (skip), Row 1 = header: 姓名, 性别, 通讯地址, 电话, 邮政编码, 邮箱, 学科专业, 手机号码, ...
        persons_files = [
            "persons (1).xls",
            "persons (2).xls",
            "persons (3).xls",
        ]
        for fname in persons_files:
            fpath = os.path.join(self.data_dir, fname)
            if not os.path.exists(fpath):
                print(f"[db_lookup] Warning: file not found, skipping: {fpath}")
                continue
            try:
                with warnings.catch_warnings():
                    warnings.simplefilter("ignore")
                    raw = pd.read_excel(fpath, header=1, engine="xlrd", dtype=str)
                # Normalise column names (strip whitespace)
                raw.columns = [str(c).strip() for c in raw.columns]
                frame = pd.DataFrame({
                    "name":        raw.get("姓名"),
                    "email":       raw.get("邮箱"),
                    "address":     raw.get("通讯地址"),
                    "phone":       raw.get("手机号码").fillna(raw.get("电话", ""))
                                   if "手机号码" in raw.columns else raw.get("电话"),
                    "institution": raw.get("学科专业"),
                })
                frame["discipline_text"] = frame["institution"]
                frames.append(frame)
                print(f"[db_lookup] Loaded {len(frame)} rows from {fname}")
            except Exception as exc:
                print(f"[db_lookup] Warning: could not read {fpath}: {exc}")

        # --- Format B: 20260401115600.xls ---
        # Row 0 = description text (skip), Row 1 = header, data from Row 2
        format_b_file = "20260401115600.xls"
        fpath_b = os.path.join(self.data_dir, format_b_file)
        if not os.path.exists(fpath_b):
            print(f"[db_lookup] Warning: file not found, skipping: {fpath_b}")
        else:
            try:
                with warnings.catch_warnings():
                    warnings.simplefilter("ignore")
                    raw = pd.read_excel(
                        fpath_b, header=1, skiprows=[0], engine="xlrd", dtype=str
                    )
                raw.columns = [str(c).strip() for c in raw.columns]
                frame = pd.DataFrame({
                    "name":        raw.get("姓名（中文）"),
                    "email":       raw.get("E-mail"),
                    "address":     raw.get("通信地址"),
                    "phone":       raw.get("手机号"),
                    "institution": raw.get("单位名称"),
                })
                frame["discipline_text"] = frame["institution"]
                frames.append(frame)
                print(f"[db_lookup] Loaded {len(frame)} rows from {format_b_file}")
            except Exception as exc:
                print(f"[db_lookup] Warning: could not read {fpath_b}: {exc}")

        if frames:
            self.df = pd.concat(frames, ignore_index=True)
            # Drop rows where both name and email are missing
            self.df.dropna(subset=["name", "email"], how="all", inplace=True)
            # Strip whitespace from string columns
            for col in self.df.columns:
                self.df[col] = self.df[col].fillna("").astype(str).str.strip().replace("nan", "")
            scholar_rules = load_rules()[SCHOLAR_SHEET]
            labels = {text: classify(text, scholar_rules) for text in self.df["discipline_text"].unique()}
            for row in self.df.to_dict("records"):
                if row.get("name") and row.get("email"):
                    row["clc"] = labels[row["discipline_text"]]
                    self._exact_matches.setdefault(row["name"], []).append(row)
            print(f"[db_lookup] Total records loaded: {len(self.df)}")
        else:
            print("[db_lookup] Warning: no data files were loaded.")

    def _row_to_dict(self, row: pd.Series) -> dict:
        return {
            "name":        row.get("name", ""),
            "email":       row.get("email", ""),
            "address":     row.get("address", ""),
            "phone":       row.get("phone", ""),
            "institution": row.get("institution", ""),
            "source_url":  row.get("source_url", ""),
            "school":      row.get("school", ""),
            "college":     row.get("college", ""),
        }

    def lookup_by_name(self, name: str) -> Optional[dict]:
        """
        Look up an author by name.
        First tries exact match, then substring containment.
        Returns the first match as a dict, or None.
        """
        if self.df.empty or not name:
            return None

        name_stripped = name.strip()

        # 同名多个邮箱须核对，不能任取首条；跨学院的相同邮箱只匹配一次。
        matches = self._exact_matches.get(name_stripped, [])
        if matches:
            emails = {row["email"].casefold() for row in matches}
            return self._row_to_dict(matches[0]) if len(emails) == 1 else None

        # 大规模学者库只自动使用姓名精确匹配。
        if self.has_scholar_catalog:
            return None

        # 2. Substring containment (name in cell OR cell in name)
        mask_sub = self.df["name"].str.contains(name_stripped, na=False, regex=False)
        if mask_sub.any():
            return self._row_to_dict(self.df[mask_sub].iloc[0])

        return None

    def lookup_by_name_fuzzy(
        self, name: str, threshold: float = 0.8
    ) -> list[dict]:
        """
        Return all records whose name similarity to `name` exceeds `threshold`.
        Uses SequenceMatcher ratio for fuzzy matching.
        """
        if self.df.empty or not name:
            return []

        name_stripped = name.strip()
        results = []

        for _, row in self.df.iterrows():
            cell_name = row.get("name", "")
            if not cell_name:
                continue
            ratio = SequenceMatcher(None, name_stripped, cell_name).ratio()
            if ratio >= threshold:
                entry = self._row_to_dict(row)
                entry["_similarity"] = round(ratio, 4)
                results.append(entry)

        # Sort by similarity descending
        results.sort(key=lambda x: x["_similarity"], reverse=True)
        return results

    def candidates(self, name: str) -> list[dict]:
        """姓名精确命中的全部候选，按邮箱合并；同一人跨学院的学科标签取并集。"""
        merged = {}
        for row in self._exact_matches.get(name.strip(), []):
            entry = merged.setdefault(row["email"].casefold(), {**self._row_to_dict(row), "clc": []})
            entry["clc"] += [prefix for prefix in row["clc"] if prefix not in entry["clc"]]
        return list(merged.values())

    def ambiguous_candidates(self, name: str) -> list[dict]:
        """返回同名不同邮箱的候选，供人工按单位和来源网页核对。"""
        matches = self._exact_matches.get(name.strip(), [])
        if len({row["email"].casefold() for row in matches}) <= 1:
            return []
        seen = set()
        candidates = []
        for row in matches:
            key = (row["email"].casefold(), row.get("institution", ""))
            if key not in seen:
                seen.add(key)
                candidates.append(self._row_to_dict(row))
        return candidates


def create_database(data_dir: str) -> "AuthorDatabase":
    """Create and return a loaded AuthorDatabase instance."""
    return AuthorDatabase(data_dir)


def scholar_catalog_summary(data_dir: str) -> dict:
    """读取配置页显示的导入规模，不加载完整作者表。"""
    catalog = Path(data_dir).expanduser() / "scholar-emails.sqlite"
    if not catalog.is_file():
        return {}
    try:
        with sqlite3.connect(catalog.resolve().as_uri() + "?mode=ro", uri=True) as connection:
            records, schools = connection.execute(
                "SELECT count(*), count(DISTINCT school) FROM scholars"
            ).fetchone()
        return {"records": records, "schools": schools}
    except sqlite3.Error as exc:
        return {"error": f"学者邮箱库读取失败：{exc}"}


if __name__ == "__main__":
    import sys

    # Default data dir: '数据' subfolder next to this script
    script_dir = os.path.dirname(os.path.abspath(__file__))
    default_data_dir = os.path.join(script_dir, "数据")
    data_dir = sys.argv[1] if len(sys.argv) > 1 else default_data_dir

    print(f"Loading database from: {data_dir}")
    db = create_database(data_dir)
    print(f"\nTotal records in database: {len(db.df)}")

    # Quick smoke test
    if len(db.df) > 0:
        sample_name = db.df["name"].dropna().iloc[0]
        print(f"\nSample lookup for name: '{sample_name}'")
        result = db.lookup_by_name(sample_name)
        print(f"  Result: {result}")
