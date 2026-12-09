import sqlite3

import pandas as pd
import pytest

import app as app_module
from db_lookup import AuthorDatabase, scholar_catalog_summary
from lookup_authors import lookup_emails, save_results
from tools.import_scholar_catalog import import_catalog


@pytest.fixture
def catalog(tmp_path):
    directory = tmp_path / "作者库"
    directory.mkdir()
    with sqlite3.connect(directory / "scholar-emails.sqlite") as db:
        db.execute("CREATE TABLE scholars(name,email,school,college,unit,source_url,observed_at)")
        db.executemany("INSERT INTO scholars VALUES (?,?,?,?,?,?,?)", [
            ("王明", "a@example.edu", "甲大学", "甲学院", "", "https://example.edu/a", "2026-08-01"),
            ("王明", "b@example.edu", "乙大学", "乙学院", "", "https://example.edu/b", "2026-08-01"),
            ("张唯一", "unique@example.edu", "甲大学", "甲学院", "", "https://example.edu/c", "2026-08-01"),
            ("张唯一", "unique@example.edu", "甲大学", "乙学院", "", "https://example.edu/c", "2026-08-01"),
            ("王明明", "long@example.edu", "丙大学", "丙学院", "", "https://example.edu/d", "2026-08-01"),
        ])
    return directory


def test_catalog_lookup_keeps_homonyms_out_of_automatic_results(catalog):
    db = AuthorDatabase(str(catalog))
    assert len(db.df) == 5
    assert db.lookup_by_name("王明") is None
    assert len(db.ambiguous_candidates("王明")) == 2
    match = db.lookup_by_name("张唯一")
    assert match["email"] == "unique@example.edu"
    assert "甲大学" in match["institution"]
    assert match["source_url"] == "https://example.edu/c"
    assert db.lookup_by_name("王") is None
    assert db.lookup_by_name("不存在") is None


def test_mixed_reference_retains_both_match_and_ambiguous_author(catalog, tmp_path):
    references = tmp_path / "refs.csv"
    pd.DataFrame([{"authors": "王明，张唯一", "title": "测试引用"}]).to_csv(references, index=False)
    result = lookup_emails(str(references), {"paths": {"local_db_dir": str(catalog)}})
    found, failed = save_results(result, str(tmp_path / "found.csv"), str(tmp_path / "failed.csv"))
    assert len(found) == len(failed) == 1
    assert found.iloc[0]["email"] == "unique@example.edu"
    assert found.iloc[0]["matched_source_url"] == "https://example.edu/c"
    assert failed.iloc[0]["email"] == ""
    assert failed.iloc[0]["authors"] == "王明"
    assert "同名多个邮箱" in failed.iloc[0]["lookup_status"]
    assert "甲大学" in failed.iloc[0]["lookup_candidates"]
    assert "乙大学" in failed.iloc[0]["lookup_candidates"]


def test_import_preserves_rows_and_makes_backup_on_repeat(catalog, tmp_path):
    source = catalog / "scholar-emails.sqlite"
    original = source.read_bytes()
    destination = tmp_path / "导入"
    report = import_catalog(source, destination)
    assert report["records"] == 5
    assert report["schools"] == 3
    assert report["ambiguous_names"] == 1
    assert scholar_catalog_summary(str(destination)) == {"records": 5, "schools": 3}
    again = import_catalog(source, destination)
    assert again["records"] == 5
    assert "previous_database_backup" in again
    assert source.read_bytes() == original


def test_invalid_import_keeps_existing_catalog(catalog, tmp_path):
    destination = tmp_path / "导入"
    source = catalog / "scholar-emails.sqlite"
    import_catalog(source, destination)
    before = (destination / source.name).read_bytes()
    with sqlite3.connect(source) as db:
        db.execute("UPDATE scholars SET email = 'invalid' WHERE name = '王明'")
    with pytest.raises(ValueError, match="格式异常"):
        import_catalog(source, destination)
    assert (destination / source.name).read_bytes() == before


def test_web_pages_show_catalog_counts_without_exposing_records(catalog, tmp_path, monkeypatch):
    monkeypatch.setattr(app_module, "RUNTIME_DIR", tmp_path)
    monkeypatch.setattr(app_module, "load_config", lambda: {"paths": {"local_db_dir": str(catalog)}})
    client = app_module.app.test_client()
    for path in ("/config", "/lookup", "/lookup?journal=csu_social"):
        response = client.get(path)
        assert response.status_code == 200
        body = response.get_data(as_text=True)
        assert "学者邮箱库" in body
        assert "同名" in body
        assert "unique@example.edu" not in body
