"""把正式学者邮箱 SQLite 汇总库导入作者库目录，保留来源字段。"""

import argparse
import hashlib
import json
import re
import shutil
import sqlite3
import tempfile
from datetime import datetime, timezone
from pathlib import Path


def import_catalog(source: Path, destination_dir: Path) -> dict:
    source = source.expanduser().resolve(strict=True)
    destination_dir = destination_dir.expanduser().resolve()
    destination = destination_dir / "scholar-emails.sqlite"
    if source == destination:
        raise ValueError("源库与目标库不能相同")
    destination_dir.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(prefix=".scholar-import-", dir=destination_dir) as temporary:
        snapshot = Path(temporary) / destination.name
        with sqlite3.connect(source.as_uri() + "?mode=ro", uri=True) as src:
            with sqlite3.connect(snapshot) as dst:
                src.backup(dst)
        with sqlite3.connect(snapshot) as database:
            if database.execute("PRAGMA quick_check").fetchone()[0] != "ok":
                raise ValueError("源数据库完整性检查失败")
            rows = database.execute(
                "SELECT name,email,school,college,source_url,observed_at FROM scholars"
            ).fetchall()
        if not rows:
            raise ValueError("源库没有学者记录")
        email_pattern = re.compile(r"[^\s@,;<>]+@[^\s@,;<>]+\.[^\s@,;<>]+")
        invalid = sum(not (row[0] or "").strip() or not email_pattern.fullmatch((row[1] or "").strip()) for row in rows)
        if invalid:
            raise ValueError(f"发现 {invalid} 条缺姓名或邮箱格式异常的记录，请先核对源库")
        by_name = {}
        for name, email, *_ in rows:
            by_name.setdefault(name.strip(), set()).add(email.strip().casefold())
        imported_at = datetime.now(timezone.utc).isoformat()
        digest = hashlib.sha256()
        with snapshot.open("rb") as handle:
            for block in iter(lambda: handle.read(1024 * 1024), b""):
                digest.update(block)
        report = {
            "source": str(source), "destination": str(destination),
            "imported_at": imported_at, "records": len(rows),
            "schools": len({row[2] for row in rows}),
            "unique_names": len(by_name),
            "unique_name_email_pairs": sum(map(len, by_name.values())),
            "ambiguous_names": sum(len(emails) > 1 for emails in by_name.values()),
            "observed_at_min": min(row[5] for row in rows),
            "observed_at_max": max(row[5] for row in rows),
            "snapshot_sha256": digest.hexdigest(),
            "scope": "保留正式汇总库全部记录及来源；同名不同邮箱在检索时待人工核对。",
        }
        if destination.exists():
            stamp = datetime.now().strftime("%Y%m%d-%H%M%S-%f")
            backup = destination_dir / "backups" / f"scholar-emails-{stamp}.sqlite"
            backup.parent.mkdir(exist_ok=True)
            shutil.copy2(destination, backup)
            report["previous_database_backup"] = str(backup)
        snapshot.chmod(0o600)
        snapshot.replace(destination)
        report_path = destination_dir / "scholar-import-report.json"
        report_path.write_text(json.dumps(report, ensure_ascii=False, indent=2) + "\n")
        report_path.chmod(0o600)
        return report


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", type=Path)
    parser.add_argument("destination_dir", type=Path)
    args = parser.parse_args()
    print(json.dumps(import_catalog(args.source, args.destination_dir), ensure_ascii=False, indent=2))
