from __future__ import annotations

import argparse
import hashlib
import sqlite3
from pathlib import Path

from openpyxl import Workbook, load_workbook

from batch_state import _validate_output

SCHEMA = """
CREATE TABLE IF NOT EXISTS batches (
    batch_no INTEGER PRIMARY KEY,
    input_file TEXT NOT NULL,
    input_sha256 TEXT NOT NULL,
    row_count INTEGER NOT NULL,
    status TEXT NOT NULL,
    output_file TEXT,
    error TEXT
)
"""


def file_hash(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as stream:
        for chunk in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def connect(work: Path) -> sqlite3.Connection:
    work.mkdir(parents=True, exist_ok=True)
    db = sqlite3.connect(work / "state.sqlite3")
    db.execute(SCHEMA)
    db.commit()
    return db


def default_work_dir(source_file: Path) -> Path:
    """Create a dedicated results folder beside the original workbook."""
    return source_file.resolve().parent / f"{source_file.stem}_نتایج_استعلام"


def prepare(source_file: Path, work: Path | None = None, batch_size: int = 30) -> None:
    if not 1 <= batch_size <= 30:
        raise ValueError("اندازه بسته باید بین ۱ تا ۳۰ باشد.")
    if not source_file.is_file():
        raise FileNotFoundError(source_file)
    work = work or default_work_dir(source_file)

    workbook = load_workbook(source_file, read_only=True, data_only=True)
    sheet = workbook[workbook.sheetnames[0]]
    iterator = sheet.iter_rows(values_only=True)
    header = next(iterator, None)
    if header is None:
        workbook.close()
        raise ValueError("فایل اکسل خالی است.")

    batch_dir = work / "batches"
    batch_dir.mkdir(parents=True, exist_ok=True)
    digest = file_hash(source_file)
    db = connect(work)
    batch_no = 0
    pending = []

    def save_batch(rows: list[tuple]) -> None:
        nonlocal batch_no
        if not rows:
            return
        batch_no += 1
        existing = db.execute(
            "SELECT input_sha256 FROM batches WHERE batch_no=?", (batch_no,)
        ).fetchone()
        if existing:
            if existing[0] != digest:
                raise RuntimeError(
                    "فایل اصلی با اجرای قبلی متفاوت است؛ برای فایل جدید پوشه کاری جدا بسازید."
                )
            return

        filename = f"batch_{batch_no:06d}.xlsx"
        output = Workbook()
        target = output.active
        target.title = (sheet.title or "Sheet1")[:31]
        target.append(list(header))
        for row in rows:
            target.append(list(row))
        output.save(batch_dir / filename)

        db.execute(
            """INSERT INTO batches
               (batch_no,input_file,input_sha256,row_count,status)
               VALUES (?,?,?,?,?)""",
            (batch_no, filename, digest, len(rows), "ready"),
        )
        db.commit()

    for row in iterator:
        if row is None or all(value is None for value in row):
            continue
        pending.append(tuple(row))
        if len(pending) == batch_size:
            save_batch(pending)
            pending = []
    save_batch(pending)
    workbook.close()

    total_rows = db.execute("SELECT COALESCE(SUM(row_count),0) FROM batches").fetchone()[0]
    total_batches = db.execute("SELECT COUNT(*) FROM batches").fetchone()[0]
    db.close()
    if total_rows == 0:
        raise ValueError("فایل اکسل ردیف داده ندارد.")
    print(f"ردیف‌های داده: {total_rows:,}")
    print(f"بسته‌ها: {total_batches:,}")
    print(f"مسیر بسته‌ها: {batch_dir}")
    print("این مرحله فقط فایل‌ها را آماده کرده و چیزی به پرتال ارسال نمی‌کند.")


def merge(work: Path, output_file: Path | None = None) -> None:
    """Merge only batches explicitly marked saved with a valid recorded output."""
    output_file = output_file or (work / "نتیجه_نهایی.xlsx")
    db_path = work / "state.sqlite3"
    if not db_path.is_file():
        raise FileNotFoundError(f"فایل وضعیت پیدا نشد: {db_path}")

    with sqlite3.connect(db_path) as db:
        rows = db.execute(
            """SELECT batch_no, input_file, output_file
               FROM batches WHERE status=? ORDER BY batch_no""",
            ("saved",),
        ).fetchall()

    if not rows:
        raise FileNotFoundError("هیچ بسته‌ای با وضعیت ذخیره‌شده و تأییدشده وجود ندارد.")

    approved_files: list[Path] = []
    for batch_no, input_file, recorded_output in rows:
        if not recorded_output:
            raise ValueError(f"مسیر خروجی بسته {batch_no} در بانک وضعیت ثبت نشده است.")
        path = Path(recorded_output)
        if path.name != input_file:
            raise ValueError(
                f"نام خروجی بسته {batch_no} با نام فایل ورودی آن یکسان نیست."
            )
        if not path.is_absolute():
            path = work / path
        _validate_output(path)
        approved_files.append(path)

    result = Workbook()
    target = result.active
    target.title = "نتیجه نهایی"
    header_written = False
    row_count = 0

    for path in approved_files:
        workbook = load_workbook(path, read_only=True, data_only=True)
        try:
            sheet = workbook[workbook.sheetnames[0]]
            for index, row in enumerate(sheet.iter_rows(values_only=True)):
                if index == 0:
                    if not header_written:
                        target.append(list(row))
                        header_written = True
                    continue
                target.append(list(row))
                row_count += 1
        finally:
            workbook.close()

    output_file.parent.mkdir(parents=True, exist_ok=True)
    result.save(output_file)
    print(f"تعداد بسته‌های تأییدشده تجمیع‌شده: {len(approved_files):,}")
    print(f"تعداد ردیف‌های داده: {row_count:,}")
    print(f"فایل نهایی: {output_file}")


def show_status(work: Path) -> None:
    db_path = work / "state.sqlite3"
    if not db_path.is_file():
        raise FileNotFoundError(f"فایل وضعیت پیدا نشد: {db_path}")
    db = sqlite3.connect(db_path)
    rows = db.execute(
        "SELECT status, COUNT(*) FROM batches GROUP BY status ORDER BY status"
    ).fetchall()
    total = db.execute("SELECT COUNT(*) FROM batches").fetchone()[0]
    db.close()
    counts = dict(rows)
    print(f"کل بسته‌های آماده‌شده: {total:,}")
    print(f"آماده: {counts.get('ready', 0):,}")
    print(f"بارگذاری‌شده: {counts.get('uploaded', 0):,}")
    print(f"در انتظار گزارش: {counts.get('waiting', 0):,}")
    print(f"گزارش آماده: {counts.get('report_ready', 0):,}")
    print(f"وضعیت نامشخص؛ نیازمند بررسی پرتال: {counts.get('uncertain', 0):,}")
    print(f"خروجی ذخیره‌شده: {counts.get('saved', 0):,}")
    print(f"خطا: {counts.get('error', 0):,}")


def main() -> None:
    parser = argparse.ArgumentParser(description="ابزار آماده‌سازی فایل‌های بات به‌پرداخت")
    commands = parser.add_subparsers(dest="command", required=True)

    prep = commands.add_parser("prepare", help="تقسیم اکسل به بسته‌های حداکثر ۳۰تایی")
    prep.add_argument("input", type=Path)
    prep.add_argument(
        "--out", type=Path, default=None,
        help="پوشه نتایج؛ در حالت پیش‌فرض کنار فایل ورودی ساخته می‌شود."
    )
    prep.add_argument("--batch-size", type=int, default=30)

    state = commands.add_parser("status", help="نمایش وضعیت بسته‌ها")
    state.add_argument("--work", type=Path, default=Path("work"))

    combine = commands.add_parser("merge", help="تجمیع خروجی بسته‌ها")
    combine.add_argument("--work", type=Path, default=Path("work"))
    combine.add_argument(
        "--output", type=Path, default=None,
        help="مسیر فایل نهایی؛ در حالت پیش‌فرض داخل پوشه نتایج ذخیره می‌شود."
    )

    args = parser.parse_args()
    if args.command == "prepare":
        prepare(args.input, args.out, args.batch_size)
    elif args.command == "merge":
        merge(args.work, args.output)
    else:
        show_status(args.work)


if __name__ == "__main__":
    main()
