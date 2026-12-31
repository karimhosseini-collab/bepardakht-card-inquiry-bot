from __future__ import annotations

import sqlite3
from pathlib import Path

from openpyxl import load_workbook

STATUSES = {
    "ready",
    "uploaded",
    "waiting",
    "report_ready",
    "saved",
    "uncertain",
    "error",
}

ALLOWED_TRANSITIONS = {
    "ready": {"uploaded", "error"},
    "uploaded": {"waiting", "uncertain", "error"},
    "waiting": {"report_ready", "uncertain", "error"},
    "uncertain": {"waiting", "report_ready", "error"},
    "report_ready": {"saved", "error"},
    "saved": set(),
    "error": set(),
}


def _validate_output(path: Path) -> None:
    if not path.is_file() or path.stat().st_size == 0:
        raise ValueError("فایل خروجی وجود ندارد یا خالی است.")
    try:
        workbook = load_workbook(path, read_only=True, data_only=True)
        if not workbook.sheetnames:
            raise ValueError("فایل خروجی هیچ برگه‌ای ندارد.")
        sheet = workbook[workbook.sheetnames[0]]
        next(sheet.iter_rows(values_only=True), None)
        workbook.close()
    except Exception as exc:
        raise ValueError("فایل خروجی اکسل معتبر نیست.") from exc


def transition_batch(
    database: Path,
    batch_no: int,
    new_status: str,
    *,
    output_file: Path | None = None,
    error: str | None = None,
    confirmed: bool = False,
) -> str:
    """Apply one guarded, atomic state transition for a batch.

    Leaving 'uncertain' requires explicit confirmation after checking the portal.
    No transition from 'saved' or 'error' is automatic.
    """
    if new_status not in STATUSES:
        raise ValueError(f"وضعیت ناشناخته است: {new_status}")
    if new_status == "saved":
        if output_file is None:
            raise ValueError("برای ثبت وضعیت saved باید فایل خروجی معرفی شود.")
        _validate_output(output_file)

    with sqlite3.connect(database, timeout=30) as db:
        db.execute("BEGIN IMMEDIATE")
        row = db.execute(
            "SELECT status, input_file FROM batches WHERE batch_no=?", (batch_no,)
        ).fetchone()
        if row is None:
            raise KeyError(f"بسته {batch_no} پیدا نشد.")
        current, input_file = row
        if current not in ALLOWED_TRANSITIONS:
            raise ValueError(f"وضعیت فعلی بسته نامعتبر است: {current}")
        if new_status == "uploaded" and current == "ready":
            unfinished = db.execute(
                "SELECT batch_no, status FROM batches "
                "WHERE batch_no < ? AND status != ? "
                "ORDER BY batch_no LIMIT 1",
                (batch_no, "saved"),
            ).fetchone()
            if unfinished is not None:
                raise RuntimeError(
                    f"ترتیب پردازش رعایت نشده است؛ بسته {unfinished[0]} "
                    f"هنوز تکمیل نشده (وضعیت: {unfinished[1]})."
                )

        if current == "uncertain" and not confirmed:
            raise RuntimeError(
                "وضعیت پرتال مبهم است؛ قبل از ادامه باید وضعیت واقعی بررسی و تأیید شود."
            )
        if new_status == "saved" and output_file.name != input_file:
            raise ValueError(
                f"نام خروجی باید دقیقاً با نام بسته ورودی یکسان باشد: {input_file}"
            )
        if new_status not in ALLOWED_TRANSITIONS[current]:
            raise RuntimeError(
                f"تغییر وضعیت غیرمجاز است: {current} → {new_status}"
            )

        db.execute(
            """UPDATE batches
               SET status=?, output_file=COALESCE(?, output_file), error=?
               WHERE batch_no=? AND status=?""",
            (
                new_status,
                str(output_file) if output_file else None,
                error,
                batch_no,
                current,
            ),
        )
        db.commit()
        return new_status


def next_batch_action(database: Path) -> dict[str, object]:
    """Describe the only safe action for the earliest unfinished batch.

    This is a read-only recovery helper: it never uploads, retries, or changes state.
    """
    actions = {
        "ready": "upload",
        "uploaded": "wait_for_report",
        "waiting": "wait_for_report",
        "report_ready": "download_report",
        "uncertain": "inspect_portal",
        "error": "stop_on_error",
    }
    with sqlite3.connect(database, timeout=30) as db:
        row = db.execute(
            "SELECT batch_no, status FROM batches "
            "WHERE status != ? ORDER BY batch_no LIMIT 1",
            ("saved",),
        ).fetchone()
    if row is None:
        return {"batch_no": None, "status": "complete", "action": "complete"}
    batch_no, status = row
    return {
        "batch_no": batch_no,
        "status": status,
        "action": actions[status],
    }
