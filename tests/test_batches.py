import sqlite3
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook, load_workbook

from main import prepare, merge, connect, default_work_dir
from batch_state import transition_batch


class BatchPreparationTests(unittest.TestCase):
    def test_splits_into_groups_of_thirty_and_keeps_last_partial_batch(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            source = root / "source.xlsx"
            wb = Workbook()
            ws = wb.active
            ws.append(["شماره پیگیری", "مبلغ"])
            for number in range(1, 66):
                ws.append([f"REF-{number}", number * 10])
            wb.save(source)

            work = root / "work"
            prepare(source, work)

            batches = sorted((work / "batches").glob("*.xlsx"))
            self.assertEqual(len(batches), 3)
            counts = []
            for path in batches:
                book = load_workbook(path, read_only=True, data_only=True)
                sheet = book.active
                counts.append(sheet.max_row - 1)
                book.close()
            self.assertEqual(counts, [30, 30, 5])

            db = connect(work)
            statuses = db.execute(
                "SELECT status FROM batches ORDER BY batch_no"
            ).fetchall()
            db.close()
            self.assertEqual(statuses, [("ready",), ("ready",), ("ready",)])

    def test_refuses_batch_size_above_thirty(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            source = root / "source.xlsx"
            wb = Workbook()
            wb.active.append(["header"])
            wb.active.append(["row"])
            wb.save(source)
            with self.assertRaises(ValueError):
                prepare(source, root / "work", 31)

    def test_default_results_folder_is_created_beside_input_file(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            source = root / "استعلام_نمونه.xlsx"
            wb = Workbook()
            ws = wb.active
            ws.append(["شماره پیگیری"])
            for number in range(1, 101):
                ws.append([f"REF-{number}"])
            wb.save(source)

            expected = root / "استعلام_نمونه_نتایج_استعلام"
            self.assertEqual(default_work_dir(source), expected)
            prepare(source)

            batches = sorted((expected / "batches").glob("*.xlsx"))
            self.assertEqual(len(batches), 4)
            self.assertTrue((expected / "state.sqlite3").is_file())
            self.assertEqual(
                [load_workbook(p, read_only=True).active.max_row - 1 for p in batches],
                [30, 30, 30, 10],
            )


class MergeTests(unittest.TestCase):
    def _make_work(self, root: Path):
        source = root / "source.xlsx"
        source_wb = Workbook()
        source_ws = source_wb.active
        source_ws.append(["id"])
        source_ws.append([1])
        source_ws.append([2])
        source_wb.save(source)
        work = root / "work"
        prepare(source, work)
        return work

    def _save_batch_output(self, work: Path, batch_no: int, rows):
        output_dir = work / "outputs"
        output_dir.mkdir(exist_ok=True)
        path = output_dir / f"batch_{batch_no:06d}.xlsx"
        wb = Workbook()
        ws = wb.active
        for row in rows:
            ws.append(row)
        wb.save(path)
        transition_batch(work / "state.sqlite3", batch_no, "uploaded")
        transition_batch(work / "state.sqlite3", batch_no, "waiting")
        transition_batch(work / "state.sqlite3", batch_no, "report_ready")
        transition_batch(work / "state.sqlite3", batch_no, "saved", output_file=path)
        return path

    def test_merges_only_saved_outputs_and_ignores_unverified_files(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            work = self._make_work(root)
            self._save_batch_output(work, 1, [["id", "result"], [1, "A"]])

            # Existing output file is deliberately not marked saved in SQLite.
            unverified = work / "outputs" / "batch_000002.xlsx"
            wb = Workbook()
            wb.active.append(["id", "result"])
            wb.active.append([2, "UNVERIFIED"])
            wb.save(unverified)

            destination = root / "final.xlsx"
            merge(work, destination)
            wb = load_workbook(destination, read_only=True, data_only=True)
            rows = list(wb.active.iter_rows(values_only=True))
            wb.close()
            self.assertEqual(rows, [("id", "result"), (1, "A")])

    def test_merge_fails_if_no_batch_is_saved(self):
        with tempfile.TemporaryDirectory() as tmp:
            work = self._make_work(Path(tmp))
            with self.assertRaises(FileNotFoundError):
                merge(work, Path(tmp) / "final.xlsx")

    def test_merge_fails_if_recorded_saved_output_is_missing(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            work = self._make_work(root)
            transition_batch(work / "state.sqlite3", 1, "uploaded")
            transition_batch(work / "state.sqlite3", 1, "waiting")
            transition_batch(work / "state.sqlite3", 1, "report_ready")
            missing = work / "outputs" / "batch_000001.xlsx"
            with sqlite3.connect(work / "state.sqlite3") as db:
                db.execute(
                    "UPDATE batches SET status='saved', output_file=? WHERE batch_no=1",
                    (str(missing),),
                )
            with self.assertRaises(ValueError):
                merge(work, root / "final.xlsx")


if __name__ == "__main__":
    unittest.main()
