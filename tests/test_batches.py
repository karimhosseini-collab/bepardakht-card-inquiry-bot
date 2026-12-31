import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook, load_workbook

from main import prepare, merge, connect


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


class MergeTests(unittest.TestCase):
    def test_merges_output_files(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            output_dir = root / "work" / "outputs"
            output_dir.mkdir(parents=True)
            for batch, values in [
                ("batch_000001.xlsx", [["id", "result"], [1, "A"]]),
                ("batch_000002.xlsx", [["id", "result"], [2, "B"]]),
            ]:
                wb = Workbook()
                ws = wb.active
                for row in values:
                    ws.append(row)
                wb.save(output_dir / batch)

            destination = root / "final.xlsx"
            merge(root / "work", destination)
            wb = load_workbook(destination, read_only=True, data_only=True)
            rows = list(wb.active.iter_rows(values_only=True))
            wb.close()
            self.assertEqual(rows, [("id", "result"), (1, "A"), (2, "B")])


if __name__ == "__main__":
    unittest.main()
