import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook

from main import connect, prepare
from batch_state import transition_batch


class BatchStateTests(unittest.TestCase):
    def make_batch(self, root: Path) -> Path:
        source = root / "source.xlsx"
        workbook = Workbook()
        sheet = workbook.active
        sheet.append(["شماره پیگیری"])
        sheet.append(["REF-1"])
        workbook.save(source)
        work = root / "work"
        prepare(source, work)
        return work / "state.sqlite3"

    def test_uncertain_state_requires_confirmation_before_resuming(self):
        with tempfile.TemporaryDirectory() as tmp:
            database = self.make_batch(Path(tmp))
            transition_batch(database, 1, "uploaded")
            transition_batch(database, 1, "waiting")
            transition_batch(database, 1, "uncertain")

            with self.assertRaises(RuntimeError):
                transition_batch(database, 1, "waiting")

            self.assertEqual(
                transition_batch(database, 1, "waiting", confirmed=True),
                "waiting",
            )

    def test_saved_requires_valid_output_and_is_terminal(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            database = self.make_batch(root)
            transition_batch(database, 1, "uploaded")
            transition_batch(database, 1, "waiting")
            transition_batch(database, 1, "report_ready")

            output = root / "result.xlsx"
            workbook = Workbook()
            workbook.active.append(["شماره پیگیری", "نتیجه"])
            workbook.active.append(["REF-1", "نام دارنده"])
            workbook.save(output)

            self.assertEqual(
                transition_batch(database, 1, "saved", output_file=output),
                "saved",
            )
            with self.assertRaises(RuntimeError):
                transition_batch(database, 1, "uploaded")

    def test_invalid_transition_is_rejected(self):
        with tempfile.TemporaryDirectory() as tmp:
            database = self.make_batch(Path(tmp))
            with self.assertRaises(RuntimeError):
                transition_batch(database, 1, "report_ready")


if __name__ == "__main__":
    unittest.main()
