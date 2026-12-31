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

            output = root / "batch_000001.xlsx"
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


    def test_later_batch_cannot_upload_before_previous_batch_is_saved(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            source = root / "source.xlsx"
            workbook = Workbook()
            sheet = workbook.active
            sheet.append(["شماره پیگیری"])
            for number in range(1, 32):
                sheet.append([f"REF-{number}"])
            workbook.save(source)
            work = root / "work"
            prepare(source, work)
            database = work / "state.sqlite3"

            with self.assertRaises(RuntimeError):
                transition_batch(database, 2, "uploaded")

            transition_batch(database, 1, "uploaded")
            transition_batch(database, 1, "waiting")
            transition_batch(database, 1, "report_ready")
            output = root / "batch_000001.xlsx"
            result = Workbook()
            result.active.append(["شماره پیگیری", "نتیجه"])
            result.active.append(["REF-1", "تأیید"])
            result.save(output)
            transition_batch(database, 1, "saved", output_file=output)

            self.assertEqual(transition_batch(database, 2, "uploaded"), "uploaded")

    def test_saved_rejects_output_with_different_filename(self):
        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            database = self.make_batch(root)
            transition_batch(database, 1, "uploaded")
            transition_batch(database, 1, "waiting")
            transition_batch(database, 1, "report_ready")
            output = root / "wrong_name.xlsx"
            workbook = Workbook()
            workbook.active.append(["شماره پیگیری", "نتیجه"])
            workbook.active.append(["REF-1", "تأیید"])
            workbook.save(output)

            with self.assertRaises(ValueError):
                transition_batch(database, 1, "saved", output_file=output)


    def test_resume_helper_never_recommends_duplicate_upload(self):
        from batch_state import next_batch_action

        with tempfile.TemporaryDirectory() as tmp:
            root = Path(tmp)
            source = root / "source.xlsx"
            workbook = Workbook()
            sheet = workbook.active
            sheet.append(["شماره پیگیری"])
            sheet.append(["REF-1"])
            workbook.save(source)
            work = root / "work"
            prepare(source, work)
            database = work / "state.sqlite3"

            self.assertEqual(
                next_batch_action(database),
                {"batch_no": 1, "status": "ready", "action": "upload"},
            )
            transition_batch(database, 1, "uploaded")
            self.assertEqual(next_batch_action(database)["action"], "wait_for_report")
            transition_batch(database, 1, "waiting")
            self.assertEqual(next_batch_action(database)["action"], "wait_for_report")
            transition_batch(database, 1, "uncertain")
            self.assertEqual(next_batch_action(database)["action"], "inspect_portal")


if __name__ == "__main__":
    unittest.main()
