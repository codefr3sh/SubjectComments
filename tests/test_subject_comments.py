"""Run from the project folder with: python -m unittest discover tests

No email is sent and the real DATA folders are not changed.
"""
import contextlib
import io
import os
import shutil
import sys
import tempfile
import types
import unittest
import zipfile
from pathlib import Path
from unittest import mock
from xml.etree import ElementTree

ROOT = Path(__file__).resolve().parent.parent
SAMPLE = ROOT / "Templates" / "ENG_FAL_sample.csv"
HEADER = "Surname,Nickname,Sex,Number,Essay,FINAL,Pleasure,Attention,Disruption,Read\n"

# The script works out its folders from the current directory, and needs a creds module.
# A stand-in is used so that real login details are never loaded.
os.chdir(ROOT)
sys.path.insert(0, str(ROOT))
sys.modules["creds"] = types.SimpleNamespace(
    s_mail="sender", r_mail="receiver", password="none", subject="subject", mail_body="body")

import SubjectComments as sc  # noqa: E402

PRONOUNS = {
    "M": dict(he_she="he", He_She="He", him_her="him", his_her="his", His_Her="His", boy_girl="boy"),
    "F": dict(he_she="she", He_She="She", him_her="her", his_her="her", His_Her="Her", boy_girl="girl"),
}


def xlsx_text(path):
    """Return all the text in a workbook."""
    with zipfile.ZipFile(path) as book:
        return "\n".join(ElementTree.fromstring(book.read("xl/sharedStrings.xml")).itertext())


class ScriptTestCase(unittest.TestCase):
    def setUp(self):
        temp = tempfile.TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.data = Path(temp.name)
        self.csv_dir = self.data / "CSV_FILES"
        self.csv_dir.mkdir()
        self.out_dir = self.data / "OUTPUT"
        self.archive_dir = self.data / "ARCHIVE"
        self.csv_archive_dir = self.csv_dir / "ARCHIVE"

        for name, value in {
            "CSV_DIR": str(self.csv_dir), "OUT_DIR": str(self.out_dir),
            "ARCHIVE_DIR": str(self.archive_dir), "CSV_ARCHIVE_DIR": str(self.csv_archive_dir),
            "ATTACH_LIST": [],
        }.items():
            self.patch(sc, name, value)
        self.smtp = self.patch(sc.yagmail, "SMTP", mock.MagicMock())

    def patch(self, target, name, value):
        patcher = mock.patch.object(target, name, value)
        self.addCleanup(patcher.stop)
        return patcher.start()

    def add_csv(self, name, *rows):
        (self.csv_dir / name).write_text(HEADER + "\n".join(rows) + "\n")

    def run_script(self):
        sc.ATTACH_LIST.clear()
        output = io.StringIO()
        with contextlib.redirect_stdout(output):
            sc.main()
        return output.getvalue()

    def comments(self, *rows, name="ENG_FAL_8"):
        """Run the script for one class and return the text of its workbook."""
        self.add_csv(f"{name}.csv", *rows)
        self.run_script()
        [book] = self.archive_dir.glob("*/*.xlsx")
        return xlsx_text(book)


class PronounTests(ScriptTestCase):
    def test_every_template_uses_the_right_pronouns(self):
        # Return every template at once instead of one at random
        self.patch(sc.random, "choice", "\n".join)
        cases = [("ENG_FAL", .3, "1_fail"), ("ENG_FAL", .45, "2_careful"), ("ENG_FAL", .55, "3_satisfactory"),
                 ("ENG_FAL", .7, "4_good"), ("ENG_FAL", .9, "5_excellent"),
                 ("ENG_HL", .45, "1_fail"), ("ENG_HL", .52, "2_careful"), ("ENG_HL", .57, "3_satisfactory"),
                 ("ENG_HL", .7, "4_good"), ("ENG_HL", .9, "5_excellent")]
        general = ["6_assessmentfail", "7_pleasure", "8_attention", "9_disrupt", "10_read"]
        for sex, words in PRONOUNS.items():
            for class_name, mark, template in cases:
                with self.subTest(sex=sex, class_name=class_name, mark=mark):
                    shutil.rmtree(self.archive_dir, ignore_errors=True)
                    text = self.comments(f"Doe,Sam,{sex},1,0.2,{mark},x,x,x,x", name=class_name)
                    for source in [template] + general:
                        lines = (ROOT / "DATA" / "COMMENT_SOURCE" / f"{source}.txt").read_text().splitlines()
                        expected = "\n".join(lines).strip().format(sname="Sam", ass_name="Essay", **words)
                        self.assertIn(expected, text)

    def test_templates_have_no_hardcoded_pronouns(self):
        for path in (ROOT / "DATA" / "COMMENT_SOURCE").glob("*.txt"):
            with self.subTest(path=path.name):
                self.assertNotRegex(path.read_text(), r"(?i)\b(he|she|him|her|his|hers)\b")


class InputCheckTests(ScriptTestCase):
    def test_blank_and_absent_final_marks_are_flagged(self):
        for mark in ("", "A", "a"):
            with self.subTest(mark=mark):
                shutil.rmtree(self.archive_dir, ignore_errors=True)
                text = self.comments(f"Doe,Sam,M,1,0.5,{mark},,,,")
                self.assertIn("!!!NO FINAL MARK!!!", text)
                self.assertNotIn("excellent", text)

    def test_invalid_marks_are_flagged(self):
        text = self.comments("Doe,Sam,M,1,abc,45,,,,")
        self.assertIn("!!!CHECK FINAL MARK (45)!!!", text)
        self.assertIn("!!!CHECK MARK FOR Essay (abc)!!!", text)

    def test_blank_and_absent_task_marks_are_ignored(self):
        text = self.comments("Doe,Sam,M,1,,0.7,,,,", "Doe,Kim,F,2,A,0.7,,,,")
        self.assertNotIn("Essay", text)
        self.assertNotIn("!!!", text)

    def test_zero_and_full_marks_are_valid(self):
        text = self.comments("Doe,Sam,M,1,0,1,,,,")
        self.assertNotIn("!!!", text)
        self.assertIn("Essay", text)

    def test_unknown_sex_is_flagged(self):
        self.assertIn("!!!CHECK SEX", self.comments("Doe,Sam,,1,0.5,0.7,,,,"))

    def test_unsupported_filename_is_skipped_and_kept(self):
        self.add_csv("MATHS_8.csv", "Doe,Sam,M,1,0.5,0.7,,,,")
        self.assertIn("skipped MATHS_8.csv", self.run_script())
        self.assertTrue((self.csv_dir / "MATHS_8.csv").exists())
        self.smtp.assert_not_called()

    def test_comments_are_separated_by_a_space(self):
        self.patch(sc.random, "choice", lambda lines: lines[0])
        self.assertIn("in English. Unfortunately he", self.comments("Doe,Sam,M,1,0.2,0.55,,,,"))


class EmailAndArchiveTests(ScriptTestCase):
    ROW = "Doe,Sam,M,1,0.5,0.7,,,,"

    def test_sample_csv_works(self):
        shutil.copy(SAMPLE, self.csv_dir)
        self.assertIn("Email sent successfully", self.run_script())
        [book] = self.archive_dir.glob("*/ENG_FAL_sample.xlsx")
        text = xlsx_text(book)
        for student in ("Anna", "Ben", "Carla", "David", "Emma", "Frank"):
            self.assertIn(f"Example_{student}", text)
        self.assertEqual(text.count("!!!NO FINAL MARK!!!"), 1)
        self.assertNotIn("CHECK", text)

    def test_failed_email_archives_nothing_and_can_be_retried(self):
        self.add_csv("ENG_HL_9.csv", self.ROW)
        self.smtp.side_effect = RuntimeError("bad login")
        self.assertIn("bad login", self.run_script())
        self.assertTrue((self.csv_dir / "ENG_HL_9.csv").exists())
        self.assertTrue((self.out_dir / "ENG_HL_9" / "ENG_HL_9.xlsx").exists())
        self.assertEqual(list(self.archive_dir.iterdir()), [])

        self.smtp.side_effect = None
        self.run_script()
        self.assertFalse((self.csv_dir / "ENG_HL_9.csv").exists())
        self.assertEqual(len(list(self.archive_dir.iterdir())), 1)

    def test_every_csv_is_archived_when_the_archive_folder_is_missing(self):
        self.add_csv("ENG_FAL_8.csv", self.ROW)
        self.add_csv("ENG_HL_9.csv", self.ROW)
        self.run_script()
        self.assertEqual(len(list(self.csv_archive_dir.glob("*.csv"))), 2)
        self.assertEqual(len(self.smtp.return_value.send.call_args.kwargs["attachments"]), 2)

    def test_class_filename_can_be_reused(self):
        for stamp in ("term1", "term2"):
            clock = mock.MagicMock()
            clock.now.return_value.strftime.return_value = stamp
            with mock.patch.object(sc, "datetime", clock):
                self.add_csv("ENG_FAL_8.csv", self.ROW)
                self.run_script()
        self.assertEqual({p.name for p in self.archive_dir.iterdir()}, {"ENG_FAL_8_term1", "ENG_FAL_8_term2"})
        self.assertEqual(len(list(self.csv_archive_dir.glob("*.csv"))), 2)

    def test_leftover_text_files_are_not_included(self):
        leftover = self.out_dir / "ENG_FAL_8"
        leftover.mkdir(parents=True)
        (leftover / "Old_Student_9.txt").write_text("old")
        self.assertNotIn("Old_Student", self.comments(self.ROW))

    def test_nothing_is_sent_without_csv_files(self):
        self.assertIn("No CSV files", self.run_script())
        self.smtp.assert_not_called()


if __name__ == "__main__":
    unittest.main()
