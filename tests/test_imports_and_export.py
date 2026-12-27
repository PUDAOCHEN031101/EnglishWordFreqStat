"""Verify import boundaries and the optional workbook backend on temporary files."""

from contextlib import redirect_stdout
from io import StringIO
from pathlib import Path
import runpy
import sys
from tempfile import TemporaryDirectory
from types import SimpleNamespace
import unittest
from unittest.mock import patch


ROOT = Path(__file__).resolve().parents[1]


class BatchEntrypointTests(unittest.TestCase):
    def test_reserved_total_name_and_user_workbooks_survive_repeated_exports(self):
        from openpyxl import load_workbook
        from code_py.txt2excel import process_folder

        with TemporaryDirectory() as tmp, patch.dict(sys.modules, pandas=None), redirect_stdout(StringIO()):
            source = Path(tmp, "input")
            output = Path(tmp, "output")
            source.mkdir()
            output.mkdir()
            (source / "total.txt").write_text("apple")
            (source / "第二.txt").write_text("pear pear")
            process_folder(source, output)
            books = {}
            for path in output.glob("*.xlsx"):
                book = load_workbook(path, read_only=True)
                try:
                    books[path.name] = dict(list(book.active.values)[1:])
                finally:
                    book.close()
            self.assertEqual(books["total_word_counts.xlsx"], {"apple": 1, "pear": 2})
            self.assertIn({"apple": 1}, books.values())
            self.assertIn({"pear": 2}, books.values())
            self.assertEqual(len(books), 3)

            handwritten = output / "total_word_counts.xlsx"
            handwritten.write_bytes(b"local edits")
            before = {path: path.read_bytes() for path in output.iterdir()}
            process_folder(source, output)
            self.assertEqual({path: path.read_bytes() for path in before}, before)
            self.assertEqual(len(list(output.glob("*.xlsx"))), 6)

    def test_import_never_runs_the_embedded_batch_examples(self):
        empty = SimpleNamespace()
        stubs = {
            "docx": SimpleNamespace(Document=None), "PyPDF2": SimpleNamespace(PdfReader=None),
            "fitz": empty, "fpdf": SimpleNamespace(FPDF=None), "win32com.client": empty,
            "win32com": SimpleNamespace(client=empty), "pandas": empty,
        }
        for script in sorted((ROOT / "code_py").glob("*.py")):
            with (
                self.subTest(script=script.name),
                patch.dict(sys.modules, stubs),
                patch("os.listdir", return_value=[]) as listing,
                patch("os.makedirs") as mkdir,
                patch("os.remove") as remove,
                patch("os.rename") as rename,
            ):
                code = compile(script.read_text(encoding="utf-8"), str(script), "exec")
                exec(code, {"__name__": script.stem})
                for action in (listing, mkdir, remove, rename):
                    action.assert_not_called()

    def test_openpyxl_can_read_each_generated_workbook_without_pandas(self):
        from openpyxl import load_workbook
        with TemporaryDirectory() as tmp, patch.dict(sys.modules, pandas=None), redirect_stdout(StringIO()):
            base = Path(tmp)
            output = base / "results"
            output.mkdir()
            (base / "first.txt").write_text("alpha alpha beta")
            (base / "second.txt").write_text("alpha gamma gamma")
            script = str(ROOT / "code_py/txt2excel.py")
            with patch.object(sys, "argv", [script, tmp, str(output)]):
                runpy.run_path(script, run_name="__main__")
            self.assertEqual(len(list(output.glob("*.xlsx"))), 3)
            book = load_workbook(output / "total_word_counts.xlsx", read_only=True)
            try:
                self.assertEqual(list(book.active.values), [
                    ("Word", "Count"), ("alpha", 3), ("gamma", 2), ("beta", 1),
                ])
            finally:
                book.close()
