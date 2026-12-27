"""Use only synthetic documents and a recording writer for legacy behavior."""

from collections import Counter
from contextlib import redirect_stdout
import hashlib
import io
import json
from pathlib import Path
from random import Random
import sys
import tempfile
from types import SimpleNamespace
import unittest
from unittest.mock import patch


with patch.dict(sys.modules, pandas=SimpleNamespace()), patch("os.listdir", return_value=[]):
    from code_py import txt2excel as counter


def fingerprint():
    rng = Random(426)
    chunks = ["AI", "a", "word", "MiXeD", "rhythm", "汉字", "'", "-", "123", "\n", "café", "π", "ß", "AI_12"]
    values = []
    with tempfile.TemporaryDirectory() as temp:
        path = Path(temp, "input.txt")
        for _ in range(80):
            sample = "".join(rng.choice(chunks + [" "] * 4) for _ in range(160))
            path.write_text(sample, encoding="utf-8")
            values.append(list(counter.count_words_in_file(path).items()))
    return hashlib.sha256(json.dumps(values).encode()).hexdigest()


class FrequencyTests(unittest.TestCase):
    def test_boundaries_order_and_case(self):
        with tempfile.TemporaryDirectory() as temp:
            path = Path(temp, "first.TXT")
            path.write_text("Go! I can't Go. an_egg 2go to-yet\nALPHA a café", encoding="utf-8")
            self.assertEqual(list(counter.count_words_in_file(path).items()), [
                ("go", 2), ("can", 1), ("to", 1), ("yet", 1), ("alpha", 1),
            ])

    def test_batch_skips_empty_and_non_text_inputs_and_emits_one_total(self):
        with tempfile.TemporaryDirectory() as temp:
            root = Path(temp)
            (root / "summer.TXT").write_text("apple bear apple")
            (root / "winter.txt").write_text("bear")
            (root / "empty.txt").write_text("a b 123")
            (root / "ignored.pdf").write_text("sample")
            captured = {}

            def record(counts, destination):
                captured[Path(destination).name] = dict(counts)

            with patch.object(counter, "save_word_counts_to_excel", record):
                counter.process_folder(temp, temp)
            self.assertEqual(captured, {
                "summer_word_counts.xlsx": {"apple": 2, "bear": 1},
                "winter_word_counts.xlsx": {"bear": 1},
                "total_word_counts.xlsx": {"apple": 2, "bear": 2},
            })

    def test_missing_invalid_and_empty_inputs_are_distinct(self):
        with tempfile.TemporaryDirectory() as temp, redirect_stdout(io.StringIO()):
            path = Path(temp, "input.txt")
            self.assertIsNone(counter.count_words_in_file(path))
            path.write_bytes(b"\xff")
            self.assertIsNone(counter.count_words_in_file(path))
            path.write_text("")
            self.assertEqual(counter.count_words_in_file(path), Counter())
