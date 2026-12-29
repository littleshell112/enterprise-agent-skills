"""覆盖与重名保护回归；使用系统临时目录隔离测试产物。"""
import importlib.util
import os
from pathlib import Path
import subprocess
import sys
import tempfile
from types import SimpleNamespace
import unittest
from unittest.mock import patch

SKILL_DIR = Path(__file__).resolve().parents[1]
SPEC = importlib.util.spec_from_file_location("markitdown_convert", SKILL_DIR / "scripts/convert.py")
convert = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(convert)


class FakeConverter:
    def __init__(self):
        self.calls = []

    def convert(self, path, **kwargs):
        self.calls.append((path, kwargs))
        return SimpleNamespace(text_content="已转换的中文内容")


class ConversionProtectionTests(unittest.TestCase):
    def setUp(self):
        self.temporary = tempfile.TemporaryDirectory(prefix="markitdown-test-")
        self.addCleanup(self.temporary.cleanup)
        self.root = Path(self.temporary.name)
        self.source = self.root / "方案.docx"
        self.source.write_bytes(b"original source")
        self.backend = FakeConverter()

    def test_existing_output_is_preserved_before_converter_runs(self):
        output = self.source.with_suffix(".md")
        output.write_text("人工整理稿", encoding="utf-8")
        self.assertFalse(convert.convert_single_file(self.source, md_instance=self.backend))
        self.assertEqual(output.read_text(encoding="utf-8"), "人工整理稿")
        self.assertEqual(self.backend.calls, [])

    def test_force_overwrites_output_but_preserves_source(self):
        output = self.source.with_suffix(".md")
        output.write_text("旧输出", encoding="utf-8")
        self.assertTrue(convert.convert_single_file(self.source, md_instance=self.backend, force=True))
        self.assertEqual(output.read_text(encoding="utf-8"), "已转换的中文内容")
        self.assertEqual(self.source.read_bytes(), b"original source")
        self.assertFalse(output.read_bytes().startswith(b"\xef\xbb\xbf"))

    def test_force_cannot_overwrite_source(self):
        self.assertFalse(convert.convert_single_file(self.source, self.source, self.backend, force=True))
        self.assertEqual(self.source.read_bytes(), b"original source")
        self.assertEqual(self.backend.calls, [])

    def test_force_cannot_overwrite_hard_link_to_source(self):
        alias = self.root / "alias.md"
        try:
            os.link(self.source, alias)
        except PermissionError:
            self.skipTest("当前环境禁止创建硬链接；同文件标识拦截另有独立回归")
        self.assertFalse(convert.convert_single_file(self.source, alias, self.backend, force=True))
        self.assertEqual(self.source.read_bytes(), b"original source")

    def test_same_file_identity_cannot_overwrite_source(self):
        output = self.root / "alias.md"
        output.write_text("模拟同文件别名", encoding="utf-8")
        with patch.object(convert, "file_identity", return_value=(1, 12345)):
            self.assertFalse(convert.convert_single_file(self.source, output, self.backend, force=True))
        self.assertEqual(self.source.read_bytes(), b"original source")
        self.assertEqual(self.backend.calls, [])

    def test_batch_duplicate_targets_stop_even_with_force(self):
        self.source.with_suffix(".pdf").write_bytes(b"second source")
        (self.root / "another.csv").write_text("a,b\n1,2", encoding="utf-8")
        output = self.root / "output"
        for force in (False, True):
            self.assertEqual(convert.convert_directory(self.root, output, force=force), 1)
            self.assertFalse(output.exists())

    def test_one_existing_output_stops_entire_batch(self):
        (self.root / "another.csv").write_text("a,b\n1,2", encoding="utf-8")
        output = self.root / "output"
        output.mkdir()
        (output / "方案.md").write_text("保留", encoding="utf-8")
        self.assertEqual(convert.convert_directory(self.root, output), 1)
        self.assertFalse((output / "another.md").exists())
        self.assertEqual((output / "方案.md").read_text(encoding="utf-8"), "保留")

    def test_recursive_batch_keeps_separate_subdirectory_outputs(self):
        for name in ("A", "B"):
            folder = self.root / "input" / name
            folder.mkdir(parents=True)
            (folder / "同名.csv").write_text("a,b\n1,2", encoding="utf-8")
        with patch("markitdown.MarkItDown", return_value=self.backend):
            result = convert.convert_directory(self.root / "input", self.root / "output", recursive=True)
        self.assertEqual(result, 0)
        self.assertEqual(len(self.backend.calls), 2)
        self.assertTrue((self.root / "output/A/同名.md").is_file())
        self.assertTrue((self.root / "output/B/同名.md").is_file())

    def test_preflight_rejects_target_aliasing_another_input(self):
        other = self.root / "second.pdf"
        other.write_bytes(b"second")
        with self.assertRaises(ValueError):
            convert.validate_outputs([(self.source, other), (other, self.root / "second.md")], force=True)
        self.assertEqual(other.read_bytes(), b"second")

    def test_race_after_preflight_does_not_overwrite_new_output(self):
        output = self.root / "new.md"
        def create_concurrent_output(path, **kwargs):
            output.write_text("其他进程的新稿", encoding="utf-8")
            return SimpleNamespace(text_content="本次转换")
        self.backend.convert = create_concurrent_output
        self.assertFalse(convert.convert_single_file(self.source, output, self.backend))
        self.assertEqual(output.read_text(encoding="utf-8"), "其他进程的新稿")

    def test_cli_converts_real_csv_and_refuses_second_write(self):
        source = self.root / "data.csv"
        source.write_text("name,amount\nexample,12.50\n", encoding="utf-8")
        command = [sys.executable, "-X", "utf8", "-B", str(SKILL_DIR / "scripts/convert.py"), "--input", str(source)]
        first = subprocess.run(command, capture_output=True, text=True, encoding="utf-8", timeout=30)
        self.assertEqual(first.returncode, 0, first.stderr)
        output = source.with_suffix(".md")
        self.assertIn("12.5", output.read_text(encoding="utf-8"))
        before = output.read_bytes()
        second = subprocess.run(command, capture_output=True, text=True, encoding="utf-8", timeout=30)
        self.assertEqual(second.returncode, 1)
        self.assertEqual(output.read_bytes(), before)


if __name__ == "__main__":
    unittest.main(verbosity=2)
