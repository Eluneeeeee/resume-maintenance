"""Run against real LibreOffice and Poppler using fictional fixtures only."""
import json
from pathlib import Path
import shutil
import sys
import tempfile
import unittest
from unittest.mock import patch

from docx import Document

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "scripts"))
from resume import build, check_pair, validate  # noqa: E402


class ResumeTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        folder = tempfile.TemporaryDirectory()
        cls.addClassCleanup(folder.cleanup)
        cls.root = Path(folder.name)
        cls.zh = cls.root / "研究 岗位.docx"
        cls.en = cls.root / "en.docx"
        cls.brief = ROOT / "examples/zh.json"
        build(cls.brief, cls.zh, "用户研究实习生", ["图书馆座位预约"], proof=True)
        build(ROOT / "examples/en.json", cls.en, "UX Research Intern")

    def test_examples_and_previews(self):
        for path, role in [(self.zh, "用户研究实习生"), (self.en, "UX Research Intern")]:
            check_pair(path, role, ["example.org"])
            self.assertFalse(Document(path).core_properties.author)
        for tag in ("color", "mono"):
            png = self.root / f"{self.zh.stem}-{tag}.png"
            self.assertTrue(png.read_bytes().startswith(b"\x89PNG"))

    def test_role_comes_from_headline(self):
        for role in ("UI Designer", "图书馆座位预约", "   "):
            with self.subTest(role=role), self.assertRaisesRegex(ValueError, "意向"):
                check_pair(self.zh, role)

    def test_missing_fact(self):
        with self.assertRaisesRegex(ValueError, "核对项"):
            check_pair(self.en, "UX Research Intern", ["Unverified achievement"])

    def test_crossed_pair(self):
        path = self.root / "mixed.docx"
        shutil.copyfile(self.en, path)
        shutil.copyfile(self.zh.with_suffix(".pdf"), path.with_suffix(".pdf"))
        with self.assertRaisesRegex(ValueError, "不一致"):
            check_pair(path, "UX Research Intern")

    def test_notes_in_input_or_word(self):
        for note in ("内部访谈", "Internal only", "[TODO]", "{{title}}"):
            with self.subTest(note=note), self.assertRaisesRegex(ValueError, "备注"):
                validate({**json.loads(self.brief.read_text(encoding="utf-8")), "summary": note})
        draft = self.root / "review.docx"
        doc = Document(self.zh)
        doc.add_paragraph("内部访谈")
        doc.save(draft)
        shutil.copyfile(self.zh.with_suffix(".pdf"), draft.with_suffix(".pdf"))
        with self.assertRaisesRegex(ValueError, "备注"):
            check_pair(draft, "用户研究实习生")

    def test_no_overwrite(self):
        before = self.en.read_bytes()
        with self.assertRaisesRegex(ValueError, "已存在"):
            build(self.brief, self.en, "用户研究实习生")
        self.assertEqual(before, self.en.read_bytes())

    def test_no_half_pair_when_conversion_fails(self):
        path = self.root / "failed.docx"
        with patch("resume.run", side_effect=ValueError("conversion failed")):
            with self.assertRaisesRegex(ValueError, "conversion failed"):
                build(self.brief, path, "用户研究实习生", proof=True)
        self.assertEqual(list(self.root.glob("failed*")), [])

    def test_internship_optional(self):
        data = json.loads(self.brief.read_text(encoding="utf-8"))
        del data["internship"]
        src = self.root / "student.json"
        src.write_text(json.dumps(data), encoding="utf-8")
        path = self.root / "student.docx"
        build(src, path, "用户研究实习生")
        self.assertNotIn("实习经历", [p.text for p in Document(path).paragraphs])

    def test_one_page_limit(self):
        data = json.loads(self.brief.read_text(encoding="utf-8"))
        data["projects"] *= 3
        src = self.root / "overflow.json"
        src.write_text(json.dumps(data), encoding="utf-8")
        path = self.root / "overflow.docx"
        with self.assertRaisesRegex(ValueError, "超出一页"):
            build(src, path, "用户研究实习生")
        self.assertFalse(path.exists())
        self.assertFalse(path.with_suffix(".pdf").exists())


if __name__ == "__main__":
    unittest.main()
