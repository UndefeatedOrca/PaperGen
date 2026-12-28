"""Regression tests for safe document generation (python -m unittest discover -s tests)."""
import os
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch, Mock

from docx import Document

# PaperGen creates its APPDATA directories on import. Isolate those from real
# settings even when tests are run on a student's Windows account.
with tempfile.TemporaryDirectory() as import_dir:
    with patch.dict(os.environ, {"APPDATA": import_dir}):
        import papergen


class PaperGenerationTests(unittest.TestCase):
    def setUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.addCleanup(self.temp.cleanup)
        folder = Path(self.temp.name)
        templates = folder / "templates"
        templates.mkdir()
        self.out = folder / "papers"
        self.out.mkdir()
        for name, value in (
            ("TEMPLATES_DIR", templates),
            ("PROFILE_FILE", folder / "profile.json"),
            ("CONFIG_FILE", folder / "config.json"),
        ):
            p = patch.object(papergen, name, value)
            p.start()
            self.addCleanup(p.stop)
        self.cls = {"your_name": "Example Student", "class_code": "HIST",
                    "class_number": "101", "class_name": "History"}
        self.other_cls = dict(self.cls, class_code="PHIL", class_number="102")
        doc = Document()
        doc.add_paragraph("{{paper_title}} — {{class_full}}")
        doc.save(templates / "template.docx")
        for ext in (".tex", ".typ"):
            (templates / ("template" + ext)).write_text(
                "{{paper_title}} — {{class_full}}", encoding="utf-8")

    def generate(self, ext, title="An Essay!", cls=None):
        return papergen.generate_paper(
            cls or self.cls, "template" + ext, title, "January 10", self.out)

    def test_new_file_generates_with_placeholders(self):
        for ext in papergen.SUPPORTED_EXTS:
            with self.subTest(ext=ext):
                path = self.generate(ext)
                self.assertEqual(path.name, "StudentAnEssay" + ext)
                if ext == ".docx":
                    value = Document(path).paragraphs[0].text
                else:
                    value = path.read_text(encoding="utf-8")
                self.assertEqual(value, "An Essay! — HIST 101")

    def test_same_title_and_normalized_title_preserve_drafts(self):
        for ext in papergen.SUPPORTED_EXTS:
            with self.subTest(ext=ext):
                path = self.generate(ext)
                if ext == ".docx":
                    doc = Document(path)
                    doc.add_paragraph("Original draft: irreplaceable research")
                    doc.save(path)
                else:
                    path.write_text("Original draft: irreplaceable research",
                                    encoding="utf-8")
                original = path.read_bytes()
                for title, cls in (
                    ("An Essay!", self.cls),
                    ("An Essay?", self.other_cls),
                    ("An Essay!", self.other_cls),
                ):
                    with self.assertRaises(FileExistsError):
                        self.generate(ext, title, cls)
                    self.assertEqual(path.read_bytes(), original)
                distinct = self.generate(ext, "Another Essay")
                self.assertNotEqual(distinct, path)
                self.assertTrue(distinct.is_file())

    def test_existing_empty_file_is_not_overwritten(self):
        for ext in papergen.SUPPORTED_EXTS:
            with self.subTest(ext=ext):
                path = self.out / ("StudentAnEssay" + ext)
                path.touch()
                with self.assertRaises(FileExistsError):
                    self.generate(ext)
                self.assertEqual(path.read_bytes(), b"")

    @unittest.skipUnless(os.name == "nt", "Case-insensitive Windows filesystem")
    def test_case_only_collision_on_windows(self):
        for ext in papergen.SUPPORTED_EXTS:
            with self.subTest(ext=ext):
                path = self.out / ("studentanessay" + ext)
                path.write_bytes(b"Keep this")
                with self.assertRaises(FileExistsError):
                    self.generate(ext)
                self.assertEqual(path.read_bytes(), b"Keep this")

    def test_word_serialization_failure_does_not_create_file(self):
        with patch("docx.document.Document.save", side_effect=RuntimeError("failed")):
            with self.assertRaises(RuntimeError):
                self.generate(".docx")
        self.assertFalse((self.out / "StudentAnEssay.docx").exists())

    def test_ui_tells_user_existing_file_is_unchanged(self):
        # Invoke the actual Generate button handler without opening a display.
        self.generate(".typ")
        window = Mock()
        window.output_folder = self.out
        window.class_var.get.return_value = papergen.class_label(self.cls)
        window.template_var.get.return_value = "template.typ"
        window.title_var.get.return_value = "An Essay?"
        window.date_var.get.return_value = "January 10"
        with patch.object(papergen, "load_classes", return_value=[self.cls]), \
             patch.object(papergen.messagebox, "showerror") as error, \
             patch.object(papergen.messagebox, "showinfo") as success:
            papergen.NewPaperWindow._generate(window)
        error.assert_called_once()
        self.assertIn("Your existing file was not changed", error.call_args.args[1])
        success.assert_not_called()
        window.root.destroy.assert_not_called()


if __name__ == "__main__":
    unittest.main()
