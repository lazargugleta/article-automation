"""Check both prompt stages without a real workbook or an external model."""

import io
import sys
import unittest
from contextlib import chdir, redirect_stdout
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

import openpyxl

import article_pipeline
import prompt_pipeline as pipeline


class PromptPipelineTests(unittest.TestCase):
    def setUp(self):
        self.enterContext(chdir(self.enterContext(TemporaryDirectory())))
        self.enterContext(redirect_stdout(io.StringIO()))
        workbook = openpyxl.Workbook()
        for company in pipeline.COMPANIES.values():
            workbook.create_sheet(company["sheet"])["B3"] = "Sample topic"
        workbook.save(pipeline.EXCEL_FILE)
        workbook.close()
        self.process = self.enterContext(patch("subprocess.Popen")).return_value
        self.process.returncode = 0
        self.process.communicate.return_value = ("Generated outline", "")

    def run_pipeline(self, *options, company="octoparse"):
        args = ["prompt_pipeline.py", "--row", "3", "--company", company, *options]
        with patch.object(sys, "argv", args), patch("builtins.input", side_effect=AssertionError):
            pipeline.main()
        output = Path(pipeline.OUTPUT_DIR)
        return next(output.glob("*_claude_article_prompt.txt")).read_text(encoding="utf-8")

    def test_generated_outline_reaches_article(self):
        prompt = self.run_pipeline("--run-gemini")
        self.assertIn("Generated outline", prompt)
        self.assertNotIn("<<PASTE_GEMINI_OUTLINE_HERE>>", prompt)
        outline = next(Path(pipeline.OUTPUT_DIR).glob("*_gemini_outline.md"))
        self.assertEqual(outline.read_text(encoding="utf-8"), "Generated outline")

    def test_supplied_outline_takes_priority(self):
        Path("brief.md").write_text("Approved outline", encoding="utf-8")
        prompt = self.run_pipeline("--guideline-file", "brief.md", "--run-gemini", company="chat4data")
        self.assertIn("Approved outline", prompt)
        self.assertNotIn("Generated outline", prompt)

    def test_manual_outline_does_not_start_gemini(self):
        Path("brief.md").write_text("Manual outline", encoding="utf-8")
        prompt = self.run_pipeline("--guideline-file", "brief.md")
        self.assertIn("Manual outline", prompt)
        self.process.communicate.assert_not_called()

    def test_missing_outline_stops_before_generation(self):
        with patch("sys.stderr", io.StringIO()), self.assertRaises(SystemExit) as error:
            self.run_pipeline("--guideline-file", "missing.md", "--run-gemini")
        self.assertNotEqual(error.exception.code, 0)
        self.process.communicate.assert_not_called()

    def test_failed_process_cannot_supply_an_article_or_outline(self):
        self.process.returncode = 1
        self.process.communicate.return_value = ("Partial response", "")
        self.assertIsNone(article_pipeline.call_gemini("Example"))
        with self.assertRaises(SystemExit) as error:
            self.run_pipeline("--run-gemini")
        self.assertNotEqual(error.exception.code, 0)
        self.assertFalse(list(Path(pipeline.OUTPUT_DIR).glob("*_claude_article_prompt.txt")))
