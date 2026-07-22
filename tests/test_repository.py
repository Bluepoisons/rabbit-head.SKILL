from __future__ import annotations

import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

import yaml
from openpyxl import load_workbook


ROOT = Path(__file__).resolve().parents[1]


class SkillMetadataTests(unittest.TestCase):
    def test_skill_frontmatter_has_only_supported_fields(self) -> None:
        content = (ROOT / "SKILL.md").read_text(encoding="utf-8")
        self.assertTrue(content.startswith("---\n"))
        _, frontmatter, _ = content.split("---", 2)
        metadata = yaml.safe_load(frontmatter)

        self.assertEqual(set(metadata), {"name", "description"})
        self.assertEqual(metadata["name"], "build-calculated-excel")
        self.assertIn("Excel", metadata["description"])


class WorkbookGeneratorTests(unittest.TestCase):
    def test_example_spec_generates_auditable_workbook(self) -> None:
        with tempfile.TemporaryDirectory() as temp_directory:
            output = Path(temp_directory) / "example.xlsx"
            subprocess.run(
                [
                    sys.executable,
                    str(ROOT / "scripts" / "build_workbook.py"),
                    str(ROOT / "references" / "example-spec.json"),
                    str(output),
                    "--require-formulas",
                ],
                check=True,
                cwd=ROOT,
            )

            workbook = load_workbook(output, data_only=False)
            self.assertEqual(workbook.sheetnames, ["数值计算", "规则"])
            self.assertEqual(workbook["数值计算"]["D5"].value, "=B5*C5")
            self.assertEqual(workbook["数值计算"]["D6"].value, "=B6*C6")
            self.assertEqual(workbook["数值计算"].freeze_panes, "A5")
            self.assertEqual(len(workbook["数值计算"].data_validations.dataValidation), 1)

    def test_external_text_is_not_interpreted_as_formula(self) -> None:
        source = json.loads((ROOT / "references" / "example-spec.json").read_text(encoding="utf-8"))
        source["sheets"][0]["rows"][0]["name"] = "=1+1"

        with tempfile.TemporaryDirectory() as temp_directory:
            temp = Path(temp_directory)
            spec = temp / "spec.json"
            output = temp / "safe.xlsx"
            spec.write_text(json.dumps(source, ensure_ascii=False), encoding="utf-8")
            subprocess.run(
                [
                    sys.executable,
                    str(ROOT / "scripts" / "build_workbook.py"),
                    str(spec),
                    str(output),
                    "--require-formulas",
                ],
                check=True,
                cwd=ROOT,
            )

            workbook = load_workbook(output, data_only=False)
            self.assertEqual(workbook["数值计算"]["A5"].value, "'=1+1")


if __name__ == "__main__":
    unittest.main()
