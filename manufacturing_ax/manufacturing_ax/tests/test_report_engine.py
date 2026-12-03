from __future__ import annotations

from io import BytesIO
from pathlib import Path
import tempfile
import unittest
from unittest.mock import patch

import pandas as pd
from docx import Document
from openpyxl import load_workbook
import json

from report_engine import (
    EXPECTED_COLUMNS,
    analyze,
    apply_filters,
    build_template,
    generate_excel_report,
    generate_word_report,
    load_github_sample,
    load_sources,
    list_github_repository_files,
)


def workbook_bytes(frame: pd.DataFrame, sheet_name: str = "실적") -> bytes:
    buffer = BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        frame.to_excel(writer, sheet_name=sheet_name, index=False)
    return buffer.getvalue()


class ProductionReportTests(unittest.TestCase):
    def setUp(self) -> None:
        self.valid = pd.DataFrame(
            [
                ["2026-11-01", "A라인", "제품X", 100, 90, 2, 10],
                ["2026-11-01", "B라인", "제품Y", 300, 330, 3, 5],
            ],
            columns=EXPECTED_COLUMNS,
        )

    def test_weighted_kpis_and_zero_denominator(self) -> None:
        loaded = load_sources(
            [
                ("part_1.xlsx", workbook_bytes(self.valid.iloc[:1])),
                ("part_2.xlsx", workbook_bytes(self.valid.iloc[1:])),
            ]
        )
        result = analyze(loaded.data, attainment_target=100, defect_limit=2)
        self.assertEqual(result["summary"]["계획수량"], 400)
        self.assertEqual(result["summary"]["생산수량"], 420)
        self.assertAlmostEqual(result["summary"]["달성률(%)"], 105.0)
        self.assertAlmostEqual(result["summary"]["불량률(%)"], 100 * 5 / 420)
        self.assertEqual(result["summary"]["양품수량"], 415)

        zero = self.valid.iloc[:1].copy()
        zero["계획수량"] = 0
        zero["생산수량"] = 0
        zero["불량수량"] = 0
        zero_result = analyze(load_sources([("zero.xlsx", workbook_bytes(zero))]).data)
        self.assertEqual(zero_result["summary"]["달성률(%)"], 0)
        self.assertEqual(zero_result["summary"]["불량률(%)"], 0)

    def test_duplicate_invalid_rows_and_missing_columns_are_reported(self) -> None:
        invalid = pd.DataFrame(
            [
                ["2026-11-01", "A라인", "제품X", 10, 8, 1, 0],
                ["2026-11-01", "A라인", "제품X", 10, 8, 1, 0],
                ["2026-11-02", "A라인", "제품X", -1, 8, 1, 0],
                ["2026-11-03", "A라인", "제품X", 10, 2, 3, 0],
                ["2026-11-04", "A라인", None, 10, 2, 0, 0],
            ],
            columns=EXPECTED_COLUMNS,
        )
        incomplete = pd.DataFrame({"일자": ["2026-11-01"], "생산수량": [1]})
        loaded = load_sources(
            [
                ("check.xlsx", workbook_bytes(invalid)),
                ("missing.xlsx", workbook_bytes(incomplete)),
                ("broken.xlsx", b"not an excel workbook"),
            ]
        )
        self.assertEqual(len(loaded.data), 1)
        messages = " ".join(loaded.issues["내용"].astype(str))
        self.assertIn("중복", messages)
        self.assertIn("음수", messages)
        self.assertIn("불량수량이 생산수량보다 많아", messages)
        self.assertIn("필수 값", messages)
        self.assertIn("필수 열 누락", messages)
        self.assertIn("엑셀 파일을 열 수 없습니다", messages)

    def test_filter_controls_analysis_scope(self) -> None:
        loaded = load_sources([("valid.xlsx", workbook_bytes(self.valid))])
        selected = apply_filters(
            loaded.data,
            pd.Timestamp("2026-11-01").date(),
            pd.Timestamp("2026-11-01").date(),
            lines=["A라인"],
        )
        result = analyze(selected, attainment_target=95, defect_limit=3)
        self.assertEqual(result["summary"]["생산수량"], 90)
        self.assertEqual(result["summary"]["달성률(%)"], 90)
        self.assertFalse(result["summary"]["목표달성"])

    def test_github_sample_uses_standard_validation(self) -> None:
        class FakeResponse:
            def __init__(self, payload: bytes):
                self.payload = payload

            def __enter__(self):
                return self

            def __exit__(self, *_args):
                return False

            def read(self):
                return self.payload

        with patch("report_engine.urlopen", return_value=FakeResponse(workbook_bytes(self.valid))):
            loaded = load_github_sample()
        self.assertEqual(len(loaded.data), 2)
        self.assertEqual(loaded.files[0]["파일"], "GitHub sample_production.xlsx")

    def test_github_file_listing_builds_safe_download_links(self) -> None:
        class FakeResponse:
            def __enter__(self):
                return self

            def __exit__(self, *_args):
                return False

            def read(self):
                return json.dumps(
                    {
                        "truncated": False,
                        "tree": [
                            {"path": "examples/sample production.xlsx", "type": "blob", "size": 2048},
                            {"path": "examples", "type": "tree"},
                        ],
                    }
                ).encode("utf-8")

        with patch("report_engine.urlopen", return_value=FakeResponse()):
            files = list_github_repository_files()
        self.assertEqual(len(files), 1)
        self.assertEqual(files[0]["크기(bytes)"], 2048)
        self.assertTrue(str(files[0]["다운로드"]).endswith("examples/sample%20production.xlsx"))

    def test_word_and_excel_artifacts_are_created(self) -> None:
        loaded = load_sources([("valid.xlsx", workbook_bytes(self.valid))])
        result = analyze(loaded.data)
        with tempfile.TemporaryDirectory() as temp_dir:
            root = Path(temp_dir)
            template = build_template(root / "template.docx")
            word_path = generate_word_report(result, loaded.issues, root / "report.docx", template)
            excel_path = generate_excel_report(result, loaded.issues, root / "analysis.xlsx", loaded.files)
            self.assertTrue(word_path.is_file())
            self.assertTrue(excel_path.is_file())
            document = Document(word_path)
            text = "\n".join(paragraph.text for paragraph in document.paragraphs)
            self.assertIn("제조기업 생산실적 분석 보고서", text)
            self.assertGreaterEqual(len(document.tables), 3)
            workbook = load_workbook(excel_path, read_only=True)
            self.assertEqual(
                workbook.sheetnames,
                ["종합 요약", "통합 생산실적", "생산라인별 분석", "제품별 분석", "날짜별 분석", "이상 항목 및 데이터 검증 결과"],
            )
            workbook.close()


if __name__ == "__main__":
    unittest.main()
