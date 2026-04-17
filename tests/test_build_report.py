import json
import shutil
import subprocess
import sys
from pathlib import Path

from docx import Document


ROOT = Path(r"D:\Jackey\docs\superpowers\skills\segment-report-docx")
SCRIPT = ROOT / "scripts" / "build_report.py"
TMP_ROOT = ROOT / "test_runs"
TMP_ROOT.mkdir(parents=True, exist_ok=True)


def make_case_dir(name: str) -> Path:
    case_dir = TMP_ROOT / name
    if case_dir.exists():
        shutil.rmtree(case_dir)
    case_dir.mkdir(parents=True, exist_ok=True)
    return case_dir


def test_build_report_creates_docx_and_core_sections():
    report = {
        "meta": {
            "title": "Pet Fridge Segmented Market Report",
            "subtitle": "Sample Verification Version",
            "author": "Codex",
        },
        "sections": [
            {"type": "heading", "level": 1, "text": "1. Executive Summary"},
            {
                "type": "paragraph",
                "text": "Conclusion first. Pet-travel households are the best initial segment.",
            },
            {
                "type": "table",
                "title": "Candidate Segment Overview",
                "headers": ["Segment", "Need", "Priority"],
                "rows": [
                    ["Urban pet commuters", "Short-duration cooling", "Medium"],
                    ["Road-trip pet families", "Multi-hour cooling", "High"],
                    ["Clinic transport buyers", "Temperature stability", "High"],
                ],
            },
        ],
    }

    case_dir = make_case_dir("core_sections")
    report_path = case_dir / "report.json"
    output_path = case_dir / "report.docx"
    report_path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")

    result = subprocess.run(
        [sys.executable, str(SCRIPT), "--input", str(report_path), "--output", str(output_path)],
        capture_output=True,
        text=True,
        check=False,
    )

    assert result.returncode == 0, result.stderr
    assert output_path.exists()

    doc = Document(output_path)
    paragraph_texts = [p.text for p in doc.paragraphs if p.text.strip()]
    assert "Pet Fridge Segmented Market Report" in paragraph_texts
    assert "1. Executive Summary" in paragraph_texts
    assert any("Pet-travel households are the best initial segment." in text for text in paragraph_texts)
    assert len(doc.tables) == 1
    assert doc.tables[0].cell(0, 0).text == "Segment"
    assert doc.tables[0].cell(1, 0).text == "Urban pet commuters"


def test_build_report_applies_multiple_heading_levels():
    report = {
        "meta": {"title": "Heading Test"},
        "sections": [
            {"type": "heading", "level": 1, "text": "1. Market Overview"},
            {"type": "heading", "level": 2, "text": "1.1 Demand Signals"},
            {"type": "heading", "level": 3, "text": "1.1.1 Interview Findings"},
        ],
    }

    case_dir = make_case_dir("heading_levels")
    report_path = case_dir / "heading_report.json"
    output_path = case_dir / "heading_report.docx"
    report_path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")

    result = subprocess.run(
        [sys.executable, str(SCRIPT), "--input", str(report_path), "--output", str(output_path)],
        capture_output=True,
        text=True,
        check=False,
    )

    assert result.returncode == 0, result.stderr

    doc = Document(output_path)
    styles_by_text = {
        paragraph.text: paragraph.style.name
        for paragraph in doc.paragraphs
        if paragraph.text.strip()
    }

    assert styles_by_text["1. Market Overview"] == "Heading 1"
    assert styles_by_text["1.1 Demand Signals"] == "Heading 2"
    assert styles_by_text["1.1.1 Interview Findings"] == "Heading 3"


def test_build_report_reads_external_style_config():
    report = {
        "meta": {"title": "Styled Report"},
        "sections": [{"type": "paragraph", "text": "Body text"}],
    }

    style = {
        "title_font_size": 24,
        "subtitle_font_size": 12,
        "body_font_size": 10,
        "table_header_fill": "BDD7EE",
        "accent_color": "2F5597",
        "body_font": "Calibri",
    }

    case_dir = make_case_dir("style_config")
    report_path = case_dir / "styled_report.json"
    style_path = case_dir / "style_config.json"
    output_path = case_dir / "styled_report.docx"

    report_path.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
    style_path.write_text(json.dumps(style, ensure_ascii=False, indent=2), encoding="utf-8")

    result = subprocess.run(
        [
            sys.executable,
            str(SCRIPT),
            "--input",
            str(report_path),
            "--output",
            str(output_path),
            "--style",
            str(style_path),
        ],
        capture_output=True,
        text=True,
        check=False,
    )

    assert result.returncode == 0, result.stderr
    assert output_path.exists()
