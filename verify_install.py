#!/usr/bin/env python3
"""OfficeCLI installation verification script.

Run this to check that all fixes are correctly installed:
    python verify_install.py
"""
from __future__ import annotations

import json
import os
import sys
import tempfile
from pathlib import Path

errors: list[str] = []

def check(name: str, fn):
    """Run *fn*, report pass/fail."""
    try:
        fn()
        print(f"  ✅ {name}")
    except Exception as exc:
        errors.append(f"{name}: {exc}")
        print(f"  ❌ {name}: {exc}")


def check_imports():
    from officecli.commands.cli import (
        _parse_data_source, _try_requote_json, _try_parse_as_json,
    )
    from officecli.core.template_merger import _merge_paragraph_runs, merge_template
    from officecli.handlers.word_handler import _parse_xml_fragment
    assert callable(_parse_data_source)
    assert callable(_try_requote_json)
    assert callable(_try_parse_as_json)
    assert callable(_merge_paragraph_runs)
    assert callable(_parse_xml_fragment)


def check_json_parsing():
    from officecli.commands.cli import _parse_data_source

    # Standard JSON
    d = _parse_data_source('{"name": "张三"}')
    assert d["name"] == "张三", f"Got {d}"

    # Single-quote JSON
    d = _parse_data_source("{'name': '张三', 'date': '2024-01-01'}")
    assert d["name"] == "张三" and d["date"] == "2024-01-01", f"Got {d}"

    # Shell-stripped (no quotes)
    d = _parse_data_source("{name: 张三, date: 2024-01-01}")
    assert d["name"] == "张三" and d["date"] == "2024-01-01", f"Got {d}"

    # Shell-stripped (single value)
    d = _parse_data_source("{name: 张三}")
    assert d["name"] == "张三", f"Got {d}"

    # Mixed (keys quoted, values not)
    d = _parse_data_source('{"name": 张三}')
    assert d["name"] == "张三", f"Got {d}"

    # Backslash-escaped quotes
    d = _parse_data_source('{\\"name\\": \\"张三\\"}')
    assert d["name"] == "张三", f"Got {d}"


def check_xml_namespace():
    from officecli.handlers.word_handler import _parse_xml_fragment
    # Should not raise "Namespace prefix w on p is not defined"
    el = _parse_xml_fragment("<w:p><w:r><w:t>Hello</w:t></w:r></w:p>")
    text = el.find(".//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}t").text
    assert text == "Hello", f"Got {text}"


def check_template_merge():
    from docx import Document
    from officecli.core.template_merger import merge_template

    with tempfile.TemporaryDirectory() as tmp:
        tpl = Path(tmp) / "tpl.docx"
        out = Path(tmp) / "out.docx"
        doc = Document()
        doc.add_paragraph("Hello {{name}}, date is {{date}}")
        doc.save(str(tpl))

        count = merge_template(str(tpl), str(out), {"name": "张三", "date": "2024-01-01"})
        assert count == 1, f"Expected 1, got {count}"

        result = Document(str(out))
        text = result.paragraphs[0].text
        assert "张三" in text and "2024-01-01" in text, f"Got: {text}"


def check_template_merge_split_runs():
    from docx import Document
    from officecli.core.template_merger import merge_template

    with tempfile.TemporaryDirectory() as tmp:
        tpl = Path(tmp) / "tpl.docx"
        out = Path(tmp) / "out.docx"
        doc = Document()
        p = doc.add_paragraph()
        r1 = p.add_run()
        r1.text = "{{na"
        r2 = p.add_run()
        r2.text = "me}}"
        doc.save(str(tpl))

        count = merge_template(str(tpl), str(out), {"name": "张三"})
        assert count == 1, f"Expected 1, got {count}"

        result = Document(str(out))
        text = result.paragraphs[0].text
        assert text.strip() == "张三", f"Got: {repr(text)}"


def main():
    print("OfficeCLI Installation Verification")
    print("=" * 40)

    check("Import all modules", check_imports)
    check("JSON parsing (6 formats)", check_json_parsing)
    check("XML namespace injection", check_xml_namespace)
    check("Template merge (docx)", check_template_merge)
    check("Template merge split runs", check_template_merge_split_runs)

    print("=" * 40)
    if errors:
        print(f"\n❌ {len(errors)} check(s) FAILED:")
        for e in errors:
            print(f"  - {e}")
        sys.exit(1)
    else:
        print("\n✅ All checks passed! Installation is correct.")


if __name__ == "__main__":
    main()
