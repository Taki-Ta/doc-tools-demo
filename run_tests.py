"""Automated test: generate template → batch fill all → verify output."""
import json
import os
import subprocess
import sys

import doc_service

DIR = os.path.dirname(os.path.abspath(__file__))
TEMPLATE = os.path.join(DIR, "template.docx")
PYTHON = os.path.join(DIR, ".venv", "Scripts", "python.exe")


def _find_index(file_path, elem_type, after_heading=None, containing=None):
    """Find element index dynamically from overview."""
    result = doc_service.read_structure(file_path, mode="overview")
    heading_found = after_heading is None
    for line in result["content"].split("\n"):
        if not line.startswith("["):
            continue
        idx_str = line.split("]")[0].lstrip("[")
        idx = int(idx_str.split("-")[0]) if "-" in idx_str else int(idx_str)

        if after_heading and not heading_found:
            if after_heading in line:
                heading_found = True
            continue

        if elem_type == "TABLE" and "TABLE" in line and heading_found:
            return idx
        if elem_type == "P" and containing and containing in line and " P " in line:
            return idx
        if elem_type == "P" and containing and containing in line and "P(" in line:
            return idx

    raise ValueError(f"Cannot find {elem_type} (after_heading={after_heading}, containing={containing})")


def main():
    # Step 1: Generate fresh template
    print("=== Step 1: Generate template ===")
    subprocess.check_call([PYTHON, os.path.join(DIR, "create_test_doc.py"), TEMPLATE])

    # Step 2: Read overview (verify template is empty)
    print("\n=== Step 2: Read overview ===")
    overview = doc_service.read_structure(TEMPLATE, mode="overview")
    print(f"Total elements: {overview['totalElements']}")
    print(overview["content"])

    # Step 3: Read detail (verify empty cells)
    print("\n=== Step 3: Read detail ===")
    detail = doc_service.read_structure(TEMPLATE, mode="detail")
    print(detail["content"])
    # Verify template cells are empty
    assert "{r0,c1}" in detail["content"], "KV table value col should be empty"
    assert "{r1,c0}" in detail["content"], "Data table template row should be empty"
    assert "{r1,c2}" in detail["content"], "Score table score col should be empty"
    print("  >>> Template emptiness verified")

    # Step 4: Batch fill everything
    print("\n=== Step 4: Batch fill all tables + paragraphs ===")
    kv_idx = _find_index(TEMPLATE, "TABLE", after_heading="1.1")
    data_idx = _find_index(TEMPLATE, "TABLE", after_heading="1.2")
    score_idx = _find_index(TEMPLATE, "TABLE", after_heading="2.1")
    overview_para = _find_index(TEMPLATE, "P", containing="{{")
    xxx_para = _find_index(TEMPLATE, "P", containing="XXX")

    operations = [
        # KV table: fill all 4 rows
        {"type": "fill_kv_table", "elementIndex": kv_idx,
         "values": ["AI文档工具验证项目", "PRJ-2026-001", "张三", "2026-03-04"],
         "valueColIndex": 1, "startRowIndex": 0},
        # Data table: clone template row → 3 data rows
        {"type": "fill_table_rows", "elementIndex": data_idx,
         "templateRowIndex": 1,
         "rows": [
             ["1", "王五", "架构师", "13900001111"],
             ["2", "赵六", "开发工程师", "13900002222"],
             ["3", "钱七", "测试工程师", "13900003333"],
         ]},
        # Score table: fill score column
        {"type": "fill_kv_table", "elementIndex": score_idx,
         "values": ["30", "20", "50"], "valueColIndex": 2, "startRowIndex": 1},
        # Replace placeholder paragraph
        {"type": "replace_text", "elementIndex": overview_para,
         "newText": "本项目旨在验证文档工具的正确性，作为 AI 文档编辑工具的参考实现。"},
        # Partial text replace
        {"type": "replace_text", "elementIndex": xxx_para,
         "oldText": "XXX技术规范", "newText": "GB/T 12345-2026"},
    ]

    result = doc_service.edit_document(TEMPLATE, operations=operations)
    print(f"Output: {result['filePath']}")
    print(f"Success: {result['successCount']}, Failed: {result['failCount']}")
    for msg in result.get("failedOperations", []):
        print(f"  FAIL: {msg}")
    assert result["successCount"] == 5, f"Expected 5 successes, got {result['successCount']}"
    assert result["failCount"] == 0, f"Expected 0 failures, got {result['failCount']}"

    # Step 5: Read filled document and verify
    print("\n=== Step 5: Verify filled document ===")
    filled = doc_service.read_structure(result["filePath"], mode="detail")
    print(filled["content"])

    checks = [
        ("KV: 项目名称", "AI文档工具验证项目"),
        ("KV: 项目编号", "PRJ-2026-001"),
        ("KV: 负责人", "张三"),           # note: also appears in data rows, OK
        ("KV: 日期", "2026-03-04"),
        ("Data: row1", "王五"),
        ("Data: row2", "赵六"),
        ("Data: row3", "钱七"),
        ("Score: 30", '"30"'),
        ("Score: 20", '"20"'),
        ("Score: 50", '"50"'),
        ("Replace: partial", "GB/T 12345-2026"),
        ("Replace: full", "参考实现"),
    ]
    failed = []
    for label, expected in checks:
        if expected not in filled["content"]:
            failed.append(f"{label}: expected '{expected}' not found")
    if failed:
        for f in failed:
            print(f"  FAIL: {f}")
        sys.exit(1)

    print(f"\n  >>> ALL {len(checks)} checks passed")

    # Step 6: Clone test
    print("\n=== Step 6: Clone table ===")
    orig_table_count = overview["content"].count("TABLE")
    clone_result = doc_service.clone_elements(TEMPLATE, clone_inserts=[{
        "templateFileId": TEMPLATE,
        "templateStartIndex": data_idx,
        "templateEndIndex": data_idx + 1,
        "insertAfterIndex": data_idx,
        "count": 2,
    }])
    print(f"Output: {clone_result['filePath']}")
    clone_overview = doc_service.read_structure(clone_result["filePath"], mode="overview")
    clone_table_count = clone_overview["content"].count("TABLE")
    print(f"TABLE count: {orig_table_count} -> {clone_table_count}")
    assert clone_table_count == orig_table_count + 2, \
        f"Expected {orig_table_count + 2} TABLEs, got {clone_table_count}"
    print("  >>> Clone verified")

    # Step 7: Extract test
    print("\n=== Step 7: Extract range ===")
    extract_result = doc_service.edit_document(
        TEMPLATE,
        extract_range={"startIndex": kv_idx - 1, "endIndex": data_idx + 1},
    )
    print(f"Output: {extract_result['filePath']}")
    extract_overview = doc_service.read_structure(extract_result["filePath"], mode="overview")
    print(extract_overview["content"])
    assert "TABLE" in extract_overview["content"], "Extracted doc should contain TABLE"
    print("  >>> Extract verified")

    print("\n" + "=" * 60)
    print("ALL TESTS PASSED")
    print("=" * 60)


if __name__ == "__main__":
    main()
