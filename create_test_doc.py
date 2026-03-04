"""Create a test .docx TEMPLATE with headings, paragraphs, and tables.
All value cells / data rows are left EMPTY so we can test fill operations."""
import aspose.words as aw
from aspose.words import tables as awt

doc = aw.Document()
builder = aw.DocumentBuilder(doc)

# ── Heading 1 ──
builder.paragraph_format.style_identifier = aw.StyleIdentifier.HEADING1
builder.writeln("第一章 项目概述")

# ── Placeholder paragraph (to test replace_text) ──
builder.paragraph_format.style_identifier = aw.StyleIdentifier.NORMAL
builder.writeln("{{项目概述}}")

# ── Heading 2 ──
builder.paragraph_format.style_identifier = aw.StyleIdentifier.HEADING2
builder.writeln("1.1 项目信息表")

# ── Table 1: KV table — labels filled, values empty ──
builder.paragraph_format.style_identifier = aw.StyleIdentifier.NORMAL
builder.start_table()
for label in ["项目名称", "项目编号", "负责人", "日期"]:
    builder.insert_cell()
    builder.cell_format.vertical_alignment = awt.CellVerticalAlignment.CENTER
    builder.write(label)
    builder.insert_cell()
    builder.write("")          # value column left empty
    builder.end_row()
builder.end_table()

# ── Heading 2 ──
builder.paragraph_format.style_identifier = aw.StyleIdentifier.HEADING2
builder.writeln("1.2 人员清单")

# ── Table 2: Data rows table — header filled, one empty template row ──
builder.paragraph_format.style_identifier = aw.StyleIdentifier.NORMAL
builder.start_table()
# Header row
for h in ["序号", "姓名", "职务", "联系方式"]:
    builder.insert_cell()
    builder.cell_format.vertical_alignment = awt.CellVerticalAlignment.CENTER
    builder.write(h)
builder.end_row()
# Template row (all empty — for fill_table_rows to clone)
for _ in range(4):
    builder.insert_cell()
    builder.write("")
builder.end_row()
builder.end_table()

# ── Heading 2 ──
builder.paragraph_format.style_identifier = aw.StyleIdentifier.HEADING2
builder.writeln("1.3 技术要求")

# ── Placeholder paragraph (to test replace_text with oldText) ──
builder.paragraph_format.style_identifier = aw.StyleIdentifier.NORMAL
builder.writeln("系统应满足《XXX技术规范》的全部要求。")

# ── Heading 1 ──
builder.paragraph_format.style_identifier = aw.StyleIdentifier.HEADING1
builder.writeln("第二章 实施方案")

# ── Placeholder paragraph ──
builder.paragraph_format.style_identifier = aw.StyleIdentifier.NORMAL
builder.writeln("{{实施方案描述}}")

# ── Heading 2 ──
builder.paragraph_format.style_identifier = aw.StyleIdentifier.HEADING2
builder.writeln("2.1 评分表")

# ── Table 3: Merged header, empty score column ──
builder.paragraph_format.style_identifier = aw.StyleIdentifier.NORMAL
builder.start_table()

# Header row — "评分项目" spans 2 columns
builder.insert_cell()
builder.cell_format.horizontal_merge = awt.CellMerge.FIRST
builder.write("评分项目")
builder.insert_cell()
builder.cell_format.horizontal_merge = awt.CellMerge.PREVIOUS
builder.write("")
builder.insert_cell()
builder.cell_format.horizontal_merge = awt.CellMerge.NONE
builder.write("分值")
builder.end_row()

# Data rows — category & sub-item filled, score empty
builder.cell_format.horizontal_merge = awt.CellMerge.NONE
for cat, sub in [("技术方案", "方案完整性"), ("技术方案", "技术先进性"), ("商务部分", "报价合理性")]:
    builder.insert_cell()
    builder.write(cat)
    builder.insert_cell()
    builder.write(sub)
    builder.insert_cell()
    builder.write("")          # score column left empty
    builder.end_row()

builder.end_table()

# ── Final paragraph ──
builder.paragraph_format.style_identifier = aw.StyleIdentifier.NORMAL
builder.writeln("")
builder.writeln("以上为测试文档全部内容。")

# Save
import os
import sys
out = sys.argv[1] if len(sys.argv) > 1 else os.path.join(os.path.dirname(os.path.abspath(__file__)), "template.docx")
doc.save(out)
print(f"{out} created successfully.")
