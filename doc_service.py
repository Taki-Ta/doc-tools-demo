"""
doc_service.py — Core document operations ported from DocStructureServiceImpl.java
Uses Aspose.Words for Python API.
"""
import os
import re
import aspose.words as aw
from aspose.words import tables as awt


# ==================== Public API ====================

def read_structure(file_path: str, mode: str = "overview",
                   start_index: int = None, end_index: int = None) -> dict:
    """Read document structure — overview or detail mode."""
    if not file_path or not os.path.isfile(file_path):
        raise ValueError(f"文件不存在: {file_path}")

    doc = aw.Document(file_path)
    body_children = _collect_all_body_children(doc)

    if mode == "detail":
        start = start_index if start_index is not None else 0
        end = end_index if end_index is not None else len(body_children)
        content = _format_detail(body_children, start, end)
    else:
        content = _format_overview(body_children)

    return {
        "filePath": file_path,
        "fileName": os.path.basename(file_path),
        "totalElements": len(body_children),
        "content": content,
    }


def edit_document(source_path: str,
                  extract_range: dict = None,
                  clone_inserts: list = None,
                  operations: list = None) -> dict:
    """Edit document: optional extract → optional clone inserts → optional operations → save."""
    if not source_path or not os.path.isfile(source_path):
        raise ValueError(f"源文件不存在: {source_path}")

    doc = aw.Document(source_path)

    # Extract range
    if extract_range is not None:
        doc = _extract_range(doc, extract_range)

    success_count = 0
    fail_count = 0
    failed_operations = []

    # Clone inserts (before operations)
    if clone_inserts:
        success_count += _execute_clone_inserts(doc, clone_inserts, source_path)

    # Operations
    if operations:
        body_children = _collect_all_body_children(doc)
        # Sort by elementIndex descending to avoid index drift
        sorted_ops = sorted(
            operations,
            key=lambda op: op.get("elementIndex", 0),
            reverse=True,
        )
        for op in sorted_ops:
            try:
                _execute_operation(doc, body_children, op)
                success_count += 1
            except Exception as e:
                fail_count += 1
                failed_operations.append(f"{_describe_operation(op)} -> {e}")

    output_path = _build_output_path(source_path)
    doc.save(output_path, aw.SaveFormat.DOCX)

    return {
        "filePath": output_path,
        "fileName": os.path.basename(output_path),
        "successCount": success_count,
        "failCount": fail_count,
        "failedOperations": failed_operations,
    }


def clone_elements(source_path: str, clone_inserts: list) -> dict:
    """Clone elements from template into target document."""
    if not source_path or not os.path.isfile(source_path):
        raise ValueError(f"源文件不存在: {source_path}")
    if not clone_inserts:
        raise ValueError("clone_inserts 不能为空")

    doc = aw.Document(source_path)
    success_count = _execute_clone_inserts(doc, clone_inserts, source_path)

    output_path = _build_output_path(source_path)
    doc.save(output_path, aw.SaveFormat.DOCX)

    return {
        "filePath": output_path,
        "fileName": os.path.basename(output_path),
        "successCount": success_count,
    }


# ==================== Collect body children ====================

def _collect_all_body_children(doc):
    """Collect all PARAGRAPH and TABLE nodes from all sections as a flat list."""
    all_children = []
    for s_idx in range(doc.sections.count):
        section = doc.sections[s_idx]
        body = section.body
        if body is None:
            continue
        children = body.get_child_nodes(aw.NodeType.ANY, False)
        for i in range(children.count):
            child = children[i]
            if child.node_type in (aw.NodeType.PARAGRAPH, aw.NodeType.TABLE):
                all_children.append(child)
    return all_children


# ==================== Overview formatting ====================

def _format_overview(body_children):
    """Overview mode: headings full, normal paragraphs collapsed, tables show size."""
    sb = []
    i = 0
    while i < len(body_children):
        node = body_children[i]
        if node.node_type == aw.NodeType.PARAGRAPH:
            para = node.as_paragraph()
            style = _get_style_name(para)
            text = _clean_text(para.get_text())

            if _is_heading(para):
                sb.append(f'[{i}] P({style}) "{text}"')
                i += 1
            elif text:
                preview = text[:50] + "..." if len(text) > 50 else text
                sb.append(f'[{i}] P "{preview}"')
                i += 1
            else:
                # Collapse consecutive empty paragraphs
                start = i
                while (i < len(body_children)
                       and body_children[i].node_type == aw.NodeType.PARAGRAPH
                       and not _is_heading(body_children[i].as_paragraph())
                       and not _clean_text(body_children[i].get_text())):
                    i += 1
                if i - start == 1:
                    sb.append(f'[{start}] P ""')
                else:
                    sb.append(f'[{start}-{i - 1}] {i - start}个空段落')

        elif node.node_type == aw.NodeType.TABLE:
            table = node.as_table()
            rows = table.rows.count
            cols = _get_max_col_count(table)
            table_name = _find_table_name(body_children, i)
            name_str = f' "{table_name}"' if table_name else ""
            sb.append(f'[{i}] TABLE {rows}x{cols}{name_str}')
            i += 1
        else:
            i += 1

    return "\n".join(sb)


# ==================== Detail formatting ====================

def _format_detail(body_children, start, end):
    """Detail mode: full paragraph text and table cell contents."""
    start = max(0, start)
    end = min(len(body_children), end)
    sb = []

    for i in range(start, end):
        node = body_children[i]
        if node.node_type == aw.NodeType.PARAGRAPH:
            para = node.as_paragraph()
            style = _get_style_name(para)
            text = _clean_text(para.get_text())
            style_str = "" if style == "Normal" else f"({style}) "
            sb.append(f'[{i}] P {style_str}"{text}"')

        elif node.node_type == aw.NodeType.TABLE:
            table = node.as_table()
            rows = table.rows.count
            cols = _get_max_col_count(table)
            table_name = _find_table_name(body_children, i)
            name_str = f' "{table_name}"' if table_name else ""
            sb.append(f'[{i}] TABLE {rows}x{cols}{name_str}')

            for r in range(table.rows.count):
                row = table.rows[r]
                cells_str = []
                for c in range(row.cells.count):
                    cell = row.cells[c]
                    if cell.cell_format.vertical_merge == awt.CellMerge.PREVIOUS:
                        cells_str.append("(merged)")
                    else:
                        cell_text = _clean_text(cell.get_text())
                        if not cell_text:
                            cells_str.append(f"{{r{r},c{c}}}")
                        else:
                            cells_str.append(f'"{cell_text}"')

                        col_span = _get_col_span(cell)
                        if col_span > 1:
                            cells_str[-1] += f"(colspan={col_span})"

                        if cell.cell_format.vertical_merge == awt.CellMerge.FIRST:
                            row_span = _get_row_span(table, r, c)
                            if row_span > 1:
                                cells_str[-1] += f"(rowspan={row_span})"

                sb.append(f"  r{r}: " + " | ".join(cells_str))

    return "\n".join(sb)


# ==================== Extract range ====================

def _extract_range(source_doc, extract_range):
    """Extract a sub-range of body children into a new document."""
    body_children = _collect_all_body_children(source_doc)

    start = extract_range.get("startIndex", 0)
    end = extract_range.get("endIndex", len(body_children))

    if start < 0 or start >= len(body_children):
        raise ValueError(f"startIndex {start} 超出范围 [0, {len(body_children)})")
    if end <= start or end > len(body_children):
        raise ValueError(f"endIndex {end} 超出范围 ({start}, {len(body_children)}]")

    new_doc = aw.Document()
    new_doc.first_section.ensure_minimum()
    new_doc.first_section.body.remove_all_children()

    current_source_section = body_children[start].get_ancestor(aw.NodeType.SECTION).as_section()
    current_target_section = new_doc.first_section
    if current_source_section is not None:
        _copy_page_setup(current_source_section.page_setup, current_target_section.page_setup)
        _copy_headers_footers(current_source_section, current_target_section, new_doc)

    for i in range(start, end):
        element_section = body_children[i].get_ancestor(aw.NodeType.SECTION).as_section()

        if element_section is not current_source_section and element_section is not None:
            current_source_section = element_section
            new_section = aw.Section(new_doc)
            new_doc.append_child(new_section)
            new_section.ensure_minimum()
            new_section.body.remove_all_children()
            _copy_page_setup(current_source_section.page_setup, new_section.page_setup)
            _copy_headers_footers(current_source_section, new_section, new_doc)
            current_target_section = new_section

        imported_node = new_doc.import_node(body_children[i], True)
        current_target_section.body.append_child(imported_node)

    return new_doc


# ==================== Clone inserts ====================

def _execute_clone_inserts(target_doc, clone_inserts, source_path):
    """Execute clone inserts — clone elements from template and insert into target."""
    target_children = _collect_all_body_children(target_doc)
    success_count = 0

    template_doc_cache = {}
    template_children_cache = {}

    # Sort by insertAfterIndex descending
    sorted_inserts = sorted(
        clone_inserts,
        key=lambda ci: ci.get("insertAfterIndex", -1),
        reverse=True,
    )

    for ci in sorted_inserts:
        _validate_clone_insert(ci, len(target_children))

        template_file = ci.get("templateFileId", source_path)
        # In CLI mode, templateFileId is a file path
        if template_file not in template_doc_cache:
            if not os.path.isfile(template_file):
                raise ValueError(f"模板文件不存在: {template_file}")
            template_doc = aw.Document(template_file)
            template_doc_cache[template_file] = template_doc
            template_children_cache[template_file] = _collect_all_body_children(template_doc)
        else:
            template_doc = template_doc_cache[template_file]

        template_children = template_children_cache[template_file]

        start = ci["templateStartIndex"]
        end = ci["templateEndIndex"]
        if start < 0 or start >= len(template_children):
            raise ValueError(f"templateStartIndex {start} 超出模板范围 [0, {len(template_children)})")
        if end <= start or end > len(template_children):
            raise ValueError(f"templateEndIndex {end} 无效")

        segment = []
        for idx in range(start, end):
            segment.append(template_children[idx].clone(True))

        _insert_cloned_segment(target_doc, target_children, segment, ci)
        success_count += 1

        # Refresh target children after insertion
        target_children = _collect_all_body_children(target_doc)

    return success_count


def _validate_clone_insert(ci, target_size):
    if ci.get("templateStartIndex") is None or ci.get("templateEndIndex") is None:
        raise ValueError("cloneInsert 需要 templateStartIndex 和 templateEndIndex")
    if ci.get("insertAfterIndex") is None:
        raise ValueError("cloneInsert 需要 insertAfterIndex")

    insert_after = ci["insertAfterIndex"]
    if insert_after < -1 or insert_after >= target_size:
        raise ValueError(f"insertAfterIndex {insert_after} 超出目标范围 [-1, {target_size - 1}]")

    count = ci.get("count", 1)
    if count <= 0:
        raise ValueError("count 必须大于 0")


def _insert_cloned_segment(target_doc, target_children, segment, clone_insert):
    """Insert cloned segment into target document at specified position."""
    count = clone_insert.get("count", 1)
    insert_after_index = clone_insert["insertAfterIndex"]

    if insert_after_index == -1:
        if not target_children:
            body = target_doc.first_section.body
            for _ in range(count):
                for seg_node in segment:
                    body.append_child(target_doc.import_node(seg_node.clone(True), True))
            return

        first_node = target_children[0]
        parent = first_node.parent_node
        for _ in range(count):
            for seg_node in segment:
                imported = target_doc.import_node(seg_node.clone(True), True)
                parent.insert_before(imported, first_node)
        return

    anchor = target_children[insert_after_index]
    parent = anchor.parent_node
    for _ in range(count):
        for seg_node in segment:
            imported = target_doc.import_node(seg_node.clone(True), True)
            # Separate adjacent tables with empty paragraph to prevent merge
            if anchor.node_type == aw.NodeType.TABLE and imported.node_type == aw.NodeType.TABLE:
                separator = aw.Paragraph(target_doc)
                parent.insert_after(separator, anchor)
                anchor = separator
            parent.insert_after(imported, anchor)
            anchor = imported


# ==================== Execute operations ====================

def _execute_operation(doc, body_children, op):
    op_type = op.get("type")
    elem_idx = op.get("elementIndex")
    if elem_idx is not None and (elem_idx < 0 or elem_idx >= len(body_children)):
        raise ValueError(f"elementIndex {elem_idx} 超出范围 [0, {len(body_children)})")

    if op_type == "set_cell":
        _execute_set_cell(body_children, op)
    elif op_type == "fill_table_rows":
        _execute_fill_table_rows(body_children, op)
    elif op_type == "fill_kv_table":
        _execute_fill_kv_table(body_children, op)
    elif op_type == "replace_text":
        _execute_replace_text(doc, body_children, op)
    else:
        raise ValueError(f"不支持的操作类型: {op_type}")


def _execute_set_cell(body_children, op):
    """Set a single table cell value."""
    elem_idx = op.get("elementIndex")
    row_idx = op.get("rowIndex")
    col_idx = op.get("colIndex")
    value = op.get("value")

    if elem_idx is None:
        raise ValueError("set_cell 需要 elementIndex")
    if row_idx is None:
        raise ValueError("set_cell 需要 rowIndex")
    if col_idx is None:
        raise ValueError("set_cell 需要 colIndex")
    if value is None:
        raise ValueError("set_cell 需要 value")

    node = body_children[elem_idx]
    if node.node_type != aw.NodeType.TABLE:
        raise ValueError(f"elementIndex {elem_idx} 不是表格")

    table = node.as_table()
    if row_idx >= table.rows.count:
        raise ValueError(f"rowIndex {row_idx} 超出表格行数 {table.rows.count}")

    row = table.rows[row_idx]
    if col_idx >= row.cells.count:
        raise ValueError(f"colIndex {col_idx} 超出行单元格数 {row.cells.count}")

    cell = row.cells[col_idx]
    _write_cell_value(cell, value)


def _execute_fill_table_rows(body_children, op):
    """Clone template row and fill with data rows."""
    elem_idx = op.get("elementIndex")
    template_row_idx = op.get("templateRowIndex")
    rows_data = op.get("rows")

    if elem_idx is None:
        raise ValueError("fill_table_rows 需要 elementIndex")
    if template_row_idx is None:
        raise ValueError("fill_table_rows 需要 templateRowIndex")
    if not rows_data:
        raise ValueError("fill_table_rows 需要 rows 数据")

    node = body_children[elem_idx]
    if node.node_type != aw.NodeType.TABLE:
        raise ValueError(f"elementIndex {elem_idx} 不是表格")

    table = node.as_table()
    if template_row_idx >= table.rows.count:
        raise ValueError(f"templateRowIndex {template_row_idx} 超出表格行数")

    template_row = table.rows[template_row_idx]
    template_col_count = template_row.cells.count

    for row_data in rows_data:
        if len(row_data) != template_col_count:
            raise ValueError(
                f"fill_table_rows 数据列数({len(row_data)})与表格列数({template_col_count})不匹配。"
                f"如果是纵向键值对表格，请使用 fill_kv_table 操作"
            )

    # Collect placeholder rows after template row
    extra_to_remove = min(
        len(rows_data) - 1,
        table.rows.count - template_row_idx - 1
    )
    placeholder_rows = []
    for idx in range(1, extra_to_remove + 1):
        placeholder_rows.append(table.rows[template_row_idx + idx])

    insert_after = template_row

    for row_data in rows_data:
        new_row = template_row.clone(True).as_row()

        # Reset vertical merge
        for c in range(new_row.cells.count):
            new_row.cells[c].cell_format.vertical_merge = awt.CellMerge.NONE

        # Fill data
        cell_count = min(len(row_data), new_row.cells.count)
        for c in range(cell_count):
            _write_cell_value(new_row.cells[c], row_data[c])

        table.insert_after(new_row, insert_after)
        insert_after = new_row

    # Remove template row
    template_row.remove()

    # Remove placeholder rows
    for row in placeholder_rows:
        row.remove()


def _execute_fill_kv_table(body_children, op):
    """Fill values into a vertical key-value table."""
    elem_idx = op.get("elementIndex")
    values = op.get("values")

    if elem_idx is None:
        raise ValueError("fill_kv_table 需要 elementIndex")
    if not values:
        raise ValueError("fill_kv_table 需要 values")

    node = body_children[elem_idx]
    if node.node_type != aw.NodeType.TABLE:
        raise ValueError(f"elementIndex {elem_idx} 不是表格")

    table = node.as_table()
    start_row = op.get("startRowIndex", 0)
    value_col = op.get("valueColIndex")
    if value_col is None:
        value_col = _get_max_col_count(table) - 1

    if start_row + len(values) > table.rows.count:
        raise ValueError(
            f"values 数量({len(values)}) + startRowIndex({start_row}) 超出表格行数({table.rows.count})"
        )

    for idx, val in enumerate(values):
        row = table.rows[start_row + idx]
        if value_col >= row.cells.count:
            raise ValueError(f"valueColIndex {value_col} 超出第 {start_row + idx} 行的列数")
        cell = row.cells[value_col]
        _write_cell_value(cell, val)


def _execute_replace_text(doc, body_children, op):
    """Replace text in a paragraph."""
    elem_idx = op.get("elementIndex")
    new_text = op.get("newText")

    if elem_idx is None:
        raise ValueError("replace_text 需要 elementIndex")
    if new_text is None:
        raise ValueError("replace_text 需要 newText")

    node = body_children[elem_idx]
    if node.node_type != aw.NodeType.PARAGRAPH:
        raise ValueError(f"elementIndex {elem_idx} 不是段落")

    para = node.as_paragraph()
    old_text = op.get("oldText")

    if not old_text:
        # Set paragraph text
        _set_para_text(para, new_text)
    else:
        # Merge runs first, then do range replace
        _merge_runs(para)
        options = aw.replacing.FindReplaceOptions()
        options.match_case = True
        para.range.replace(old_text, new_text, options)


# ==================== Cell helpers ====================

def _write_cell_value(cell, value):
    """Write value into cell, preserving format."""
    first_para = cell.first_paragraph
    if first_para is None:
        first_para = aw.Paragraph(cell.document)
        cell.append_child(first_para)

    ref_font = _find_reference_font(cell)

    # Clear runs but preserve paragraph format
    first_para.runs.clear()

    # Remove extra paragraphs
    while cell.paragraphs.count > 1:
        cell.last_paragraph.remove()

    # Write new value
    new_run = aw.Run(cell.document, value)
    if ref_font is not None:
        _copy_font_properties(ref_font, new_run.font)
    first_para.runs.add(new_run)

    # Vertical center
    cell.cell_format.vertical_alignment = awt.CellVerticalAlignment.CENTER


def _find_reference_font(cell):
    """Find reference Font: cell runs → same row runs → header row runs."""
    # 1. Current cell
    run = _find_first_run(cell)
    if run is not None:
        return run.font

    # 2. Same row other cells
    row = cell.parent_row
    if row is not None:
        for i in range(row.cells.count):
            r = _find_first_run(row.cells[i])
            if r is not None:
                return r.font

    # 3. Header row (first row)
    table = cell.get_ancestor(aw.NodeType.TABLE)
    if table is not None:
        t = table.as_table()
        if t.rows.count > 0:
            header_row = t.rows[0]
            for i in range(header_row.cells.count):
                r = _find_first_run(header_row.cells[i])
                if r is not None:
                    return r.font

    return None


def _find_first_run(cell):
    """Find first Run node in cell."""
    runs = cell.get_child_nodes(aw.NodeType.RUN, True)
    return runs[0].as_run() if runs.count > 0 else None


# ==================== Paragraph helpers ====================

def _set_para_text(para, text):
    """Set paragraph text, handling newlines by creating new paragraphs."""
    ref_font = None
    if para.runs.count > 0:
        ref_font = para.runs[0].as_run().font

    if "\n" in text:
        parts = text.split("\n")
        # First part in current paragraph
        para.runs.clear()
        first_run = aw.Run(para.document, parts[0])
        if ref_font is not None:
            _copy_font_properties(ref_font, first_run.font)
        para.runs.add(first_run)

        # Subsequent parts as new paragraphs
        parent = para.parent_node
        insert_after = para
        for idx in range(1, len(parts)):
            new_para = para.clone(False).as_paragraph()
            if parts[idx]:
                new_run = aw.Run(para.document, parts[idx])
                if ref_font is not None:
                    _copy_font_properties(ref_font, new_run.font)
                new_para.runs.add(new_run)
            parent.insert_after(new_para, insert_after)
            insert_after = new_para
    else:
        para.runs.clear()
        new_run = aw.Run(para.document, text)
        if ref_font is not None:
            _copy_font_properties(ref_font, new_run.font)
        para.runs.add(new_run)


def _copy_font_properties(source, target):
    """Copy font properties from source to target."""
    target.name = source.name
    target.name_far_east = source.name_far_east
    target.size = source.size
    target.bold = source.bold
    target.italic = source.italic
    target.color = source.color
    target.underline = source.underline
    target.strike_through = source.strike_through
    target.highlight_color = source.highlight_color


def _merge_runs(para):
    """Merge adjacent runs with same formatting to eliminate fragmentation."""
    runs = para.runs
    for i in range(runs.count - 1, 0, -1):
        current = runs[i].as_run()
        previous = runs[i - 1].as_run()
        if _is_same_format(current.font, previous.font):
            previous.text = previous.text + current.text
            current.remove()


def _is_same_format(a, b):
    """Check if two Font objects have the same format."""
    return (a.name == b.name
            and a.size == b.size
            and a.bold == b.bold
            and a.italic == b.italic
            and a.color == b.color)


# ==================== Style helpers ====================

def _is_heading(para):
    """Check if paragraph is a heading."""
    style_id = para.paragraph_format.style_identifier
    return aw.StyleIdentifier.HEADING1 <= style_id <= aw.StyleIdentifier.HEADING9


def _get_style_name(para):
    """Get human-readable style name."""
    style_id = para.paragraph_format.style_identifier
    if aw.StyleIdentifier.HEADING1 <= style_id <= aw.StyleIdentifier.HEADING9:
        level = style_id - aw.StyleIdentifier.HEADING1 + 1
        return f"Heading{level}"
    return para.paragraph_format.style.name


# ==================== Text helpers ====================

def _clean_text(text):
    """Clean control characters from text."""
    if text is None:
        return ""
    text = re.sub(r'[\x00-\x1f]+$', '', text)
    text = re.sub(r'[\x07\x0b\x0c\x0d]', '', text)
    return text.strip()


# ==================== Table helpers ====================

def _get_max_col_count(table):
    """Get max column count across all rows."""
    max_cols = 0
    for i in range(table.rows.count):
        count = table.rows[i].cells.count
        if count > max_cols:
            max_cols = count
    return max_cols


def _get_col_span(cell):
    """Get column span of a cell."""
    if cell.cell_format.horizontal_merge != awt.CellMerge.FIRST:
        return 1
    span = 1
    row = cell.parent_row
    cell_index = row.index_of(cell)
    for i in range(cell_index + 1, row.cells.count):
        if row.cells[i].cell_format.horizontal_merge == awt.CellMerge.PREVIOUS:
            span += 1
        else:
            break
    return span


def _get_row_span(table, row_index, col_index):
    """Calculate vertical merge row span."""
    span = 1
    for r in range(row_index + 1, table.rows.count):
        next_row = table.rows[r]
        if (col_index < next_row.cells.count
                and next_row.cells[col_index].cell_format.vertical_merge == awt.CellMerge.PREVIOUS):
            span += 1
        else:
            break
    return span


def _find_table_name(body_children, table_index):
    """Find table name from preceding heading/paragraph."""
    for i in range(table_index - 1, -1, -1):
        prev = body_children[i]
        if prev.node_type == aw.NodeType.PARAGRAPH:
            text = _clean_text(prev.get_text())
            if text:
                return text[:30] + "..." if len(text) > 30 else text
        if prev.node_type == aw.NodeType.TABLE:
            break
    return None


# ==================== File path helpers ====================

def _build_output_path(original_path):
    """Generate output file path: {name}_edited.docx, never same as source."""
    if not original_path:
        return "edited_document.docx"
    dir_name = os.path.dirname(original_path)
    base_name = os.path.basename(original_path)
    name, ext = os.path.splitext(base_name)
    if not ext:
        ext = ".docx"
    if not name.endswith("_edited"):
        name = name + "_edited"
    output = os.path.join(dir_name, name + ext)
    # If output == source (source already named _edited), append counter
    if os.path.abspath(output) == os.path.abspath(original_path):
        counter = 2
        while True:
            candidate = os.path.join(dir_name, f"{name}_{counter}{ext}")
            if not os.path.exists(candidate) or os.path.abspath(candidate) != os.path.abspath(original_path):
                output = candidate
                break
            counter += 1
    return output


# ==================== Page setup / headers-footers helpers ====================

def _copy_page_setup(source, target):
    """Copy page setup properties."""
    target.paper_size = source.paper_size
    target.orientation = source.orientation
    target.top_margin = source.top_margin
    target.bottom_margin = source.bottom_margin
    target.left_margin = source.left_margin
    target.right_margin = source.right_margin
    target.header_distance = source.header_distance
    target.footer_distance = source.footer_distance
    target.page_width = source.page_width
    target.page_height = source.page_height


def _copy_headers_footers(source_section, target_section, target_doc):
    """Copy headers and footers from source section to target section."""
    target_section.headers_footers.clear()
    for i in range(source_section.headers_footers.count):
        hf = source_section.headers_footers[i]
        new_hf = target_doc.import_node(hf, True)
        target_section.headers_footers.add(new_hf)


# ==================== Operation description ====================

def _describe_operation(op):
    if op is None:
        return "null"
    return f"{op.get('type', '?')}(elementIndex={op.get('elementIndex', '?')})"
