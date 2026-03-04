"""
main.py — REPL entry point for doc-tools-demo CLI.
"""
import json
import os
import shlex
import sys
import traceback

import doc_service


HELP_TEXT = """\
Commands:
  read <path> [detail [start end]]
      Read document structure. Default: overview mode.
      Add 'detail' for full content. Optionally specify start/end element index.

  set_cell <path> <elem> <row> <col> <value>
      Set a single table cell value.

  fill_rows <path> <elem> <templateRow> <json_2d_array>
      Clone template row and fill with data rows.
      json_2d_array: [["a","b"],["c","d"]]

  fill_kv <path> <elem> <json_values> [--col N] [--start-row N]
      Fill vertical key-value table values.
      json_values: ["v1","v2","v3"]

  replace <path> <elem> <newText> [--old <oldText>]
      Replace paragraph text. Without --old, sets entire paragraph.

  extract <path> <start> <end>
      Extract element range [start, end) into a new document.

  clone <path> <elem> [--count N]
      Clone TABLE at <elem>, insert after it. N = extra copies (default 1).

  batch <path> <json_file>
      Execute batch operations from a JSON file.

  help
      Show this help message.

  quit / exit
      Exit the REPL.
"""


def cmd_read(args):
    if len(args) < 1:
        print("Usage: read <path> [detail [start end]]")
        return

    path = args[0]
    mode = "overview"
    start = None
    end = None

    if len(args) >= 2 and args[1] == "detail":
        mode = "detail"
        if len(args) >= 4:
            start = int(args[2])
            end = int(args[3])

    result = doc_service.read_structure(path, mode, start, end)
    print(f"File: {result['fileName']}  Total elements: {result['totalElements']}")
    print("---")
    print(result["content"])


def cmd_set_cell(args):
    if len(args) < 5:
        print("Usage: set_cell <path> <elem> <row> <col> <value>")
        return

    path = args[0]
    elem = int(args[1])
    row = int(args[2])
    col = int(args[3])
    value = args[4]

    operations = [{
        "type": "set_cell",
        "elementIndex": elem,
        "rowIndex": row,
        "colIndex": col,
        "value": value,
    }]

    result = doc_service.edit_document(path, operations=operations)
    _print_edit_result(result)


def cmd_fill_rows(args):
    if len(args) < 4:
        print("Usage: fill_rows <path> <elem> <templateRow> <json_2d_array>")
        return

    path = args[0]
    elem = int(args[1])
    template_row = int(args[2])
    rows_data = json.loads(args[3])

    operations = [{
        "type": "fill_table_rows",
        "elementIndex": elem,
        "templateRowIndex": template_row,
        "rows": rows_data,
    }]

    result = doc_service.edit_document(path, operations=operations)
    _print_edit_result(result)


def cmd_fill_kv(args):
    if len(args) < 3:
        print("Usage: fill_kv <path> <elem> <json_values> [--col N] [--start-row N]")
        return

    path = args[0]
    elem = int(args[1])
    values = json.loads(args[2])

    op = {
        "type": "fill_kv_table",
        "elementIndex": elem,
        "values": values,
    }

    # Parse optional flags
    rest = args[3:]
    i = 0
    while i < len(rest):
        if rest[i] == "--col" and i + 1 < len(rest):
            op["valueColIndex"] = int(rest[i + 1])
            i += 2
        elif rest[i] == "--start-row" and i + 1 < len(rest):
            op["startRowIndex"] = int(rest[i + 1])
            i += 2
        else:
            i += 1

    result = doc_service.edit_document(path, operations=[op])
    _print_edit_result(result)


def cmd_replace(args):
    if len(args) < 3:
        print("Usage: replace <path> <elem> <newText> [--old <oldText>]")
        return

    path = args[0]
    elem = int(args[1])
    new_text = args[2]

    op = {
        "type": "replace_text",
        "elementIndex": elem,
        "newText": new_text,
    }

    # Parse optional --old
    rest = args[3:]
    i = 0
    while i < len(rest):
        if rest[i] == "--old" and i + 1 < len(rest):
            op["oldText"] = rest[i + 1]
            i += 2
        else:
            i += 1

    result = doc_service.edit_document(path, operations=[op])
    _print_edit_result(result)


def cmd_extract(args):
    if len(args) < 3:
        print("Usage: extract <path> <start> <end>")
        return

    path = args[0]
    start = int(args[1])
    end = int(args[2])

    result = doc_service.edit_document(
        path,
        extract_range={"startIndex": start, "endIndex": end},
    )
    _print_edit_result(result)


def cmd_clone(args):
    if len(args) < 2:
        print("Usage: clone <path> <elem> [--count N]")
        return

    path = args[0]
    elem = int(args[1])
    count = 1

    rest = args[2:]
    i = 0
    while i < len(rest):
        if rest[i] == "--count" and i + 1 < len(rest):
            count = int(rest[i + 1])
            i += 2
        else:
            i += 1

    clone_inserts = [{
        "templateFileId": path,
        "templateStartIndex": elem,
        "templateEndIndex": elem + 1,
        "insertAfterIndex": elem,
        "count": count,
    }]

    result = doc_service.clone_elements(path, clone_inserts)
    _print_edit_result(result)


def cmd_batch(args):
    if len(args) < 2:
        print("Usage: batch <path> <json_file>")
        return

    path = args[0]
    json_file = args[1]

    if not os.path.isfile(json_file):
        print(f"JSON file not found: {json_file}")
        return

    with open(json_file, "r", encoding="utf-8") as f:
        batch_data = json.load(f)

    result = doc_service.edit_document(
        path,
        extract_range=batch_data.get("extractRange"),
        clone_inserts=batch_data.get("cloneInserts"),
        operations=batch_data.get("operations"),
    )
    _print_edit_result(result)


def _print_edit_result(result):
    print(f"Output: {result.get('filePath', result.get('fileName', '?'))}")
    success = result.get("successCount", 0)
    fail = result.get("failCount", 0)
    print(f"Success: {success}, Failed: {fail}")
    for msg in result.get("failedOperations", []):
        print(f"  FAIL: {msg}")


COMMANDS = {
    "read": cmd_read,
    "set_cell": cmd_set_cell,
    "fill_rows": cmd_fill_rows,
    "fill_kv": cmd_fill_kv,
    "replace": cmd_replace,
    "extract": cmd_extract,
    "clone": cmd_clone,
    "batch": cmd_batch,
}


def main():
    print("doc-tools-demo — Document Structure CLI")
    print('Type "help" for commands, "quit" to exit.\n')

    while True:
        try:
            line = input("doc-tools> ").strip()
        except (EOFError, KeyboardInterrupt):
            print()
            break

        if not line:
            continue

        try:
            parts = shlex.split(line)
        except ValueError as e:
            print(f"Parse error: {e}")
            continue

        cmd = parts[0].lower()
        cmd_args = parts[1:]

        if cmd in ("quit", "exit"):
            break
        elif cmd == "help":
            print(HELP_TEXT)
        elif cmd in COMMANDS:
            try:
                COMMANDS[cmd](cmd_args)
            except Exception as e:
                print(f"Error: {e}")
                traceback.print_exc()
        else:
            print(f'Unknown command: {cmd}. Type "help" for available commands.')


if __name__ == "__main__":
    main()
