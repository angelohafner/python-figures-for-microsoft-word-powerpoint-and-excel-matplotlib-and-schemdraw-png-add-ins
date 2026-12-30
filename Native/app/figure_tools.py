"""Read tabular values and rewrite literal assignments without running the figure."""
import ast
import base64
import csv
import io
import json
import math
import posixpath
import re
import sys
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile

NUMBER = re.compile(r"[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?")
MAX_ROWS, MAX_COLS = 1000, 32


def bounded(rows):
    if not rows or not any(rows):
        raise ValueError("No cells to display.")
    if len(rows) > MAX_ROWS or max(map(len, rows)) > MAX_COLS:
        raise ValueError("Select up to 1,000 rows and 32 columns.")
    if sum(len(str(cell)) for row in rows for cell in row) > 250000:
        raise ValueError("Choose a smaller data set.")
    return [[str(value) if value is not None else "" for value in row] for row in rows]


def workbook(path, index):
    # Only XML values. Never open the workbook in Office or resolve external links.
    with ZipFile(path) as z:
        def xml(name):
            if z.getinfo(name).file_size > 16000000:
                raise ValueError("Sheet too large. Use a selected range in Excel.")
            data = z.read(name)
            if b'<!DOCTYPE' in data or b'<!ENTITY' in data:
                raise ValueError("Unsupported XML.")
            return ET.fromstring(data)

        rels = {r.get("Id"): r.get("Target") for r in xml("xl/_rels/workbook.xml.rels")
                if r.get("Type", "").endswith("/worksheet") and r.get("TargetMode") != "External"}
        sheets = []
        for s in xml("xl/workbook.xml").findall(".//{*}sheet"):
            rid = next((v for k, v in s.items() if k.endswith("}id")), None)
            if rid in rels and s.get("state", "visible") == "visible":
                sheets.append((s.get("name"), rels[rid]))
        if not sheets:
            raise ValueError("No visible worksheets.")
        if index < 0:
            return [s[0] for s in sheets]
        shared = []
        if "xl/sharedStrings.xml" in z.namelist():
            shared = ["".join(t.text or "" for t in si.iterfind(".//{*}t"))
                      for si in xml("xl/sharedStrings.xml")]
        target = posixpath.normpath(posixpath.join("xl", sheets[index][1])).lstrip("/")
        rows = []
        for row in xml(target).findall(".//{*}sheetData/{*}row"):
            cells = {}
            for cell in row.findall("{*}c"):
                kind = cell.get("t", "")
                val = cell.findtext("{*}v")
                if kind == "inlineStr":
                    val = "".join(t.text or "" for t in cell.iterfind(".//{*}t"))
                elif kind == "s":
                    val = shared[int(val)]
                elif kind == "e" or (not val and cell.find("{*}f") is not None):
                    raise ValueError("Excel error or unsaved formula result in " + cell.get("r", "cell"))
                if val is None:
                    continue
                col = 0
                for char in re.match("[A-Z]+", cell.get("r")).group():
                    col = 26*col + ord(char)-64
                if col > MAX_COLS:
                    raise ValueError("Use a smaller range in Excel (32 columns maximum).")
                cells[col] = val
            if cells:
                rows.append([cells.get(j, "") for j in range(1, max(cells)+1)])
            if len(rows) > MAX_ROWS:
                raise ValueError("Select up to 1,000 rows directly in Excel.")
        return bounded(rows)


def import_table(path, index):
    if path.stat().st_size > 32000000:
        raise ValueError("File too large. Use an Excel selection.")
    if path.suffix.lower() in (".xlsx", ".xlsm"):
        return workbook(path, index)
    if path.stat().st_size > 2000000:
        raise ValueError("Select a smaller CSV file.")
    raw = path.read_bytes()
    try:
        text = raw.decode("utf-16" if raw.startswith((b'\xff\xfe', b'\xfe\xff')) else "utf-8-sig")
    except UnicodeDecodeError:
        text = raw.decode("cp1252")
    first = text.splitlines()[0] if text else ""
    delim = "\t" if path.suffix.lower() == ".tsv" or "\t" in first else ";" if ";" in first else ","
    return bounded([row for row in csv.reader(io.StringIO(text), delimiter=delim) if row])


def number(s):
    s = s.strip().replace(",", ".")
    if not NUMBER.fullmatch(s) or not math.isfinite(float(s)):
        raise ValueError("Enter a finite number instead of " + s[:40])
    if re.fullmatch(r"[+-]?\d+", s):
        return str(int(s))
    return s


def parameters(tree, code):
    lines = code.splitlines(keepends=True)
    offsets = [0]
    for line in lines:
        offsets.append(offsets[-1] + len(line))
    for stmt in tree.body:
        if not isinstance(stmt, ast.Assign) or len(stmt.targets) != 1:
            continue
        target, value = stmt.targets[0], stmt.value
        pairs = [(target, value)]
        if isinstance(target, ast.Tuple) and isinstance(value, ast.Tuple):
            if len(target.elts) != len(value.elts):
                continue
            pairs = list(zip(target.elts, value.elts))
        for name, val in pairs:
            if not isinstance(name, ast.Name) or val.lineno != val.end_lineno:
                continue
            line = lines[val.lineno-1]
            raw = line.encode("utf-8")
            token = raw[val.col_offset:val.end_col_offset].decode()
            if not NUMBER.fullmatch(token):
                continue
            start = offsets[val.lineno-1] + len(raw[:val.col_offset].decode())
            note = line.partition("#")[2].strip()
            yield name.id, token, note, str(val.lineno), start


def as_value(cell):
    try:
        return number(cell)
    except ValueError:
        return repr(cell) if cell else "None"


def table_source(rows):
    bounded(rows)
    if len(rows) < 2 or len(rows[0]) < 2:
        raise ValueError("Use a header and at least one data row with two columns.")
    width = max(map(len, rows))
    if len(rows[0]) != width or any(not x.strip() for x in rows[0]):
        raise ValueError("Give each column a heading in the first row.")
    values = [repr(rows[0])]
    for row in rows[1:]:
        values.append("[" + ", ".join(as_value(c) for c in row+[""]*(width-len(row))) + "]")
    text = "[\n    " + ",\n    ".join(values) + ",\n]"
    if len(text.encode()) > 18000:
        raise ValueError("Embedded table exceeds 18,000 bytes. Select fewer rows or columns.")
    return text


def format_source(source, tree):
    # Keep strings, comments and the syntax tree intact. Never evaluate expressions.
    import tokenize
    protected = set()
    for token in tokenize.generate_tokens(io.StringIO(source).readline):
        if token.end[0] > token.start[0]:
            protected.update(range(token.start[0], token.end[0]+1))
    output = []
    for i, line in enumerate(source.splitlines(), 1):
        if i not in protected:
            indent = re.match("[ \t]*", line).group()
            line = indent.expandtabs(8) + line[len(indent):]
            line = line.rstrip()
        output.append(line)
    result = "\n".join(output).rstrip("\n") + "\n"
    if ast.dump(tree) != ast.dump(ast.parse(result)):
        raise ValueError("Cannot safely format this script. No changes made.")
    return result


def process(req):
    op = req["op"]
    if op == "import":
        return import_table(Path(req["path"]), req.get("index", 0))
    if op == "plot":
        return "import matplotlib.pyplot as plt\n\nDATA = " + table_source(req["rows"]) + """
x = [row[0] for row in DATA[1:]]
fig, ax = plt.subplots(figsize=(6.4, 3.7))
for j, title in enumerate(DATA[0][1:], 1):
    ax.plot(x, [row[j] for row in DATA[1:]], label=title, marker="o")
ax.set_xlabel(DATA[0][0])
ax.legend()
ax.grid(alpha=0.25)
"""
    code = req["code"]
    tree = ast.parse(code)
    if op == "format":
        return format_source(code, tree)
    if op == "params":
        return [row[:4] for row in parameters(tree, code)]
    if op == "apply":
        params = list(parameters(tree, code))
        if len(params) != len(req["values"]):
            raise ValueError("Reopen Parameters to refresh the list.")
        for (_, old, _, _, start), new in reversed(list(zip(params, req["values"]))):
            if old != new:
                code = code[:start] + number(new) + code[start+len(old):]
        ast.parse(code)
        return code
    tables = [s for s in tree.body if isinstance(s, ast.Assign) and len(s.targets) == 1
              and getattr(s.targets[0], "id", None) == "DATA"]
    if len(tables) > 1:
        raise ValueError("Use a single DATA assignment.")
    if tables:
        value = tables[0].value
        if not isinstance(value, ast.List):
            raise ValueError("DATA is reserved for an embedded list. Rename your own variable first.")
        if op == "table":
            rows = ast.literal_eval(value)
            if not all(isinstance(r, list) and all(type(v) in (str, int, float, type(None)) for v in r) for r in rows):
                raise ValueError("Expected a simple list of rows.")
            return bounded(rows)
        lines = code.encode().splitlines(keepends=True)
        before = b"".join(lines[:value.lineno-1]) + lines[value.lineno-1][:value.col_offset]
        after = lines[value.end_lineno-1][value.end_col_offset:] + b"".join(lines[value.end_lineno:])
        return before.decode() + table_source(req["rows"]) + after.decode()
    if op == "table":
        return []
    lines = code.splitlines(keepends=True)
    first = 0
    for s in tree.body:
        if isinstance(s, (ast.Import, ast.ImportFrom)) or (s is tree.body[0] and ast.get_docstring(tree) is not None):
            first = s.end_lineno
        else:
            break
    result = "".join(lines[:first]) + "\nDATA = " + table_source(req["rows"]) + "\n\n" + "".join(lines[first:])
    ast.parse(result)
    return result


if __name__ == "__main__":
    try:
        payload = json.loads(base64.b64decode(sys.stdin.buffer.read()))
        print(json.dumps(process(payload)))
    except Exception as error:
        print(str(error), file=sys.stderr)
        sys.exit(1)
