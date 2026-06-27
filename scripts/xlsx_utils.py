from __future__ import annotations

import re
import zipfile
import xml.etree.ElementTree as ET
from dataclasses import dataclass
from typing import Dict, Iterator, List, Optional, Tuple, Any

NS_MAIN = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
NS_REL = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"


def col_to_idx(col: str) -> int:
    n = 0
    for ch in col:
        n = n * 26 + ord(ch.upper()) - 64
    return n - 1


def idx_to_col(idx: int) -> str:
    idx += 1
    out = ""
    while idx:
        idx, rem = divmod(idx - 1, 26)
        out = chr(65 + rem) + out
    return out


def cell_ref_to_rc(ref: str) -> Tuple[int, int]:
    m = re.match(r"([A-Z]+)([0-9]+)", ref)
    if not m:
        raise ValueError(f"Invalid cell reference: {ref}")
    return int(m.group(2)) - 1, col_to_idx(m.group(1))


def _si_text(si: ET.Element) -> str:
    """Read shared string text while excluding phonetic guide text (rPh)."""
    parts: List[str] = []
    for child in list(si):
        if child.tag == NS_MAIN + "t":
            parts.append(child.text or "")
        elif child.tag == NS_MAIN + "r":
            t = child.find(NS_MAIN + "t")
            if t is not None:
                parts.append(t.text or "")
        # Skip rPh / phoneticPr and any other phonetic annotations.
    return "".join(parts)


def load_shared_strings(z: zipfile.ZipFile) -> List[str]:
    if "xl/sharedStrings.xml" not in z.namelist():
        return []
    shared: List[str] = []
    with z.open("xl/sharedStrings.xml") as f:
        for event, elem in ET.iterparse(f, events=("end",)):
            if elem.tag == NS_MAIN + "si":
                shared.append(_si_text(elem))
                elem.clear()
    return shared


def sheet_paths(z: zipfile.ZipFile) -> Dict[str, str]:
    wb = ET.fromstring(z.read("xl/workbook.xml"))
    rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
    rid_to_target = {rel.attrib["Id"]: rel.attrib["Target"] for rel in rels}
    paths: Dict[str, str] = {}
    for sh in wb.find(NS_MAIN + "sheets"):
        name = sh.attrib["name"].strip()
        rid = sh.attrib[NS_REL + "id"]
        target = rid_to_target[rid]
        if not target.startswith("xl/"):
            target = "xl/" + target.lstrip("/")
        paths[name] = target
    return paths


def find_sheet_path(z: zipfile.ZipFile, contains: str) -> Tuple[str, str]:
    for name, path in sheet_paths(z).items():
        if contains in name:
            return name, path
    raise KeyError(f"Sheet containing {contains!r} was not found. Available: {list(sheet_paths(z))}")


def _cell_value(cell: ET.Element, shared: List[str]) -> Optional[str]:
    typ = cell.attrib.get("t")
    v = cell.find(NS_MAIN + "v")
    if typ == "s":
        if v is None or v.text is None:
            return None
        return shared[int(v.text)]
    if typ == "inlineStr":
        # Inline strings rarely have phonetic annotations; use direct text collection.
        return "".join(t.text or "" for t in cell.iter(NS_MAIN + "t"))
    if v is None:
        return None
    return v.text


def iter_sparse_rows(xlsx_path: str, sheet_path: str) -> Iterator[Tuple[int, Dict[int, Optional[str]]]]:
    with zipfile.ZipFile(xlsx_path) as z:
        shared = load_shared_strings(z)
        with z.open(sheet_path) as f:
            for event, row in ET.iterparse(f, events=("end",)):
                if row.tag != NS_MAIN + "row":
                    continue
                r = int(row.attrib.get("r", "0")) - 1
                values: Dict[int, Optional[str]] = {}
                for c in row.findall(NS_MAIN + "c"):
                    ref = c.attrib.get("r")
                    if not ref:
                        continue
                    _, col = cell_ref_to_rc(ref)
                    values[col] = _cell_value(c, shared)
                yield r, values
                row.clear()


def load_sheet_rows(xlsx_path: str, sheet_contains: str) -> Tuple[str, List[List[Optional[str]]]]:
    with zipfile.ZipFile(xlsx_path) as z:
        _, sheet_path = find_sheet_path(z, sheet_contains)
    sparse_rows = list(iter_sparse_rows(xlsx_path, sheet_path))
    max_row = max((r for r, _ in sparse_rows), default=-1)
    max_col = max((c for _, vals in sparse_rows for c in vals), default=-1)
    rows: List[List[Optional[str]]] = [[None] * (max_col + 1) for _ in range(max_row + 1)]
    for r, vals in sparse_rows:
        for c, v in vals.items():
            rows[r][c] = v
    return sheet_contains, rows


def forward_fill(values: List[Optional[str]]) -> List[Optional[str]]:
    out: List[Optional[str]] = []
    current: Optional[str] = None
    for value in values:
        if value not in (None, ""):
            current = value
        out.append(current)
    return out


def to_int_count(value: Any) -> Optional[int]:
    if value in (None, "", "-"):
        return None
    try:
        num = float(str(value).replace(",", ""))
    except ValueError:
        return None
    if num <= 0:
        return None
    return int(round(num))


def clean_text(value: Any) -> str:
    if value is None:
        return ""
    return str(value).strip()
