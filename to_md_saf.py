#!/usr/bin/env python3
"""Zero-dependency converter from .docx and text-based .pdf to compact UTF-8 Markdown."""

from __future__ import annotations

import argparse
from dataclasses import dataclass, field
import math
import os
from pathlib import Path
import re
import sys
import tempfile
import time
import unicodedata
from typing import Any
import xml.etree.ElementTree as ET
import zipfile
import zlib

SUPPORTED_EXTENSIONS = frozenset({".docx", ".pdf"})
TJ_SPACE_THRESHOLD = -150.0
TJ_COLUMN_SHIFT_THRESHOLD = -1500.0
VERTICAL_LINE_THRESHOLD = 1.0
WORD_GAP_FACTOR = 0.18
COLUMN_GAP_FACTOR = 2.0
PARAGRAPH_GAP_FACTOR = 1.65
SAME_LINE_Y_FACTOR = 0.35
BULLET_GLYPHS = frozenset({"▪", "•", "◦", "‣", "\uf0a7", "\uf0b7"})
_NARROW_CHARS = frozenset("ilIıjtfr.,:;!'’|/-")
_WIDE_CHARS = frozenset("WMmw@%")
MAX_STREAM_DECOMPRESS_BYTES = 16 * 1024 * 1024
MAX_TOTAL_DECOMPRESS_BYTES = 64 * 1024 * 1024
MAX_REF_DEPTH = 32
MAX_BFRANGE_SPAN = 4096
MAX_ENDSTREAM_SEARCH_BYTES = 16 * 1024 * 1024

BINARY_FILTERS = frozenset({
    b"DCTDecode",
    b"JPXDecode",
    b"CCITTFaxDecode",
    b"JBIG2Decode",
    b"DCT",
    b"JPX",
    b"CCF",
})
SUPPORTED_FILTERS = frozenset({b"FlateDecode", b"Fl"})

ORDERED_NUM_FMTS = frozenset({
    "decimal",
    "decimalZero",
    "upperRoman",
    "lowerRoman",
    "upperLetter",
    "lowerLetter",
    "ordinal",
    "cardinalText",
    "ordinalText",
})

GLYPH_NAME_MAP: dict[str, str] = {
    "space": " ",
    "nbspace": " ",
    "exclam": "!",
    "quotedbl": '"',
    "numbersign": "#",
    "dollar": "$",
    "percent": "%",
    "ampersand": "&",
    "quotesingle": "'",
    "parenleft": "(",
    "parenright": ")",
    "asterisk": "*",
    "plus": "+",
    "comma": ",",
    "hyphen": "-",
    "minus": "-",
    "period": ".",
    "slash": "/",
    "colon": ":",
    "semicolon": ";",
    "less": "<",
    "equal": "=",
    "greater": ">",
    "question": "?",
    "at": "@",
    "bracketleft": "[",
    "backslash": "\\",
    "bracketright": "]",
    "asciicircum": "^",
    "underscore": "_",
    "grave": "`",
    "braceleft": "{",
    "bar": "|",
    "braceright": "}",
    "asciitilde": "~",
    # Turkish letters
    "gbreve": "ğ",
    "Gbreve": "Ğ",
    "scedilla": "ş",
    "Scedilla": "Ş",
    "dotlessi": "ı",
    "Idotaccent": "İ",
    "ccedilla": "ç",
    "Ccedilla": "Ç",
    "odieresis": "ö",
    "Odieresis": "Ö",
    "udieresis": "ü",
    "Udieresis": "Ü",
    # Common Latin punctuation & ligatures
    "fi": "fi",
    "fl": "fl",
    "ff": "ff",
    "ffi": "ffi",
    "ffl": "ffl",
    "endash": "–",
    "emdash": "—",
    "quoteleft": "‘",
    "quoteright": "’",
    "quotedblleft": "“",
    "quotedblright": "”",
    "guilsinglleft": "‹",
    "guilsinglright": "›",
    "guillemotleft": "«",
    "guillemotright": "»",
    "bullet": "•",
    "ellipsis": "…",
    "Euro": "€",
    "degree": "°",
    "plusminus": "±",
    "multiply": "×",
    "divide": "÷",
    "section": "§",
    "paragraph": "¶",
    "copyright": "©",
    "registered": "®",
    "trademark": "™",
    "perthousand": "‰",
    "dagger": "†",
    "daggerdbl": "‡",
    "trylira": "₺",
    "lira": "₺",
    "acircumflex": "â",
    "Acircumflex": "Â",
    "icircumflex": "î",
    "Icircumflex": "Î",
    "ucircumflex": "û",
    "Ucircumflex": "Û",
    "eacute": "é",
    "Eacute": "É",
    "egrave": "è",
    "Egrave": "È",
    "aacute": "á",
    "Aacute": "Á",
    "agrave": "à",
    "Agrave": "À",
}

_PDF_WS = frozenset(b"\x00\t\n\f\r ")
_PDF_DELIMS = frozenset(b"()<>[]{}/%")
_PDF_OBJ_RE = re.compile(rb"(?:(?<=[\x00\t\n\f\r ])|\A)(\d+)\s+(\d+)\s+obj(?=[\x00\t\n\f\r /<\[(%])")
_PDF_TRAILER_RE = re.compile(rb"(?:(?<=[\x00\t\n\f\r ])|\A)trailer(?=[\x00\t\n\f\r <])")
_CTRL_CHARS_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")
_MULTI_NL_RE = re.compile(r"\n{3,}")
_HEX_TOKEN_RE = re.compile(rb"<([0-9A-Fa-f\s]*)>")
_HEADING_NAME_RE = re.compile(r"^(?:heading|baslik|başlık)\s*([1-9])$")


class ConversionError(Exception):
    """Raised when a document cannot be converted."""


@dataclass
class ConversionResult:
    source: Path
    output: Path | None = None
    ok: bool = False
    chars: int = 0
    elapsed: float = 0.0
    warnings: list[str] = field(default_factory=list)
    error: str | None = None


def normalize_markdown(text: str) -> str:
    """Normalize extracted Markdown in a single clean pass."""
    cleaned = text.replace("\r\n", "\n").replace("\r", "\n").replace("\u00a0", " ")
    cleaned = _CTRL_CHARS_RE.sub("", cleaned)
    lines = [line.rstrip(" \t") for line in cleaned.split("\n")]
    normalized = _MULTI_NL_RE.sub("\n\n", "\n".join(lines)).strip("\n")
    if not normalized or not normalized.strip():
        return ""
    return normalized + "\n"


def resolve_output_path(source: Path, overwrite: bool) -> Path:
    """Choose target .md path next to source, avoiding accidental collisions."""
    candidate = source.with_suffix(".md")
    if overwrite or not candidate.exists():
        return candidate
    index = 2
    while True:
        alt = source.with_name(f"{source.stem}_{index}.md")
        if not alt.exists():
            return alt
        index += 1


def atomic_write_utf8(target: Path, content: str) -> None:
    """Write UTF-8 (no BOM) LF text atomically in the target directory."""
    tmp_path: Path | None = None
    try:
        with tempfile.NamedTemporaryFile(
            mode="w",
            encoding="utf-8",
            newline="\n",
            dir=target.parent,
            prefix=f".{target.stem}_",
            suffix=".tmp",
            delete=False,
        ) as tmp:
            tmp_path = Path(tmp.name)
            tmp.write(content)
        os.replace(tmp_path, target)
    except Exception:
        if tmp_path is not None and tmp_path.exists():
            try:
                tmp_path.unlink()
            except OSError:
                pass
        raise


# ---------------------------------------------------------------------------
# DOCX Extraction
# ---------------------------------------------------------------------------


def _local(tag: str) -> str:
    if tag.startswith("{"):
        return tag.rsplit("}", 1)[1]
    return tag


def _attr(elem: ET.Element, name: str) -> str | None:
    for key, value in elem.attrib.items():
        if _local(key) == name:
            return value
    return None


def _child(elem: ET.Element, name: str) -> ET.Element | None:
    for ch in elem:
        if _local(ch.tag) == name:
            return ch
    return None


def _normalize_style_key(value: str) -> str:
    normalized = unicodedata.normalize("NFC", value).replace("İ", "i").replace("I", "i").replace("ı", "i")
    return " ".join(normalized.lower().split())


@dataclass
class _RawStyle:
    style_id: str
    name: str = ""
    based_on: str | None = None
    outline_lvl: int | None = None
    num_id: str | None = None
    ilvl: int | None = None


@dataclass
class _ResolvedStyle:
    outline_lvl: int | None = None
    num_id: str | None = None
    ilvl: int | None = None
    heading_level: int | None = None
    list_kind: str | None = None  # "ordered" | "unordered" | None


def _match_style_name(name: str, style_id: str) -> tuple[int | None, str | None]:
    for raw in (name, style_id):
        if not raw:
            continue
        key = _normalize_style_key(raw)
        if key == "title":
            return 1, None
        if key == "subtitle":
            return 2, None
        m = _HEADING_NAME_RE.match(key)
        if m:
            return min(int(m.group(1)), 6), None
        compact = re.sub(r"[^a-zçğıöşü0-9]+", "", key)
        m2 = _HEADING_NAME_RE.match(compact)
        if m2:
            return min(int(m2.group(1)), 6), None
        if key in ("list number", "liste numara") or "listnumber" in compact:
            return None, "ordered"
        if key in ("list", "list bullet", "liste", "list paragraph") or compact.startswith("listbullet"):
            return None, "unordered"
    return None, None


def _parse_styles(xml_bytes: bytes) -> dict[str, _ResolvedStyle]:
    try:
        root = ET.fromstring(xml_bytes)
    except ET.ParseError:
        return {}

    raw_styles: dict[str, _RawStyle] = {}
    for elem in root:
        if _local(elem.tag) != "style":
            continue
        style_id = _attr(elem, "styleId")
        if not style_id:
            continue
        st = _RawStyle(style_id=style_id)
        name_el = _child(elem, "name")
        if name_el is not None:
            st.name = _attr(name_el, "val") or ""
        based_el = _child(elem, "basedOn")
        if based_el is not None:
            st.based_on = _attr(based_el, "val")
        ppr = _child(elem, "pPr")
        if ppr is not None:
            out_el = _child(ppr, "outlineLvl")
            if out_el is not None:
                val = _attr(out_el, "val")
                if val is not None and val.isdigit():
                    st.outline_lvl = int(val)
            num_pr = _child(ppr, "numPr")
            if num_pr is not None:
                num_id_el = _child(num_pr, "numId")
                ilvl_el = _child(num_pr, "ilvl")
                if num_id_el is not None:
                    st.num_id = _attr(num_id_el, "val")
                if ilvl_el is not None:
                    iv = _attr(ilvl_el, "val")
                    if iv is not None and iv.isdigit():
                        st.ilvl = int(iv)
        raw_styles[style_id] = st

    cache: dict[str, _ResolvedStyle] = {}

    def resolve(sid: str, visiting: set[str]) -> _ResolvedStyle:
        if sid in cache:
            return cache[sid]
        if sid in visiting:
            return _ResolvedStyle()
        raw = raw_styles.get(sid)
        if raw is None:
            return _ResolvedStyle()

        visiting.add(sid)
        base = resolve(raw.based_on, visiting) if raw.based_on else _ResolvedStyle()
        visiting.remove(sid)

        outline_lvl = raw.outline_lvl if raw.outline_lvl is not None else base.outline_lvl
        num_id = raw.num_id if raw.num_id is not None else base.num_id
        ilvl = raw.ilvl if raw.ilvl is not None else base.ilvl

        name_heading, name_list = _match_style_name(raw.name, raw.style_id)
        heading_level: int | None
        if outline_lvl is not None:
            if 0 <= outline_lvl <= 8:
                heading_level = min(outline_lvl + 1, 6)
            elif outline_lvl == 9:
                heading_level = None
            else:
                heading_level = name_heading if name_heading is not None else base.heading_level
        else:
            heading_level = name_heading if name_heading is not None else base.heading_level

        list_kind = name_list if name_list is not None else base.list_kind
        resolved = _ResolvedStyle(
            outline_lvl=outline_lvl,
            num_id=num_id,
            ilvl=ilvl,
            heading_level=heading_level,
            list_kind=list_kind,
        )
        cache[sid] = resolved
        return resolved

    for sid in raw_styles:
        resolve(sid, set())
    return cache


def _parse_numbering(xml_bytes: bytes) -> dict[str, dict[int, bool]]:
    """Return mapping: numId -> {ilvl: is_ordered}."""
    try:
        root = ET.fromstring(xml_bytes)
    except ET.ParseError:
        return {}

    abstract_map: dict[str, dict[int, bool]] = {}
    for elem in root:
        if _local(elem.tag) != "abstractNum":
            continue
        abs_id = _attr(elem, "abstractNumId")
        if abs_id is None:
            continue
        levels: dict[int, bool] = {}
        for ch in elem:
            if _local(ch.tag) != "lvl":
                continue
            ilvl_str = _attr(ch, "ilvl")
            if ilvl_str is None or not ilvl_str.isdigit():
                continue
            fmt_el = _child(ch, "numFmt")
            fmt = (_attr(fmt_el, "val") or "") if fmt_el is not None else ""
            levels[int(ilvl_str)] = fmt in ORDERED_NUM_FMTS
        abstract_map[abs_id] = levels

    result: dict[str, dict[int, bool]] = {}
    for elem in root:
        if _local(elem.tag) != "num":
            continue
        num_id = _attr(elem, "numId")
        if num_id is None:
            continue
        abs_ref = _child(elem, "abstractNumId")
        abs_id = _attr(abs_ref, "val") if abs_ref is not None else None
        levels = dict(abstract_map.get(abs_id or "", {}))
        for ch in elem:
            if _local(ch.tag) != "lvlOverride":
                continue
            ilvl_str = _attr(ch, "ilvl")
            if ilvl_str is None or not ilvl_str.isdigit():
                continue
            lvl_el = _child(ch, "lvl")
            if lvl_el is not None:
                fmt_el = _child(lvl_el, "numFmt")
                if fmt_el is not None:
                    fmt = _attr(fmt_el, "val") or ""
                    levels[int(ilvl_str)] = fmt in ORDERED_NUM_FMTS
        result[num_id] = levels
    return result


def _extract_paragraph_text(p_elem: ET.Element) -> str:
    parts: list[str] = []
    # Stack of field states: "instr" (between begin and separate) or "result" (after separate)
    field_stack: list[str] = []

    def in_instr() -> bool:
        return "instr" in field_stack

    def walk(node: ET.Element) -> None:
        tag = _local(node.tag)
        if tag in (
            "pPr",
            "rPr",
            "del",
            "moveFrom",
            "instrText",
            "delText",
            "bookmarkStart",
            "bookmarkEnd",
            "commentRangeStart",
            "commentRangeEnd",
            "proofErr",
        ):
            return
        if tag == "fldChar":
            ftype = _attr(node, "fldCharType")
            if ftype == "begin":
                field_stack.append("instr")
            elif ftype == "separate":
                if field_stack:
                    field_stack[-1] = "result"
            elif ftype == "end":
                if field_stack:
                    field_stack.pop()
            return
        if tag == "t":
            if not in_instr() and node.text:
                parts.append(node.text)
            return
        if tag == "tab":
            if not in_instr():
                parts.append(" ")
            return
        if tag in ("br", "cr"):
            if not in_instr():
                parts.append("\n")
            return
        for ch in node:
            walk(ch)

    for ch in p_elem:
        walk(ch)
    return "".join(parts)


def _format_docx_paragraph(
    p_elem: ET.Element,
    styles: dict[str, _ResolvedStyle],
    numbering: dict[str, dict[int, bool]],
) -> tuple[str, bool]:
    """Return (formatted_text, is_list_item)."""
    raw_text = _extract_paragraph_text(p_elem).strip()
    if not raw_text:
        return "", False

    ppr = _child(p_elem, "pPr")
    style_res = _ResolvedStyle()
    direct_outline: int | None = None
    direct_num_id: str | None = None
    direct_ilvl: int | None = None

    if ppr is not None:
        pstyle = _child(ppr, "pStyle")
        if pstyle is not None:
            sid = _attr(pstyle, "val")
            if sid and sid in styles:
                style_res = styles[sid]
        out_el = _child(ppr, "outlineLvl")
        if out_el is not None:
            val = _attr(out_el, "val")
            if val is not None and val.isdigit():
                direct_outline = int(val)
        num_pr = _child(ppr, "numPr")
        if num_pr is not None:
            nid_el = _child(num_pr, "numId")
            ilvl_el = _child(num_pr, "ilvl")
            if nid_el is not None:
                direct_num_id = _attr(nid_el, "val")
            if ilvl_el is not None:
                iv = _attr(ilvl_el, "val")
                if iv is not None and iv.isdigit():
                    direct_ilvl = int(iv)

    if direct_outline is not None:
        if 0 <= direct_outline <= 8:
            heading_level: int | None = min(direct_outline + 1, 6)
        elif direct_outline == 9:
            heading_level = None
        else:
            heading_level = style_res.heading_level
    else:
        heading_level = style_res.heading_level

    effective_num_id = direct_num_id if direct_num_id is not None else style_res.num_id
    effective_ilvl = direct_ilvl if direct_ilvl is not None else (style_res.ilvl or 0)

    if effective_num_id == "0":
        is_list = False
        ordered = False
    elif effective_num_id is not None and effective_num_id in numbering:
        is_list = True
        ordered = numbering[effective_num_id].get(effective_ilvl, False)
    elif effective_num_id is not None:
        is_list = True
        ordered = style_res.list_kind == "ordered"
    elif style_res.list_kind is not None:
        is_list = True
        ordered = style_res.list_kind == "ordered"
    else:
        is_list = False
        ordered = False

    if heading_level is not None and not (direct_num_id is not None and direct_num_id != "0"):
        single_line = " ".join(raw_text.splitlines()).strip()
        return f"{'#' * heading_level} {single_line}", False

    if is_list:
        indent = "  " * max(effective_ilvl, 0)
        marker = "1. " if ordered else "- "
        return f"{indent}{marker}{raw_text}", True

    return raw_text, False


def _format_docx_table(tbl_elem: ET.Element) -> str:
    rows: list[list[str]] = []
    for tr in tbl_elem:
        if _local(tr.tag) != "tr":
            continue
        row: list[str] = []
        for tc in tr:
            if _local(tc.tag) != "tc":
                continue
            tc_pr = _child(tc, "tcPr")
            grid_span = 1
            vmerge_continue = False
            if tc_pr is not None:
                gs_el = _child(tc_pr, "gridSpan")
                if gs_el is not None:
                    gs_val = _attr(gs_el, "val")
                    if gs_val and gs_val.isdigit():
                        grid_span = max(1, int(gs_val))
                vm_el = _child(tc_pr, "vMerge")
                if vm_el is not None:
                    vm_val = _attr(vm_el, "val")
                    if vm_val is None or vm_val == "continue":
                        vmerge_continue = True

            if vmerge_continue:
                cell_text = ""
            else:
                cell_parts: list[str] = []
                for child in tc:
                    ctag = _local(child.tag)
                    if ctag == "p":
                        pt = _extract_paragraph_text(child)
                        if pt.strip():
                            cell_parts.append(pt.strip())
                    elif ctag == "sdt":
                        sdt_content = _child(child, "sdtContent")
                        if sdt_content is not None:
                            for sc in sdt_content:
                                if _local(sc.tag) == "p":
                                    pt = _extract_paragraph_text(sc)
                                    if pt.strip():
                                        cell_parts.append(pt.strip())
                joined = " ".join(cell_parts)
                joined = joined.replace("\r\n", " ").replace("\r", " ").replace("\n", " ")
                joined = " ".join(joined.split())
                cell_text = joined.replace("|", "\\|")

            row.append(cell_text)
            for _ in range(grid_span - 1):
                row.append("")
        if row:
            rows.append(row)

    if not rows:
        return ""
    if all(not cell.strip() for row in rows for cell in row):
        return ""

    width = max(len(r) for r in rows)
    padded = [r + [""] * (width - len(r)) for r in rows]

    lines = ["| " + " | ".join(padded[0]) + " |"]
    lines.append("| " + " | ".join(["---"] * width) + " |")
    for row in padded[1:]:
        lines.append("| " + " | ".join(row) + " |")
    return "\n".join(lines)


def extract_docx(path: Path) -> tuple[str, list[str]]:
    """Extract Markdown from a .docx file without extracting to disk."""
    warnings: list[str] = []
    try:
        zf = zipfile.ZipFile(path, "r")
    except (zipfile.BadZipFile, OSError) as exc:
        raise ConversionError(f"Invalid DOCX archive: {exc}") from exc

    with zf:
        try:
            doc_bytes = zf.read("word/document.xml")
        except KeyError as exc:
            raise ConversionError("DOCX missing word/document.xml") from exc

        try:
            doc_root = ET.fromstring(doc_bytes)
        except ET.ParseError as exc:
            raise ConversionError(f"Corrupted word/document.xml: {exc}") from exc

        styles: dict[str, _ResolvedStyle] = {}
        if "word/styles.xml" in zf.namelist():
            styles = _parse_styles(zf.read("word/styles.xml"))

        numbering: dict[str, dict[int, bool]] = {}
        if "word/numbering.xml" in zf.namelist():
            numbering = _parse_numbering(zf.read("word/numbering.xml"))

    body = _child(doc_root, "body")
    if body is None:
        raise ConversionError("DOCX missing w:body element")

    blocks: list[tuple[str, bool]] = []  # (text, is_list)

    def walk_container(container: ET.Element) -> None:
        for child in container:
            tag = _local(child.tag)
            if tag == "p":
                text, is_list = _format_docx_paragraph(child, styles, numbering)
                if text:
                    blocks.append((text, is_list))
            elif tag == "tbl":
                tbl_md = _format_docx_table(child)
                if tbl_md:
                    blocks.append((tbl_md, False))
            elif tag == "sdt":
                sdt_content = _child(child, "sdtContent")
                if sdt_content is not None:
                    walk_container(sdt_content)

    walk_container(body)

    if not blocks:
        return "", warnings

    out_parts: list[str] = []
    prev_is_list = False
    for idx, (text, is_list) in enumerate(blocks):
        if idx > 0:
            out_parts.append("\n" if (is_list and prev_is_list) else "\n\n")
        out_parts.append(text)
        prev_is_list = is_list

    return "".join(out_parts), warnings


# ---------------------------------------------------------------------------
# PDF Extraction (Best-Effort Pure Stdlib)
# ---------------------------------------------------------------------------


@dataclass(frozen=True)
class _PdfRef:
    obj_num: int
    gen_num: int = 0


@dataclass
class _PdfStream:
    dictionary: dict[bytes, Any]
    raw_bytes: bytes


class _PdfTokenizer:
    """Single-pass PDF byte tokenizer that always advances on malformed tokens."""

    __slots__ = ("data", "length", "pos")

    def __init__(self, data: bytes, start: int = 0) -> None:
        self.data = data
        self.length = len(data)
        self.pos = start

    def _skip_ws_and_comments(self) -> None:
        data = self.data
        n = self.length
        p = self.pos
        while p < n:
            b = data[p]
            if b in _PDF_WS:
                p += 1
            elif b == 37:  # '%'
                p += 1
                while p < n and data[p] not in (10, 13):
                    p += 1
            else:
                break
        self.pos = p

    def next_token(self) -> tuple[str, Any] | None:
        self._skip_ws_and_comments()
        if self.pos >= self.length:
            return None

        data = self.data
        n = self.length
        p = self.pos
        b = data[p]

        if b == 40:  # '(' literal string
            return ("str", self._read_literal_string())
        if b == 60:  # '<' hex string or '<<' dict start
            if p + 1 < n and data[p + 1] == 60:
                self.pos = p + 2
                return ("ldict", b"<<")
            return ("hex", self._read_hex_string())
        if b == 62:  # '>' or '>>'
            if p + 1 < n and data[p + 1] == 62:
                self.pos = p + 2
                return ("rdict", b">>")
            self.pos = p + 1
            return ("op", b">")
        if b == 91:  # '['
            self.pos = p + 1
            return ("lbracket", b"[")
        if b == 93:  # ']'
            self.pos = p + 1
            return ("rbracket", b"]")
        if b == 47:  # '/' name
            return ("name", self._read_name())
        if b in (123, 125):  # '{', '}'
            self.pos = p + 1
            return ("op", bytes((b,)))

        # Regular token (number, bool, null, keyword/operator)
        start = p
        while p < n and data[p] not in _PDF_WS and data[p] not in _PDF_DELIMS:
            p += 1
        if p == start:
            self.pos = p + 1
            return ("op", bytes((b,)))
        self.pos = p
        raw = data[start:p]
        if raw == b"true":
            return ("bool", True)
        if raw == b"false":
            return ("bool", False)
        if raw == b"null":
            return ("null", None)
        num = _try_parse_pdf_number(raw)
        if num is not None:
            return ("num", num)
        return ("op", raw)

    def _read_literal_string(self) -> bytes:
        data = self.data
        n = self.length
        p = self.pos + 1  # skip '('
        depth = 1
        out = bytearray()
        while p < n and depth > 0:
            b = data[p]
            if b == 92:  # '\\'
                p += 1
                if p >= n:
                    break
                esc = data[p]
                if esc == 110:  # n
                    out.append(10)
                    p += 1
                elif esc == 114:  # r
                    out.append(13)
                    p += 1
                elif esc == 116:  # t
                    out.append(9)
                    p += 1
                elif esc == 98:  # b
                    out.append(8)
                    p += 1
                elif esc == 102:  # f
                    out.append(12)
                    p += 1
                elif esc in (40, 41, 92):  # '(', ')', '\\'
                    out.append(esc)
                    p += 1
                elif esc == 13:  # line continuation \r or \r\n
                    p += 1
                    if p < n and data[p] == 10:
                        p += 1
                elif esc == 10:  # line continuation \n
                    p += 1
                elif 48 <= esc <= 55:  # 1-3 digit octal escape
                    oct_val = esc - 48
                    p += 1
                    for _ in range(2):
                        if p < n and 48 <= data[p] <= 55:
                            oct_val = oct_val * 8 + (data[p] - 48)
                            p += 1
                        else:
                            break
                    out.append(oct_val & 0xFF)
                else:
                    out.append(esc)
                    p += 1
            elif b == 40:  # '('
                depth += 1
                out.append(b)
                p += 1
            elif b == 41:  # ')'
                depth -= 1
                if depth > 0:
                    out.append(b)
                p += 1
            elif b == 13:
                out.append(10)
                p += 1
                if p < n and data[p] == 10:
                    p += 1
            else:
                out.append(b)
                p += 1
        self.pos = p
        return bytes(out)

    def _read_hex_string(self) -> bytes:
        data = self.data
        n = self.length
        p = self.pos + 1  # skip '<'
        hex_chars = bytearray()
        while p < n:
            b = data[p]
            p += 1
            if b == 62:  # '>'
                break
            if b in _PDF_WS:
                continue
            hex_chars.append(b)
        self.pos = p
        if len(hex_chars) % 2 == 1:
            hex_chars.append(48)  # '0'
        try:
            return bytes.fromhex(hex_chars.decode("ascii"))
        except (ValueError, UnicodeDecodeError):
            return b""

    def _read_name(self) -> bytes:
        data = self.data
        n = self.length
        p = self.pos + 1  # skip '/'
        out = bytearray()
        while p < n and data[p] not in _PDF_WS and data[p] not in _PDF_DELIMS:
            b = data[p]
            if b == 35 and p + 2 < n:  # '#XX'
                hx = data[p + 1 : p + 3]
                try:
                    out.append(int(hx.decode("ascii"), 16))
                    p += 3
                    continue
                except (ValueError, UnicodeDecodeError):
                    pass
            out.append(b)
            p += 1
        self.pos = p
        return bytes(out)


def _try_parse_pdf_number(raw: bytes) -> int | float | None:
    try:
        if b"." in raw:
            return float(raw)
        return int(raw)
    except ValueError:
        return None


def _parse_pdf_value(tok: _PdfTokenizer, first_token: tuple[str, Any] | None = None, depth: int = 0) -> Any:
    if depth > MAX_REF_DEPTH:
        return None
    t = first_token if first_token is not None else tok.next_token()
    if t is None:
        return None
    kind, val = t
    if kind == "ldict":
        return _parse_pdf_dict(tok, depth + 1)
    if kind == "lbracket":
        return _parse_pdf_array(tok, depth + 1)
    if kind in ("str", "hex", "name", "num", "bool", "null"):
        return val
    return t


def _parse_pdf_array(tok: _PdfTokenizer, depth: int) -> list[Any]:
    items: list[Any] = []
    while True:
        t = tok.next_token()
        if t is None or t[0] == "rbracket":
            break
        if t[0] == "rdict":
            continue
        val = _parse_pdf_value(tok, t, depth)
        if (
            isinstance(val, tuple)
            and len(val) == 2
            and val[0] == "op"
            and val[1] == b"R"
            and len(items) >= 2
            and isinstance(items[-2], int)
            and not isinstance(items[-2], bool)
            and isinstance(items[-1], int)
            and not isinstance(items[-1], bool)
        ):
            gen = items.pop()
            obj_num = items.pop()
            items.append(_PdfRef(obj_num, gen))
        else:
            items.append(val)
    return items


def _parse_pdf_dict(tok: _PdfTokenizer, depth: int) -> dict[bytes, Any]:
    result: dict[bytes, Any] = {}
    while True:
        t = tok.next_token()
        if t is None or t[0] == "rdict":
            break
        if t[0] != "name":
            continue
        key: bytes = t[1]
        vt = tok.next_token()
        if vt is None or vt[0] == "rdict":
            break
        val = _parse_pdf_value(tok, vt, depth)
        if isinstance(val, int) and not isinstance(val, bool):
            saved = tok.pos
            t2 = tok.next_token()
            if t2 is not None and t2[0] == "num" and isinstance(t2[1], int):
                t3 = tok.next_token()
                if t3 is not None and t3[0] == "op" and t3[1] == b"R":
                    result[key] = _PdfRef(val, t2[1])
                    continue
            tok.pos = saved
        result[key] = val
    return result


def _parse_hex_bytes(token: bytes) -> bytes:
    cleaned = b"".join(token.split())
    if len(cleaned) % 2 == 1:
        cleaned += b"0"
    try:
        return bytes.fromhex(cleaned.decode("ascii"))
    except (ValueError, UnicodeDecodeError):
        return b""


def _decode_utf16be_hex(raw: bytes) -> str:
    if not raw:
        return ""
    if len(raw) == 1:
        return chr(raw[0])
    if len(raw) % 2 == 1:
        raw = b"\x00" + raw
    return raw.decode("utf-16-be", errors="replace")


def _parse_tounicode_cmap(cmap_bytes: bytes) -> tuple[dict[bytes, str], list[int]]:
    """Parse /ToUnicode CMap into (mapping, sorted_lengths_desc)."""
    mapping: dict[bytes, str] = {}

    # beginbfchar ... endbfchar
    for match in re.finditer(rb"beginbfchar\b(.*?)endbfchar\b", cmap_bytes, re.S):
        hex_tokens = _HEX_TOKEN_RE.findall(match.group(1))
        for i in range(0, len(hex_tokens) - 1, 2):
            src = _parse_hex_bytes(hex_tokens[i])
            dst_raw = _parse_hex_bytes(hex_tokens[i + 1])
            if src:
                mapping[src] = _decode_utf16be_hex(dst_raw)

    # beginbfrange ... endbfrange
    for match in re.finditer(rb"beginbfrange\b(.*?)endbfrange\b", cmap_bytes, re.S):
        block = match.group(1)
        pos = 0
        blen = len(block)
        while pos < blen:
            m_src = _HEX_TOKEN_RE.search(block, pos)
            if not m_src:
                break
            m_end = _HEX_TOKEN_RE.search(block, m_src.end())
            if not m_end:
                break
            src_start = _parse_hex_bytes(m_src.group(1))
            src_end = _parse_hex_bytes(m_end.group(1))
            pos = m_end.end()
            while pos < blen and block[pos] in _PDF_WS:
                pos += 1
            if pos >= blen or not src_start or not src_end:
                continue
            start_int = int.from_bytes(src_start, "big")
            end_int = int.from_bytes(src_end, "big")
            code_len = len(src_start)
            if end_int < start_int or (end_int - start_int) > MAX_BFRANGE_SPAN:
                # Skip past array or hex token safely
                if block[pos] == 91:  # '['
                    close = block.find(b"]", pos)
                    pos = close + 1 if close != -1 else blen
                else:
                    m_skip = _HEX_TOKEN_RE.search(block, pos)
                    pos = m_skip.end() if m_skip else blen
                continue

            if block[pos] == 91:  # '[' array destination
                close = block.find(b"]", pos)
                if close == -1:
                    break
                dst_tokens = _HEX_TOKEN_RE.findall(block[pos + 1 : close])
                for offset, dt in enumerate(dst_tokens):
                    code_int = start_int + offset
                    if code_int > end_int:
                        break
                    mapping[code_int.to_bytes(code_len, "big")] = _decode_utf16be_hex(_parse_hex_bytes(dt))
                pos = close + 1
            else:
                m_dst = _HEX_TOKEN_RE.search(block, pos)
                if not m_dst:
                    break
                dst_bytes = _parse_hex_bytes(m_dst.group(1))
                pos = m_dst.end()
                if not dst_bytes:
                    continue
                if len(dst_bytes) <= 2:
                    dst_int = int.from_bytes(dst_bytes, "big")
                    for offset in range(end_int - start_int + 1):
                        key = (start_int + offset).to_bytes(code_len, "big")
                        val_int = dst_int + offset
                        if 0 <= val_int <= 0x10FFFF:
                            mapping[key] = chr(val_int)
                else:
                    # Multi-unit UTF-16-BE (e.g., surrogate pair) incrementing last unit
                    prefix = dst_bytes[:-2]
                    last_unit = int.from_bytes(dst_bytes[-2:], "big")
                    for offset in range(end_int - start_int + 1):
                        key = (start_int + offset).to_bytes(code_len, "big")
                        u = last_unit + offset
                        if 0 <= u <= 0xFFFF:
                            mapping[key] = _decode_utf16be_hex(prefix + u.to_bytes(2, "big"))

    code_lengths = sorted({len(k) for k in mapping}, reverse=True)
    return mapping, code_lengths


def _glyph_to_char(name: bytes) -> str | None:
    try:
        sname = name.decode("ascii")
    except UnicodeDecodeError:
        return None
    if sname in GLYPH_NAME_MAP:
        return GLYPH_NAME_MAP[sname]
    if sname.startswith("uni") and len(sname) == 7:
        try:
            return chr(int(sname[3:], 16))
        except ValueError:
            return None
    if sname.startswith("u") and 5 <= len(sname) <= 7:
        try:
            code = int(sname[1:], 16)
            if 0 <= code <= 0x10FFFF:
                return chr(code)
        except ValueError:
            return None
    if len(sname) == 1:
        return sname
    return None


class _FontDecoder:
    """Per-font Unicode decoder honoring priority: ToUnicode > Encoding > UTF-16 BOM > cp1252 > latin-1."""

    def __init__(
        self,
        cmap: dict[bytes, str] | None = None,
        code_lengths: list[int] | None = None,
        byte_map: dict[int, str] | None = None,
        widths: dict[int, float] | None = None,
        default_width: float = 0.0,
        is_cid: bool = False,
    ) -> None:
        self.cmap = cmap or {}
        self.code_lengths = code_lengths or []
        self.byte_map = byte_map or {}
        self.widths = widths or {}
        self.default_width = default_width
        self.is_cid = is_cid

    def estimate_advance(
        self,
        raw: bytes,
        decoded: str,
        font_size: float,
        char_spacing: float = 0.0,
        word_spacing: float = 0.0,
        horiz_scale: float = 100.0,
    ) -> float:
        scale = horiz_scale / 100.0
        if self.widths and raw:
            total = 0.0
            i = 0
            n = len(raw)
            fallback_w = self.default_width or 500.0
            while i < n:
                clen = 1
                if self.code_lengths:
                    matched = False
                    for candidate_len in self.code_lengths:
                        if i + candidate_len <= n and raw[i : i + candidate_len] in self.cmap:
                            clen = candidate_len
                            matched = True
                            break
                    if not matched and self.is_cid and i + 2 <= n and n % 2 == 0:
                        clen = 2
                elif self.is_cid and i + 2 <= n and n % 2 == 0:
                    clen = 2
                code = int.from_bytes(raw[i : i + clen], "big")
                w = self.widths.get(code, fallback_w)
                total += ((w / 1000.0) * font_size + char_spacing + (word_spacing if code == 32 else 0.0)) * scale
                i += clen
            return total

        if not decoded:
            return 0.0
        width_units = 0.0
        for ch in decoded:
            if ch in _NARROW_CHARS:
                width_units += 0.30
            elif ch == " ":
                width_units += 0.28
            elif ch in _WIDE_CHARS:
                width_units += 0.78
            elif ch.isupper():
                width_units += 0.62
            else:
                width_units += 0.50
        return (width_units * font_size + char_spacing * len(decoded) + word_spacing * decoded.count(" ")) * scale

    def decode(self, raw: bytes) -> str:
        if not raw:
            return ""
        # 1. ToUnicode CMap (longest-match-first)
        if self.cmap:
            out: list[str] = []
            i = 0
            n = len(raw)
            while i < n:
                matched = False
                for clen in self.code_lengths:
                    if i + clen <= n:
                        chunk = raw[i : i + clen]
                        if chunk in self.cmap:
                            out.append(self.cmap[chunk])
                            i += clen
                            matched = True
                            break
                if not matched:
                    b = raw[i]
                    if b in self.byte_map:
                        out.append(self.byte_map[b])
                    else:
                        out.append(self._decode_fallback_byte(b))
                    i += 1
            return "".join(out)

        # 2. Encoding + Differences map
        if self.byte_map:
            return "".join(
                self.byte_map[b] if b in self.byte_map else self._decode_fallback_byte(b)
                for b in raw
            )

        # 3. UTF-16 if BOM present
        if raw.startswith(b"\xfe\xff"):
            return raw[2:].decode("utf-16-be", errors="replace")
        if raw.startswith(b"\xff\xfe"):
            return raw[2:].decode("utf-16-le", errors="replace")

        # 4. cp1252 fallback, then latin-1
        try:
            return raw.decode("cp1252")
        except UnicodeDecodeError:
            return raw.decode("latin-1", errors="replace")

    @staticmethod
    def _decode_fallback_byte(b: int) -> str:
        try:
            return bytes((b,)).decode("cp1252")
        except UnicodeDecodeError:
            return chr(b)


def _apply_png_predictor(data: bytes, columns: int) -> bytes:
    """Undo PNG row predictors (10-15) commonly used in PDF 1.5+ Flate streams."""
    if columns <= 0:
        return data
    row_size = columns + 1
    out = bytearray()
    prev = bytearray(columns)
    pos = 0
    total = len(data)
    while pos + row_size <= total:
        filt = data[pos]
        row = bytearray(data[pos + 1 : pos + row_size])
        pos += row_size
        if filt == 0:
            pass
        elif filt == 1:  # Sub
            for i in range(1, columns):
                row[i] = (row[i] + row[i - 1]) & 0xFF
        elif filt == 2:  # Up
            for i in range(columns):
                row[i] = (row[i] + prev[i]) & 0xFF
        elif filt == 3:  # Average
            for i in range(columns):
                left = row[i - 1] if i > 0 else 0
                row[i] = (row[i] + ((left + prev[i]) >> 1)) & 0xFF
        elif filt == 4:  # Paeth
            for i in range(columns):
                a = row[i - 1] if i > 0 else 0
                b = prev[i]
                c = prev[i - 1] if i > 0 else 0
                p = a + b - c
                pa, pb, pc = abs(p - a), abs(p - b), abs(p - c)
                if pa <= pb and pa <= pc:
                    pr = a
                elif pb <= pc:
                    pr = b
                else:
                    pr = c
                row[i] = (row[i] + pr) & 0xFF
        out.extend(row)
        prev = row
    return bytes(out)


class _PdfReader:
    def __init__(self, data: bytes) -> None:
        self.data = data
        self.length = len(data)
        self.warnings: list[str] = []
        self.total_decompressed = 0
        self.objects: dict[int, int] = {}  # obj_num -> body byte offset
        self.parsed_cache: dict[int, Any] = {}
        self.embedded_objects: dict[int, Any] = {}  # objects decoded from /ObjStm
        self.stream_records: list[tuple[dict[bytes, Any], int, int]] = []  # (dict, start, end)
        self.trailer_dicts: list[dict[bytes, Any]] = []
        self.font_cache: dict[int, _FontDecoder] = {}
        self._index_document()

    def _index_document(self) -> None:
        # Index indirect objects and skip stream payloads safely using bytes.find.
        pos = 0
        data = self.data
        n = self.length
        while pos < n:
            m = _PDF_OBJ_RE.search(data, pos)
            if not m:
                break
            obj_num = int(m.group(1))
            body_start = m.end()
            self.objects[obj_num] = body_start

            tok = _PdfTokenizer(data, body_start)
            first = tok.next_token()
            if first is not None and first[0] == "ldict":
                d = _parse_pdf_dict(tok, 1)
                if d.get(b"Type") == b"XRef":
                    self.trailer_dicts.append(d)
                # Check if followed by 'stream' keyword on proper boundary
                stream_info = self._find_stream_after(tok.pos, d)
                if stream_info is not None:
                    s_start, s_end = stream_info
                    if not self._is_skipped_binary_stream(d):
                        self.stream_records.append((d, s_start, s_end))
                    pos = s_end
                    continue
            pos = body_start

        # Collect classic trailer dictionaries
        tpos = 0
        while tpos < n:
            tm = _PDF_TRAILER_RE.search(data, tpos)
            if not tm:
                break
            ttok = _PdfTokenizer(data, tm.end())
            tfirst = ttok.next_token()
            if tfirst is not None and tfirst[0] == "ldict":
                self.trailer_dicts.append(_parse_pdf_dict(ttok, 1))
            tpos = tm.end()

    def _is_encrypted(self) -> bool:
        return any(b"Encrypt" in d for d in self.trailer_dicts)

    def _is_skipped_binary_stream(self, d: dict[bytes, Any]) -> bool:
        if d.get(b"Subtype") == b"Image":
            return True
        if b"Length1" in d or b"Length2" in d or b"Length3" in d:
            return True
        filt = d.get(b"Filter")
        if isinstance(filt, bytes) and filt in BINARY_FILTERS:
            return True
        if isinstance(filt, list) and any(isinstance(f, bytes) and f in BINARY_FILTERS for f in filt):
            return True
        return False

    def _find_stream_after(self, pos: int, d: dict[bytes, Any]) -> tuple[int, int] | None:
        data = self.data
        n = self.length
        p = pos
        while p < n and data[p] in _PDF_WS:
            p += 1
        if not data.startswith(b"stream", p):
            return None
        after = p + 6
        if after < n and data[after : after + 2] == b"\r\n":
            data_start = after + 2
        elif after < n and data[after] in (10, 13):
            data_start = after + 1
        else:
            return None

        # Resolve direct or indirect /Length if available
        length_val = self.resolve(d.get(b"Length"))
        if isinstance(length_val, int) and length_val >= 0:
            candidate_end = data_start + length_val
            if candidate_end <= n:
                end_check = data.find(b"endstream", candidate_end, min(n, candidate_end + 16))
                if end_check != -1:
                    return data_start, candidate_end

        # Bounded fallback search for endstream
        limit = min(n, data_start + MAX_ENDSTREAM_SEARCH_BYTES)
        search_pos = data_start
        while search_pos < limit:
            es = data.find(b"endstream", search_pos, limit)
            if es == -1:
                break
            if es == data_start or data[es - 1] in _PDF_WS:
                return data_start, es
            search_pos = es + 9
        return None

    def resolve(self, val: Any, depth: int = 0) -> Any:
        if depth > MAX_REF_DEPTH:
            return None
        if isinstance(val, _PdfRef):
            obj = self.get_object(val.obj_num, depth + 1)
            return obj
        return val

    def get_object(self, obj_num: int, depth: int = 0) -> Any:
        if depth > MAX_REF_DEPTH:
            return None
        if obj_num in self.parsed_cache:
            return self.parsed_cache[obj_num]
        if obj_num in self.embedded_objects:
            val = self.embedded_objects[obj_num]
            self.parsed_cache[obj_num] = val
            return val
        offset = self.objects.get(obj_num)
        if offset is None:
            return None
        tok = _PdfTokenizer(self.data, offset)
        first = tok.next_token()
        val = _parse_pdf_value(tok, first, depth)
        if isinstance(val, dict):
            stream_info = self._find_stream_after(tok.pos, val)
            if stream_info is not None:
                s_start, s_end = stream_info
                val = _PdfStream(dictionary=val, raw_bytes=self.data[s_start:s_end])
        self.parsed_cache[obj_num] = val
        return val

    def load_object_streams(self) -> None:
        """Decode /Type /ObjStm streams so PDF 1.5+ compressed objects resolve."""
        for obj_num in list(self.objects.keys()):
            obj = self.get_object(obj_num)
            if not isinstance(obj, _PdfStream):
                continue
            if obj.dictionary.get(b"Type") != b"ObjStm":
                continue
            decoded = self.decompress_stream(obj)
            if decoded is None:
                continue
            n_count = self.resolve(obj.dictionary.get(b"N"))
            first_offset = self.resolve(obj.dictionary.get(b"First"))
            if not isinstance(n_count, int) or not isinstance(first_offset, int):
                continue
            if first_offset < 0 or first_offset > len(decoded):
                continue
            header_tok = _PdfTokenizer(decoded[:first_offset], 0)
            entries: list[tuple[int, int]] = []
            for _ in range(n_count):
                t_num = header_tok.next_token()
                t_off = header_tok.next_token()
                if t_num is None or t_off is None:
                    break
                if t_num[0] == "num" and isinstance(t_num[1], int) and t_off[0] == "num" and isinstance(t_off[1], int):
                    entries.append((t_num[1], t_off[1]))
            for emb_num, rel_off in entries:
                abs_off = first_offset + rel_off
                if abs_off < 0 or abs_off >= len(decoded):
                    continue
                etok = _PdfTokenizer(decoded, abs_off)
                eval_obj = _parse_pdf_value(etok, None, 0)
                if eval_obj is not None:
                    self.embedded_objects[emb_num] = eval_obj

    def decompress_stream(self, stream: _PdfStream) -> bytes | None:
        d = stream.dictionary
        if self._is_skipped_binary_stream(d):
            return None

        raw = stream.raw_bytes
        if raw.endswith(b"\r\n"):
            raw = raw[:-2]
        elif raw.endswith((b"\n", b"\r")):
            raw = raw[:-1]

        filt = self.resolve(d.get(b"Filter"))
        if filt is None:
            if len(raw) > MAX_STREAM_DECOMPRESS_BYTES:
                self.warnings.append("Skipped oversized uncompressed stream.")
                return None
            return raw

        filters: list[bytes]
        if isinstance(filt, bytes):
            filters = [filt]
        elif isinstance(filt, list):
            filters = [f for f in filt if isinstance(f, bytes)]
        else:
            return None

        if any(f not in SUPPORTED_FILTERS for f in filters):
            self.warnings.append(f"Skipped stream with unsupported filter: {filters!r}")
            return None

        cur = raw
        for _ in filters:
            remaining = MAX_TOTAL_DECOMPRESS_BYTES - self.total_decompressed
            cap = min(MAX_STREAM_DECOMPRESS_BYTES, remaining)
            if cap <= 0:
                self.warnings.append("Reached cumulative PDF decompression limit.")
                return None
            try:
                decompressor = zlib.decompressobj()
                out = decompressor.decompress(cur, cap)
                if decompressor.unconsumed_tail:
                    self.warnings.append("Skipped stream exceeding decompression size cap.")
                    return None
                tail = decompressor.flush()
                if len(out) + len(tail) > cap:
                    self.warnings.append("Skipped stream exceeding decompression size cap.")
                    return None
                cur = out + tail
            except zlib.error:
                self.warnings.append("Skipped corrupt FlateDecode stream.")
                return None
            self.total_decompressed += len(cur)

        decode_parms = self.resolve(d.get(b"DecodeParms"))
        if isinstance(decode_parms, list) and decode_parms:
            decode_parms = self.resolve(decode_parms[0])
        if isinstance(decode_parms, dict):
            predictor = self.resolve(decode_parms.get(b"Predictor"))
            columns = self.resolve(decode_parms.get(b"Columns"))
            if isinstance(predictor, int) and 10 <= predictor <= 15 and isinstance(columns, int):
                cur = _apply_png_predictor(cur, columns)

        return cur

    def _build_font_decoder(self, font_obj: Any) -> _FontDecoder:
        if isinstance(font_obj, _PdfRef):
            if font_obj.obj_num in self.font_cache:
                return self.font_cache[font_obj.obj_num]
            resolved = self.resolve(font_obj)
        else:
            resolved = font_obj

        if not isinstance(resolved, dict):
            return _FontDecoder()

        cmap: dict[bytes, str] = {}
        code_lengths: list[int] = []
        to_uni = self.resolve(resolved.get(b"ToUnicode"))
        if isinstance(to_uni, _PdfStream):
            cmap_bytes = self.decompress_stream(to_uni)
            if cmap_bytes:
                cmap, code_lengths = _parse_tounicode_cmap(cmap_bytes)

        byte_map: dict[int, str] = {}
        enc = self.resolve(resolved.get(b"Encoding"))
        if isinstance(enc, dict):
            diffs = self.resolve(enc.get(b"Differences"))
            if isinstance(diffs, list):
                code = 0
                for item in diffs:
                    if isinstance(item, int) and not isinstance(item, bool):
                        code = item
                    elif isinstance(item, bytes):
                        ch = _glyph_to_char(item)
                        if ch is not None:
                            byte_map[code] = ch
                        code += 1

        widths: dict[int, float] = {}
        default_width = 0.0
        is_cid = False

        subtype = self.resolve(resolved.get(b"Subtype"))
        if subtype == b"Type0":
            is_cid = True
            default_width = 1000.0
            descendants = self.resolve(resolved.get(b"DescendantFonts"))
            if isinstance(descendants, list) and descendants:
                desc = self.resolve(descendants[0])
                if isinstance(desc, dict):
                    dw = self.resolve(desc.get(b"DW"))
                    if isinstance(dw, (int, float)) and not isinstance(dw, bool):
                        default_width = float(dw)
                    w_arr = self.resolve(desc.get(b"W"))
                    if isinstance(w_arr, list):
                        idx = 0
                        while idx < len(w_arr):
                            c_start = self.resolve(w_arr[idx])
                            if not isinstance(c_start, int) or isinstance(c_start, bool) or idx + 1 >= len(w_arr):
                                idx += 1
                                continue
                            nxt = self.resolve(w_arr[idx + 1])
                            if isinstance(nxt, list):
                                for offset, wval in enumerate(nxt):
                                    rw = self.resolve(wval)
                                    if isinstance(rw, (int, float)) and not isinstance(rw, bool):
                                        widths[c_start + offset] = float(rw)
                                idx += 2
                            elif isinstance(nxt, int) and not isinstance(nxt, bool) and idx + 2 < len(w_arr):
                                wval = self.resolve(w_arr[idx + 2])
                                if isinstance(wval, (int, float)) and not isinstance(wval, bool):
                                    span = min(nxt - c_start + 1, MAX_BFRANGE_SPAN)
                                    for offset in range(max(0, span)):
                                        widths[c_start + offset] = float(wval)
                                idx += 3
                            else:
                                idx += 1
        else:
            first_char = self.resolve(resolved.get(b"FirstChar"))
            w_list = self.resolve(resolved.get(b"Widths"))
            if isinstance(first_char, int) and not isinstance(first_char, bool) and isinstance(w_list, list):
                for offset, wval in enumerate(w_list):
                    rw = self.resolve(wval)
                    if isinstance(rw, (int, float)) and not isinstance(rw, bool):
                        widths[first_char + offset] = float(rw)
            fd = self.resolve(resolved.get(b"FontDescriptor"))
            if isinstance(fd, dict):
                mw = self.resolve(fd.get(b"MissingWidth"))
                if isinstance(mw, (int, float)) and not isinstance(mw, bool):
                    default_width = float(mw)

        decoder = _FontDecoder(
            cmap=cmap,
            code_lengths=code_lengths,
            byte_map=byte_map,
            widths=widths,
            default_width=default_width,
            is_cid=is_cid,
        )
        if isinstance(font_obj, _PdfRef):
            self.font_cache[font_obj.obj_num] = decoder
        return decoder

    def _resolve_pages(self) -> list[tuple[list[_PdfStream], dict[bytes, _FontDecoder]]]:
        root_ref: Any = None
        for td in reversed(self.trailer_dicts):
            if b"Root" in td:
                root_ref = td[b"Root"]
                break
        catalog = self.resolve(root_ref)
        if not isinstance(catalog, dict):
            return []
        pages_node = self.resolve(catalog.get(b"Pages"))
        if not isinstance(pages_node, dict):
            return []

        pages: list[tuple[list[_PdfStream], dict[bytes, _FontDecoder]]] = []
        visited: set[int] = set()

        def walk(node_ref_or_dict: Any, inherited_fonts: dict[bytes, Any], depth: int) -> None:
            if depth > MAX_REF_DEPTH:
                return
            if isinstance(node_ref_or_dict, _PdfRef):
                if node_ref_or_dict.obj_num in visited:
                    return
                visited.add(node_ref_or_dict.obj_num)
                node = self.resolve(node_ref_or_dict)
            else:
                node = node_ref_or_dict
            if not isinstance(node, dict):
                return

            fonts = dict(inherited_fonts)
            res = self.resolve(node.get(b"Resources"))
            if isinstance(res, dict):
                font_dict = self.resolve(res.get(b"Font"))
                if isinstance(font_dict, dict):
                    for fname, fval in font_dict.items():
                        fonts[fname] = fval

            ntype = node.get(b"Type")
            kids = self.resolve(node.get(b"Kids"))
            if ntype == b"Pages" or isinstance(kids, list):
                if isinstance(kids, list):
                    for kid in kids:
                        walk(kid, fonts, depth + 1)
            elif ntype == b"Page" or b"Contents" in node:
                contents_obj = self.resolve(node.get(b"Contents"))
                streams: list[_PdfStream] = []
                if isinstance(contents_obj, _PdfStream):
                    streams.append(contents_obj)
                elif isinstance(contents_obj, list):
                    for citem in contents_obj:
                        cresolved = self.resolve(citem)
                        if isinstance(cresolved, _PdfStream):
                            streams.append(cresolved)
                font_decoders = {fname: self._build_font_decoder(fval) for fname, fval in fonts.items()}
                if streams:
                    pages.append((streams, font_decoders))

        walk(catalog.get(b"Pages"), {}, 0)
        return pages

    def extract_text(self) -> tuple[str, list[str]]:
        if self._is_encrypted():
            raise ConversionError("Encrypted PDFs are not supported.")

        self.load_object_streams()
        pages = self._resolve_pages()

        page_texts: list[str] = []
        if pages:
            for streams, font_decoders in pages:
                chunks: list[bytes] = []
                for st in streams:
                    dec = self.decompress_stream(st)
                    if dec:
                        chunks.append(dec)
                if chunks:
                    text = _extract_text_from_content_stream(b"\n".join(chunks), font_decoders)
                    if text.strip():
                        page_texts.append(text.strip())
        else:
            self.warnings.append("PDF page tree resolution failed; falling back to sequential stream scan (reading order may be inaccurate).")
            for d, s_start, s_end in self.stream_records:
                if d.get(b"Type") in (b"ObjStm", b"XRef"):
                    continue
                dec = self.decompress_stream(_PdfStream(dictionary=d, raw_bytes=self.data[s_start:s_end]))
                if not dec or b"BT" not in dec:
                    continue
                text = _extract_text_from_content_stream(dec, {})
                if text.strip():
                    page_texts.append(text.strip())

        if len(page_texts) >= 3:
            page_texts = _strip_repeated_headers_footers(page_texts)

        return "\n\n".join(page_texts), self.warnings


_IDENTITY_MAT: tuple[float, float, float, float, float, float] = (1.0, 0.0, 0.0, 1.0, 0.0, 0.0)


def _mat_mul(
    m1: tuple[float, float, float, float, float, float],
    m2: tuple[float, float, float, float, float, float],
) -> tuple[float, float, float, float, float, float]:
    """Multiply two 2D affine PDF matrices using row-vector convention: [x',y',1] = [x,y,1]*m1*m2."""
    a1, b1, c1, d1, e1, f1 = m1
    a2, b2, c2, d2, e2, f2 = m2
    return (
        a1 * a2 + b1 * c2,
        a1 * b2 + b1 * d2,
        c1 * a2 + d1 * c2,
        c1 * b2 + d1 * d2,
        e1 * a2 + f1 * c2 + e2,
        e1 * b2 + f1 * d2 + f2,
    )


@dataclass
class _TextSpan:
    x0: float
    x1: float
    y: float
    font_size: float
    text: str
    order: int


def _strip_repeated_headers_footers(page_texts: list[str]) -> list[str]:
    """Remove identical running headers or footers repeated across most pages."""
    threshold = max(3, len(page_texts) // 2)
    split_pages: list[list[str]] = [pt.split("\n") for pt in page_texts]

    first_counts: dict[str, int] = {}
    last_counts: dict[str, int] = {}
    for lines in split_pages:
        non_empty = [ln.strip() for ln in lines if ln.strip()]
        if not non_empty:
            continue
        first = non_empty[0]
        last = non_empty[-1]
        if len(first) >= 10:
            first_counts[first] = first_counts.get(first, 0) + 1
        if len(last) >= 10 and last != first:
            last_counts[last] = last_counts.get(last, 0) + 1

    repeated_headers = {k for k, v in first_counts.items() if v >= threshold}
    repeated_footers = {k for k, v in last_counts.items() if v >= threshold}

    if not repeated_headers and not repeated_footers:
        return page_texts

    cleaned_pages: list[str] = []
    for lines in split_pages:
        work = list(lines)
        if repeated_headers:
            for i, ln in enumerate(work):
                if ln.strip():
                    if ln.strip() in repeated_headers:
                        work[i] = ""
                    break
        if repeated_footers:
            for i in range(len(work) - 1, -1, -1):
                if work[i].strip():
                    if work[i].strip() in repeated_footers:
                        work[i] = ""
                    break
        joined = "\n".join(work).strip()
        cleaned_pages.append(joined)
    return cleaned_pages


def _format_markdown_table(rows: list[list[str]]) -> str:
    width = max(len(r) for r in rows)
    escaped_rows = [
        [c.replace("|", "\\|").strip() for c in r] + [""] * (width - len(r))
        for r in rows
    ]
    out = ["| " + " | ".join(escaped_rows[0]) + " |"]
    out.append("| " + " | ".join(["---"] * width) + " |")
    for row in escaped_rows[1:]:
        out.append("| " + " | ".join(row) + " |")
    return "\n".join(out)


def _reconstruct_page_text(spans: list[_TextSpan]) -> str:
    """Group positioned text spans into lines, paragraphs, bullets, and Markdown tables."""
    filtered = [s for s in spans if s.text.strip()]
    if not filtered:
        return ""

    filtered.sort(key=lambda s: (-s.y, s.order))

    # 1. Group spans into visual lines by Y proximity
    lines: list[tuple[float, float, list[_TextSpan]]] = []
    for sp in filtered:
        if lines:
            line_y, line_fs, line_spans = lines[-1]
            tol = max(1.5, SAME_LINE_Y_FACTOR * min(line_fs, sp.font_size))
            if abs(sp.y - line_y) <= tol:
                line_spans.append(sp)
                continue
        lines.append((sp.y, sp.font_size, [sp]))

    # 2. Join adjacent spans into text or table cells per line
    parsed_lines: list[tuple[float, float, list[str], bool]] = []  # (y, fs, cells, is_bullet)
    for line_y, line_fs, line_spans in lines:
        line_spans.sort(key=lambda s: (s.x0, s.order))
        cells: list[str] = []
        prev: _TextSpan | None = None
        for curr in line_spans:
            if prev is None:
                cells.append(curr.text)
                prev = curr
                continue
            gap = curr.x0 - prev.x1
            prev_w = max(prev.x1 - prev.x0, 1.0)
            if curr.text == prev.text and gap < -0.5 * prev_w:
                # Duplicate overlapping bold-simulation glyph
                continue
            fs = max(min(prev.font_size, curr.font_size), 4.0)
            if gap >= COLUMN_GAP_FACTOR * fs:
                cells.append(curr.text)
            elif gap >= WORD_GAP_FACTOR * fs:
                last_cell = cells[-1]
                if not last_cell.endswith((" ", "\t")) and not curr.text.startswith((" ", "\t")):
                    cells[-1] = last_cell + " " + curr.text
                else:
                    cells[-1] = last_cell + curr.text
            else:
                last_cell = cells[-1]
                if last_cell.endswith(" ") and curr.text.startswith(" "):
                    cells[-1] = last_cell + curr.text.lstrip(" ")
                else:
                    cells[-1] = last_cell + curr.text
            prev = curr

        cleaned_cells = [c.strip() for c in cells if c.strip()]
        if not cleaned_cells:
            continue

        is_bullet = False
        if len(cleaned_cells) >= 2 and cleaned_cells[0] in BULLET_GLYPHS:
            body = " ".join(cleaned_cells[1:])
            cleaned_cells = [f"- {body}"]
            is_bullet = True
        elif len(cleaned_cells) == 1:
            txt = cleaned_cells[0]
            if txt and txt[0] in BULLET_GLYPHS:
                rest = txt[1:].strip()
                if rest:
                    cleaned_cells = [f"- {rest}"]
                    is_bullet = True

        parsed_lines.append((line_y, line_fs, cleaned_cells, is_bullet))

    if not parsed_lines:
        return ""

    # 3. Assemble paragraphs and Markdown tables
    output_parts: list[str] = []
    table_buf: list[list[str]] = []
    table_last_y: float | None = None
    table_last_fs: float = 12.0
    last_text_y: float | None = None
    last_text_fs: float = 12.0
    in_table_just_flushed = False

    def flush_table() -> None:
        nonlocal table_buf, table_last_y, last_text_y, last_text_fs, in_table_just_flushed
        if not table_buf:
            return
        if len(table_buf) >= 2:
            table_md = _format_markdown_table(table_buf)
            if output_parts:
                output_parts.append("\n\n" + table_md)
            else:
                output_parts.append(table_md)
            in_table_just_flushed = True
        else:
            single = " ".join(table_buf[0])
            if output_parts:
                ref_fs = max(min(last_text_fs, table_last_fs), 4.0)
                dy = (last_text_y - table_last_y) if (last_text_y is not None and table_last_y is not None) else 0.0
                sep = "\n\n" if (in_table_just_flushed or dy > PARAGRAPH_GAP_FACTOR * ref_fs or dy < -0.5 * ref_fs) else "\n"
                output_parts.append(sep + single)
            else:
                output_parts.append(single)
            in_table_just_flushed = False
        last_text_y = table_last_y
        last_text_fs = table_last_fs
        table_buf = []
        table_last_y = None

    for line_y, line_fs, cells, _is_bullet in parsed_lines:
        if len(cells) >= 2:
            if table_buf and table_last_y is not None:
                ref_fs = max(min(table_last_fs, line_fs), 4.0)
                dy = table_last_y - line_y
                if dy > PARAGRAPH_GAP_FACTOR * ref_fs or dy < -0.5 * ref_fs:
                    flush_table()
            table_buf.append(cells)
            table_last_y = line_y
            table_last_fs = line_fs
        else:
            flush_table()
            line_text = cells[0]
            if not output_parts:
                output_parts.append(line_text)
            else:
                ref_fs = max(min(last_text_fs, line_fs), 4.0)
                dy = (last_text_y - line_y) if last_text_y is not None else 0.0
                if in_table_just_flushed or dy > PARAGRAPH_GAP_FACTOR * ref_fs or dy < -0.5 * ref_fs:
                    output_parts.append("\n\n" + line_text)
                else:
                    output_parts.append("\n" + line_text)
            last_text_y = line_y
            last_text_fs = line_fs
            in_table_just_flushed = False

    flush_table()
    return "".join(output_parts)


def _extract_text_from_content_stream(content: bytes, fonts: dict[bytes, _FontDecoder]) -> str:
    """Interpret PDF text operators and reconstruct layout from positioned spans."""
    tok = _PdfTokenizer(content, 0)
    default_decoder = _FontDecoder()
    active_decoder = default_decoder

    ctm = _IDENTITY_MAT
    ctm_stack: list[tuple[float, float, float, float, float, float]] = []
    tm = _IDENTITY_MAT
    lm = _IDENTITY_MAT

    font_size = 12.0
    leading = 0.0
    char_spacing = 0.0
    word_spacing = 0.0
    horiz_scale = 100.0
    in_text = False

    operands: list[Any] = []
    spans: list[_TextSpan] = []
    order = 0

    def emit_raw(raw: bytes) -> None:
        nonlocal tm, order
        if not raw:
            return
        text = active_decoder.decode(raw)
        if not text:
            return
        trm = _mat_mul(tm, ctm)
        x0, y = trm[4], trm[5]
        y_scale = math.hypot(trm[2], trm[3]) or 1.0
        x_scale = math.hypot(trm[0], trm[1]) or 1.0
        abs_fs = abs(font_size) or 12.0
        eff_fs = abs_fs * y_scale
        adv = active_decoder.estimate_advance(raw, text, abs_fs, char_spacing, word_spacing, horiz_scale)
        spans.append(_TextSpan(x0=x0, x1=x0 + adv * x_scale, y=y, font_size=eff_fs, text=text, order=order))
        order += 1
        tm = _mat_mul((1.0, 0.0, 0.0, 1.0, adv, 0.0), tm)

    def emit_tj_array(arr: list[Any]) -> None:
        nonlocal tm, order
        abs_fs = abs(font_size) or 12.0
        scale = horiz_scale / 100.0
        buf_parts: list[str] = []
        buf_x0: float | None = None
        buf_x1 = 0.0
        buf_y = 0.0
        buf_fs = abs_fs

        def flush_buf() -> None:
            nonlocal buf_parts, buf_x0, order
            if buf_parts and buf_x0 is not None:
                merged = "".join(buf_parts)
                if merged:
                    spans.append(_TextSpan(x0=buf_x0, x1=buf_x1, y=buf_y, font_size=buf_fs, text=merged, order=order))
                    order += 1
            buf_parts = []
            buf_x0 = None

        for item in arr:
            if isinstance(item, bytes):
                text = active_decoder.decode(item)
                trm = _mat_mul(tm, ctm)
                x0, y = trm[4], trm[5]
                y_scale = math.hypot(trm[2], trm[3]) or 1.0
                x_scale = math.hypot(trm[0], trm[1]) or 1.0
                eff_fs = abs_fs * y_scale
                adv = active_decoder.estimate_advance(item, text, abs_fs, char_spacing, word_spacing, horiz_scale)
                if text:
                    if buf_x0 is None:
                        buf_x0 = x0
                        buf_y = y
                        buf_fs = eff_fs
                    buf_parts.append(text)
                    buf_x1 = x0 + adv * x_scale
                tm = _mat_mul((1.0, 0.0, 0.0, 1.0, adv, 0.0), tm)
            elif isinstance(item, (int, float)) and not isinstance(item, bool):
                dj = float(item)
                dx = -dj / 1000.0 * abs_fs * scale
                if dj <= TJ_COLUMN_SHIFT_THRESHOLD:
                    flush_buf()
                elif dj < TJ_SPACE_THRESHOLD and buf_parts and not buf_parts[-1].endswith((" ", "\t")):
                    buf_parts.append(" ")
                    trm = _mat_mul(tm, ctm)
                    x_scale = math.hypot(trm[0], trm[1]) or 1.0
                    buf_x1 = max(buf_x1, trm[4] + dx * x_scale)
                tm = _mat_mul((1.0, 0.0, 0.0, 1.0, dx, 0.0), tm)

        flush_buf()

    while True:
        t = tok.next_token()
        if t is None:
            break
        kind, val = t
        if kind == "lbracket":
            arr = _parse_pdf_array(tok, 1)
            operands.append(arr)
            continue
        if kind == "ldict":
            # Inline dict/image properties; skip safely
            _parse_pdf_dict(tok, 1)
            continue
        if kind in ("num", "str", "hex", "name", "bool", "null"):
            operands.append(val)
            continue
        if kind != "op":
            continue

        op: bytes = val
        if op == b"q":
            if len(ctm_stack) < 64:
                ctm_stack.append(ctm)
        elif op == b"Q":
            if ctm_stack:
                ctm = ctm_stack.pop()
        elif op == b"cm" and len(operands) >= 6:
            nums = operands[-6:]
            if all(isinstance(v, (int, float)) and not isinstance(v, bool) for v in nums):
                cm_mat = tuple(float(v) for v in nums)
                ctm = _mat_mul(cm_mat, ctm)  # type: ignore[arg-type]
        elif op == b"BT":
            in_text = True
            tm = _IDENTITY_MAT
            lm = _IDENTITY_MAT
        elif op == b"ET":
            in_text = False
        elif op == b"Tf" and len(operands) >= 2:
            fname, fsz = operands[-2], operands[-1]
            if isinstance(fname, bytes):
                active_decoder = fonts.get(fname, default_decoder)
            if isinstance(fsz, (int, float)) and not isinstance(fsz, bool):
                font_size = float(fsz)
        elif op == b"TL" and operands:
            if isinstance(operands[-1], (int, float)) and not isinstance(operands[-1], bool):
                leading = float(operands[-1])
        elif op == b"Tc" and operands:
            if isinstance(operands[-1], (int, float)) and not isinstance(operands[-1], bool):
                char_spacing = float(operands[-1])
        elif op == b"Tw" and operands:
            if isinstance(operands[-1], (int, float)) and not isinstance(operands[-1], bool):
                word_spacing = float(operands[-1])
        elif op == b"Tz" and operands:
            if isinstance(operands[-1], (int, float)) and not isinstance(operands[-1], bool):
                horiz_scale = float(operands[-1])
        elif op == b"Td" and len(operands) >= 2 and in_text:
            tx, ty = operands[-2], operands[-1]
            if isinstance(tx, (int, float)) and isinstance(ty, (int, float)):
                lm = _mat_mul((1.0, 0.0, 0.0, 1.0, float(tx), float(ty)), lm)
                tm = lm
        elif op == b"TD" and len(operands) >= 2 and in_text:
            tx, ty = operands[-2], operands[-1]
            if isinstance(tx, (int, float)) and isinstance(ty, (int, float)):
                leading = -float(ty)
                lm = _mat_mul((1.0, 0.0, 0.0, 1.0, float(tx), float(ty)), lm)
                tm = lm
        elif op == b"Tm" and len(operands) >= 6 and in_text:
            nums = operands[-6:]
            if all(isinstance(v, (int, float)) and not isinstance(v, bool) for v in nums):
                new_mat = tuple(float(v) for v in nums)
                tm = new_mat  # type: ignore[assignment]
                lm = new_mat  # type: ignore[assignment]
        elif op == b"T*" and in_text:
            lm = _mat_mul((1.0, 0.0, 0.0, 1.0, 0.0, -leading), lm)
            tm = lm
        elif op == b"Tj" and operands and in_text:
            if isinstance(operands[-1], bytes):
                emit_raw(operands[-1])
        elif op == b"TJ" and operands and in_text:
            if isinstance(operands[-1], list):
                emit_tj_array(operands[-1])
        elif op == b"'" and operands and in_text:
            lm = _mat_mul((1.0, 0.0, 0.0, 1.0, 0.0, -leading), lm)
            tm = lm
            if isinstance(operands[-1], bytes):
                emit_raw(operands[-1])
        elif op == b'"' and len(operands) >= 3 and in_text:
            aw, ac, raw = operands[-3], operands[-2], operands[-1]
            if isinstance(aw, (int, float)) and not isinstance(aw, bool):
                word_spacing = float(aw)
            if isinstance(ac, (int, float)) and not isinstance(ac, bool):
                char_spacing = float(ac)
            lm = _mat_mul((1.0, 0.0, 0.0, 1.0, 0.0, -leading), lm)
            tm = lm
            if isinstance(raw, bytes):
                emit_raw(raw)

        operands.clear()

    return _reconstruct_page_text(spans)


def extract_pdf(path: Path) -> tuple[str, list[str]]:
    """Extract Markdown text from a text-based PDF file."""
    try:
        data = path.read_bytes()
    except OSError as exc:
        raise ConversionError(f"Could not read PDF: {exc}") from exc

    if b"%PDF-" not in data[:1024]:
        raise ConversionError("Invalid PDF header (missing %PDF-).")

    reader = _PdfReader(data)
    return reader.extract_text()


# ---------------------------------------------------------------------------
# Conversion Orchestration, CLI & GUI Fallback
# ---------------------------------------------------------------------------


def convert_file(source: Path, overwrite: bool = False) -> ConversionResult:
    start = time.perf_counter()
    res = ConversionResult(source=source)

    if not source.exists() or not source.is_file():
        res.error = "File not found."
        res.elapsed = time.perf_counter() - start
        return res

    ext = source.suffix.lower()
    if ext not in SUPPORTED_EXTENSIONS:
        res.error = f"Unsupported file extension: {ext or '(none)'}"
        res.elapsed = time.perf_counter() - start
        return res

    try:
        if ext == ".docx":
            raw_md, warnings = extract_docx(source)
        else:
            raw_md, warnings = extract_pdf(source)
        res.warnings.extend(warnings)

        md = normalize_markdown(raw_md)
        if not md:
            raise ConversionError("No meaningful text could be extracted.")

        out_path = resolve_output_path(source, overwrite)
        atomic_write_utf8(out_path, md)
        res.output = out_path
        res.chars = len(md)
        res.ok = True
    except ConversionError as exc:
        res.error = str(exc)
    except Exception as exc:
        res.error = f"Unexpected error: {exc}"

    res.elapsed = time.perf_counter() - start
    return res


def _run_gui_fallback(overwrite: bool = False) -> int:
    try:
        import tkinter as tk
        from tkinter import filedialog, messagebox
    except ImportError:
        print("Usage: python to_md_saf.py [--overwrite] [--verbose] <file1> [file2 ...]")
        return 1

    root = tk.Tk()
    root.withdraw()
    try:
        selected = filedialog.askopenfilenames(
            title="Select DOCX or PDF files to convert to Markdown",
            filetypes=[("Supported documents", "*.docx *.pdf"), ("All files", "*.*")],
        )
        if not selected:
            return 0

        start = time.perf_counter()
        succeeded = 0
        warn_count = 0
        failed = 0
        for item in selected:
            result = convert_file(Path(item), overwrite=overwrite)
            if result.ok:
                succeeded += 1
                warn_count += len(result.warnings)
            else:
                failed += 1
        elapsed = time.perf_counter() - start

        messagebox.showinfo(
            "to_md_saf Summary",
            f"Succeeded: {succeeded}\nWarnings: {warn_count}\nFailed: {failed}\nElapsed: {elapsed:.2f}s",
        )
        return 0 if failed == 0 else 1
    finally:
        root.destroy()


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Convert .docx and text-based .pdf documents to compact UTF-8 Markdown."
    )
    parser.add_argument("files", nargs="*", help="Input .docx or .pdf file paths.")
    parser.add_argument("--overwrite", action="store_true", help="Overwrite existing .md files.")
    parser.add_argument("--verbose", action="store_true", help="Print detailed warnings and diagnostics.")
    args = parser.parse_args(argv)

    if not args.files:
        return _run_gui_fallback(overwrite=args.overwrite)

    any_failed = False
    for raw_path in args.files:
        result = convert_file(Path(raw_path), overwrite=args.overwrite)
        if result.ok and result.output is not None:
            status = f"OK   {result.source.name} -> {result.output.name} ({result.chars} chars, {result.elapsed:.3f}s)"
            if result.warnings:
                status += f" [{len(result.warnings)} warning(s)]"
            print(status)
            if args.verbose:
                for w in result.warnings:
                    print(f"  WARN: {w}")
        else:
            any_failed = True
            print(f"FAIL {result.source.name}: {result.error} ({result.elapsed:.3f}s)", file=sys.stderr)
            if args.verbose:
                for w in result.warnings:
                    print(f"  WARN: {w}", file=sys.stderr)

    return 1 if any_failed else 0


if __name__ == "__main__":
    raise SystemExit(main())
