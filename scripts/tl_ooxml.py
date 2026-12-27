"""TemplateLine core: read PPTX packages with the Python standard library.

This module deliberately does not import python-pptx.  It answers questions
from the OOXML parts themselves: which master/layout owns a slide, what theme
is attached, which placeholders exist, where geometry comes from, what text and
notes are stored, and whether pictures are distorted.  Adaptation and render
checks live in ``templateline.py``.
"""
from __future__ import annotations

from collections import Counter
from dataclasses import dataclass
import hashlib
import io
import os
from pathlib import Path
import posixpath
import re
import unicodedata
from urllib.parse import unquote
import xml.etree.ElementTree as ET
import zipfile

TOOL_NAME = "TemplateLine"
TOOL_VERSION = "1.0.0"

NS = {
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "p": "http://schemas.openxmlformats.org/presentationml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
    "ct": "http://schemas.openxmlformats.org/package/2006/content-types",
}

REL_OFFICE_DOCUMENT = "/officeDocument"
REL_SLIDE = "/slide"
REL_SLIDE_LAYOUT = "/slideLayout"
REL_SLIDE_MASTER = "/slideMaster"
REL_THEME = "/theme"
REL_NOTES_SLIDE = "/notesSlide"
REL_NOTES_MASTER = "/notesMaster"

ROLE_PLACEHOLDER_TYPES = {
    "title": ("TITLE", "CENTER_TITLE"),
    "subtitle": ("SUBTITLE",),
    "body": ("BODY", "OBJECT"),
    "image": ("PICTURE", "OBJECT", "BODY"),
    "caption": ("CAPTION", "BODY"),
    "footer": ("FOOTER",),
    "page_number": ("SLIDE_NUMBER",),
    "date": ("DATE",),
    "header": ("HEADER",),
    "textbox": (),
}

TYPE_ALIASES = {
    "TITLE": {"TITLE"},
    "CENTER_TITLE": {"CENTER_TITLE", "CTRTITLE", "CTR_TITLE"},
    "SUBTITLE": {"SUBTITLE", "SUB_TITLE"},
    "BODY": {"BODY"},
    "OBJECT": {"OBJECT", "OBJ"},
    "PICTURE": {"PICTURE", "PIC"},
    "CHART": {"CHART"},
    "TABLE": {"TABLE", "TBL"},
    "SLIDE_NUMBER": {"SLIDE_NUMBER", "SLDNUM"},
    "FOOTER": {"FOOTER", "FTR"},
    "DATE": {"DATE", "DT"},
    "HEADER": {"HEADER", "HDR"},
    "MEDIA_CLIP": {"MEDIA_CLIP", "MEDIA"},
}

_XML_FORBIDDEN = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


class AuditError(Exception):
    """A package could not be read as an OOXML presentation."""


def qn(prefix: str, local: str) -> str:
    return "{%s}%s" % (NS[prefix], local)


def local_name(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def find(parent, path: str):
    return parent.find(path, NS)


def findall(parent, path: str):
    return parent.findall(path, NS)


def child(parent, tag: str):
    if parent is None:
        return None
    return parent.find(qn("a", tag) if ":" not in tag else qn(*tag.split(":", 1)))


def children(parent, tag: str | None = None):
    if parent is None:
        return []
    if tag is None:
        return list(parent)
    return [x for x in parent if local_name(x.tag) == tag]


def sha256_bytes(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def sha256_file(path: str | os.PathLike) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def canonical_xml_bytes(data: bytes) -> bytes:
    """Canonical XML used for semantic equality of OOXML parts."""
    return ET.canonicalize(xml_data=data, strip_text=True).encode("utf-8")


def fingerprint_part(pkg: "Package", part: str | None) -> str | None:
    if not part:
        return None
    try:
        return sha256_bytes(canonical_xml_bytes(pkg.read(part)))
    except Exception:
        return None


def _clean_text(value: str | None) -> str:
    if value is None:
        return ""
    return _XML_FORBIDDEN.sub("", value)


def _rels_name(part: str) -> str:
    if not part:
        return "_rels/.rels"
    directory, name = posixpath.split(part)
    return posixpath.join(directory, "_rels", name + ".rels")


def _resolve_target(part: str, target: str) -> str:
    target = unquote(target.split("#", 1)[0]).replace("\\", "/")
    if target.startswith("/"):
        return posixpath.normpath(target.lstrip("/"))
    base = posixpath.dirname(part) if part else ""
    return posixpath.normpath(posixpath.join(base, target))


@dataclass
class Relationship:
    rid: str
    type: str
    target: str
    target_mode: str
    resolved: str | None


class Package:
    """Read-only view of a ZIP-based OOXML presentation."""

    def __init__(self, path: str | os.PathLike):
        self.path = str(path)
        self.size_bytes = os.path.getsize(self.path)
        self.sha256 = sha256_file(self.path)
        self.errors: list[dict] = []
        try:
            self.zip = zipfile.ZipFile(self.path, "r")
        except Exception as exc:
            raise AuditError("not a readable PPTX/ZIP package: %s" % exc) from exc
        bad = self.zip.testzip()
        if bad:
            raise AuditError("corrupt ZIP member: %s" % bad)
        self.names = set(self.zip.namelist())
        self._xml_cache: dict[str, ET.Element] = {}
        self._bytes_cache: dict[str, bytes] = {}
        self._rels_cache: dict[str, list[Relationship]] = {}
        self.content_types = self._parse_content_types()
        self.root_rels = self.rels("")
        root = [r for r in self.root_rels if r.type.endswith(REL_OFFICE_DOCUMENT)]
        if not root:
            raise AuditError("missing officeDocument relationship in _rels/.rels")
        self.presentation_path = root[0].resolved
        if not self.presentation_path or self.presentation_path not in self.names:
            raise AuditError("presentation part is missing: %s" % self.presentation_path)
        self.presentation = self.xml(self.presentation_path)

    def _parse_content_types(self) -> dict[str, str]:
        if "[Content_Types].xml" not in self.names:
            return {}
        try:
            root = ET.fromstring(self.zip.read("[Content_Types].xml"))
        except Exception:
            return {}
        result: dict[str, str] = {}
        for el in root:
            if local_name(el.tag) == "Override":
                result[el.attrib.get("PartName", "").lstrip("/")] = el.attrib.get("ContentType", "")
        return result

    def read(self, part: str) -> bytes:
        if part not in self._bytes_cache:
            if part not in self.names:
                raise KeyError("ZIP member not found: %s" % part)
            self._bytes_cache[part] = self.zip.read(part)
        return self._bytes_cache[part]

    def xml(self, part: str) -> ET.Element:
        if part not in self._xml_cache:
            self._xml_cache[part] = ET.fromstring(self.read(part))
        return self._xml_cache[part]

    def rels(self, part: str) -> list[Relationship]:
        if part in self._rels_cache:
            return self._rels_cache[part]
        rel_name = _rels_name(part)
        result: list[Relationship] = []
        if rel_name in self.names:
            try:
                root = self.xml(rel_name)
            except Exception as exc:
                self.errors.append({
                    "severity": "error", "code": "bad_relationships_xml",
                    "message": "cannot parse relationships: %s" % exc, "part": rel_name,
                })
                root = None
            if root is not None:
                seen: set[str] = set()
                for rel in root:
                    if local_name(rel.tag) != "Relationship":
                        continue
                    rid = rel.attrib.get("Id", "")
                    target = rel.attrib.get("Target", "")
                    mode = rel.attrib.get("TargetMode", "Internal")
                    resolved = None if mode.lower() == "external" else _resolve_target(part, target)
                    if not rid or rid in seen:
                        self.errors.append({
                            "severity": "error", "code": "bad_relationship_id",
                            "message": "missing or duplicate relationship Id", "part": rel_name,
                        })
                    seen.add(rid)
                    result.append(Relationship(rid, rel.attrib.get("Type", ""), target, mode, resolved))
        self._rels_cache[part] = result
        return result

    def by_id(self, part: str, rid: str) -> Relationship | None:
        return next((r for r in self.rels(part) if r.rid == rid), None)

    def by_type(self, part: str, suffix: str) -> list[Relationship]:
        return [r for r in self.rels(part) if r.type.endswith(suffix) and r.resolved]

    def close(self) -> None:
        try:
            self.zip.close()
        except Exception:
            pass


def _parse_color_element(el) -> str | None:
    if el is None:
        return None
    for node in el.iter():
        name = local_name(node.tag)
        if name == "srgbClr" and node.attrib.get("val"):
            return node.attrib["val"].upper()
        if name == "sysClr":
            return (node.attrib.get("lastClr") or node.attrib.get("val") or "").upper() or None
        if name == "schemeClr" and node.attrib.get("val"):
            return "scheme:" + node.attrib["val"]
        if name == "prstClr" and node.attrib.get("val"):
            return "preset:" + node.attrib["val"]
    return None


def parse_theme(pkg: Package, theme_path: str | None) -> dict:
    if not theme_path or theme_path not in pkg.names:
        return {"path": theme_path, "error": "theme part missing", "colors": {}, "fonts": {}}
    root = pkg.xml(theme_path)
    colors: dict[str, str | None] = {}
    clr_scheme = find(root, "./a:themeElements/a:clrScheme")
    if clr_scheme is not None:
        for slot in clr_scheme:
            colors[local_name(slot.tag)] = _parse_color_element(slot)
    fonts: dict[str, dict] = {}
    font_scheme = find(root, "./a:themeElements/a:fontScheme")
    if font_scheme is not None:
        for which in ("majorFont", "minorFont"):
            node = child(font_scheme, which)
            if node is None:
                continue
            entry: dict = {"latin": None, "ea": None, "cs": None, "script_fonts": {}}
            for tag in ("latin", "ea", "cs"):
                part = child(node, tag)
                if part is not None:
                    entry[tag] = part.attrib.get("typeface") or None
            for part in children(node, "font"):
                script = part.attrib.get("script")
                if script:
                    entry["script_fonts"][script] = part.attrib.get("typeface", "")
            fonts[which.replace("Font", "").lower()] = entry
    return {
        "path": theme_path,
        "name": root.attrib.get("name", ""),
        "colors": colors,
        "fonts": fonts,
        "fingerprint": fingerprint_part(pkg, theme_path),
    }


def _shape_info(el) -> tuple[str, ET.Element | None, ET.Element | None]:
    """Return (kind, nv container, spPr-like geometry container)."""
    kind = local_name(el.tag)
    nv_name = None
    geom_name = None
    if kind == "sp":
        nv_name, geom_name = "nvSpPr", "spPr"
    elif kind == "pic":
        nv_name, geom_name = "nvPicPr", "spPr"
    elif kind == "graphicFrame":
        nv_name, geom_name = "nvGraphicFramePr", None
    elif kind == "cxnSp":
        nv_name, geom_name = "nvCxnSpPr", "spPr"
    elif kind == "grpSp":
        nv_name, geom_name = "nvGrpSpPr", "grpSpPr"
    nv = find(el, "./p:" + nv_name) if nv_name else None
    geom = find(el, "./p:" + geom_name) if geom_name else find(el, "./p:xfrm")
    return kind, nv, geom


def _nv_details(nv: ET.Element | None) -> tuple[str, str, dict | None]:
    if nv is None:
        return "", "", None
    cnv = find(nv, "./p:cNvPr")
    shape_id = cnv.attrib.get("id", "") if cnv is not None else ""
    name = cnv.attrib.get("name", "") if cnv is not None else ""
    ph = find(nv, "./p:nvPr/p:ph")
    placeholder = None
    if ph is not None:
        placeholder = {
            "idx": int(ph.attrib.get("idx", "0")),
            "type": ph.attrib.get("type", "obj"),
            "name": name,
        }
        if ph.attrib.get("orient"):
            placeholder["orient"] = ph.attrib["orient"]
        if ph.attrib.get("sz"):
            placeholder["size"] = ph.attrib["sz"]
    return shape_id, name, placeholder


def _raw_geom(geom: ET.Element | None) -> tuple[list[int] | None, float]:
    if geom is None:
        return None, 0.0
    # graphicFrame stores a:xfrm directly; others store spPr/a:xfrm.
    xfrm = geom if local_name(geom.tag) == "xfrm" else child(geom, "xfrm")
    if xfrm is None:
        return None, 0.0
    off = child(xfrm, "off")
    ext = child(xfrm, "ext")
    if off is None or ext is None:
        return None, 0.0
    try:
        box = [int(off.attrib["x"]), int(off.attrib["y"]),
               int(ext.attrib["cx"]), int(ext.attrib["cy"])]
    except Exception:
        return None, 0.0
    rotation = float(xfrm.attrib.get("rot", "0")) / 60000.0
    return box, rotation


def _match_inherited_placeholder(ph: dict, inherited: list[dict]) -> dict | None:
    if not inherited:
        return None
    same_idx = [p for p in inherited if p["idx"] == ph.get("idx")]
    if same_idx:
        return same_idx[0]
    same_type = [p for p in inherited if p["type"].upper() == ph.get("type", "").upper()]
    return same_type[0] if same_type else None


def _extract_placeholders(root: ET.Element, inherited: list[dict] | None = None) -> list[dict]:
    sp_tree = find(root, "./p:cSld/p:spTree")
    result: list[dict] = []
    if sp_tree is None:
        return result
    inherited = inherited or []
    for el in sp_tree:
        kind, nv, geom = _shape_info(el)
        if nv is None:
            continue
        _, name, ph = _nv_details(nv)
        if ph is None:
            continue
        box, rotation = _raw_geom(geom)
        source = "shape" if box is not None else None
        if box is None:
            match = _match_inherited_placeholder(ph, inherited)
            if match and match.get("box_emu") is not None:
                box = list(match["box_emu"])
                source = match.get("geometry_source")
        entry = {
            **ph,
            "shape_kind": kind,
            "shape_id": _nv_details(nv)[0],
            "box_emu": box,
            "geometry_source": source,
            "rotation": rotation,
        }
        result.append(entry)
    return result


def _paragraph_records(tx_body: ET.Element | None) -> tuple[list[dict], list[float], set[str], set[str]]:
    """Extract paragraphs, explicit run sizes, typefaces and scheme colors."""
    if tx_body is None:
        return [], [], set(), set()
    paragraphs: list[dict] = []
    sizes: list[float] = []
    fonts: set[str] = set()
    colors: set[str] = set()
    for p in children(tx_body, "p"):
        ppr = child(p, "pPr")
        level = 0
        bullet = None
        line_pct = None
        line_pts = None
        space_after = None
        space_after_before = 0
        if ppr is not None:
            try:
                level = max(0, int(ppr.attrib.get("lvl", "0")))
            except Exception:
                level = 0
            if child(ppr, "buNone") is not None:
                bullet = False
            elif child(ppr, "buChar") is not None or child(ppr, "buAutoNum") is not None:
                bullet = True
            ln = child(ppr, "lnSpc")
            if ln is not None:
                pct = child(ln, "spcPct")
                pts = child(ln, "spcPts")
                if pct is not None and pct.attrib.get("val"):
                    try:
                        line_pct = int(pct.attrib["val"]) / 100000.0
                    except Exception:
                        pass
                if pts is not None and pts.attrib.get("val"):
                    try:
                        line_pts = int(pts.attrib["val"]) / 100.0
                    except Exception:
                        pass
            aft = child(ppr, "spcAft")
            if aft is not None:
                pts = child(aft, "spcPts")
                if pts is not None and pts.attrib.get("val"):
                    try:
                        space_after = int(pts.attrib["val"]) / 100.0
                    except Exception:
                        pass
        pieces: list[str] = []
        p_sizes: list[float] = []
        for item in p:
            name = local_name(item.tag)
            if name in ("r", "fld"):
                for t in children(item, "t"):
                    if t.text:
                        pieces.append(t.text)
                rpr = child(item, "rPr")
                if rpr is not None:
                    if rpr.attrib.get("sz"):
                        try:
                            p_sizes.append(int(rpr.attrib["sz"]) / 100.0)
                        except Exception:
                            pass
                    if rpr.attrib.get("b") in ("1", "true"):
                        pass
                    for tag in ("latin", "ea", "cs"):
                        node = child(rpr, tag)
                        if node is not None and node.attrib.get("typeface"):
                            fonts.add(node.attrib["typeface"])
                    for node in rpr.iter():
                        n = local_name(node.tag)
                        if n == "schemeClr" and node.attrib.get("val"):
                            colors.add("scheme:" + node.attrib["val"])
                        elif n == "srgbClr" and node.attrib.get("val"):
                            colors.add("#" + node.attrib["val"].upper())
            elif name == "br":
                pieces.append("\n")
            elif name == "endParaRPr":
                if item.attrib.get("sz"):
                    try:
                        p_sizes.append(int(item.attrib["sz"]) / 100.0)
                    except Exception:
                        pass
        text = _clean_text("".join(pieces))
        sizes.extend(p_sizes)
        paragraphs.append({
            "text": text,
            "level": level,
            "bullet": bullet,
            "explicit_font_sizes_pt": sorted(set(round(x, 2) for x in p_sizes)),
            "line_spacing_pct": line_pct,
            "line_spacing_pt": line_pts,
            "space_after_pt": space_after,
        })
    return paragraphs, sizes, fonts, colors


def _image_dimensions(data: bytes) -> tuple[int, int] | None:
    """Best-effort native pixel size using signatures, then optional Pillow."""
    try:
        if data[:8] == b"\x89PNG\r\n\x1a\n" and len(data) >= 24:
            return int.from_bytes(data[16:20], "big"), int.from_bytes(data[20:24], "big")
        if data[:6] in (b"GIF87a", b"GIF89a") and len(data) >= 10:
            return int.from_bytes(data[6:8], "little"), int.from_bytes(data[8:10], "little")
        if data[:2] == b"BM" and len(data) >= 26:
            w = int.from_bytes(data[18:22], "little", signed=True)
            h = int.from_bytes(data[22:26], "little", signed=True)
            if w > 0 and h:
                return w, abs(h)
        if data[:2] == b"\xff\xd8":
            i = 2
            sof = {0xC0, 0xC1, 0xC2, 0xC3, 0xC5, 0xC6, 0xC7, 0xC9, 0xCA, 0xCB, 0xCD, 0xCE, 0xCF}
            while i + 4 <= len(data):
                if data[i] != 0xFF:
                    i += 1
                    continue
                while i < len(data) and data[i] == 0xFF:
                    i += 1
                if i >= len(data):
                    break
                marker = data[i]
                i += 1
                if marker in (0xD8, 0xD9):
                    continue
                if i + 2 > len(data):
                    break
                length = int.from_bytes(data[i:i + 2], "big")
                if marker in sof and i + 7 <= len(data):
                    h = int.from_bytes(data[i + 3:i + 5], "big")
                    w = int.from_bytes(data[i + 5:i + 7], "big")
                    return w, h
                if length < 2:
                    break
                i += length
    except Exception:
        pass
    try:
        from PIL import Image  # optional, signature parsing above covers common cases
        with Image.open(io.BytesIO(data)) as im:
            return int(im.width), int(im.height)
    except Exception:
        return None


def _crop_fractions(src_rect) -> dict:
    def value(name: str) -> float:
        if src_rect is None:
            return 0.0
        try:
            return int(src_rect.attrib.get(name, "0")) / 100000.0
        except Exception:
            return 0.0
    return {"left": value("l"), "top": value("t"), "right": value("r"), "bottom": value("b")}


def estimate_text_width_em(text: str) -> float:
    """Deterministic conservative advance-width estimate in em units."""
    total = 0.0
    for ch in text:
        if ch == "\n":
            continue
        if ch == "\t":
            total += 2.0
            continue
        if unicodedata.combining(ch):
            continue
        if ch == " ":
            total += 0.30
            continue
        eaw = unicodedata.east_asian_width(ch)
        code = ord(ch)
        if eaw in ("W", "F") or code >= 0x1F000:
            total += 1.0
        elif ch in "ilI.,:;'|!`":
            total += 0.28
        elif ch in "mwMW@":
            total += 0.86
        elif ch.isupper():
            total += 0.66
        elif ch.isdigit():
            total += 0.56
        elif ch.isalpha():
            total += 0.52
        else:
            total += 0.60
    return total


def estimated_line_count(text: str, width_pt: float, font_pt: float, bold: bool = False) -> int:
    """Greedy char wrapping, deliberately conservative and font-file independent."""
    if width_pt <= 0 or font_pt <= 0:
        return 10 ** 6
    factor = font_pt * (1.04 if bold else 1.0)
    lines = 0
    for explicit_line in (text or "").split("\n"):
        if not explicit_line:
            lines += 1
            continue
        current = 0.0
        count = 1
        for ch in explicit_line:
            w = estimate_text_width_em(ch) * factor
            if current + w > width_pt + 0.01 and current > 0:
                count += 1
                current = 0.0
            current += w
        lines += count
    return max(1, lines)


def text_fit_report(
    paragraphs: list[dict],
    width_pt: float,
    height_pt: float,
    *,
    empty_default_font_pt: float = 18.0,
    tolerance_pt: float = 0.5,
) -> dict:
    """Estimate whether paragraphs fit an inner text box.

    Each paragraph may carry ``text``, ``font_pt``, ``bold``, ``line_spacing``
    (a multiplier) or ``line_spacing_pt`` (exact), and ``space_after_pt``.
    This is a planning heuristic, not a glyph/raster measurement.
    """
    records: list[dict] = []
    total_height = 0.0
    total_lines = 0
    for i, para in enumerate(paragraphs):
        font_pt = float(para.get("font_pt") or empty_default_font_pt)
        spacing = float(para.get("line_spacing") or 1.0)
        lines = estimated_line_count(para.get("text", ""), width_pt, font_pt, bool(para.get("bold")))
        exact_pt = para.get("line_spacing_pt")
        line_height = float(exact_pt) if exact_pt else font_pt * 1.2 * spacing
        after = float(para.get("space_after_pt") or 0.0) if i < len(paragraphs) - 1 else 0.0
        needed = lines * line_height + after
        total_height += needed
        total_lines += lines
        records.append({
            "index": i, "font_pt": round(font_pt, 2), "lines": lines,
            "line_height_pt": round(line_height, 2), "space_after_pt": round(after, 2),
            "height_pt": round(needed, 2),
        })
    fits = bool(paragraphs) and total_height <= height_pt + tolerance_pt
    if not paragraphs:
        fits = True
    return {
        "method": "templateLine-glyph-box-heuristic-v1",
        "fits": fits,
        "lines": total_lines,
        "estimated_height_pt": round(total_height, 2),
        "available_width_pt": round(width_pt, 2),
        "available_height_pt": round(height_pt, 2),
        "margin_pt": round(height_pt - total_height, 2),
        "paragraphs": records,
    }


def _body_insets(tx_body: ET.Element | None) -> tuple[int, int, int, int]:
    """Left, right, top, bottom insets in EMU from a txBody bodyPr."""
    defaults = (91440, 91440, 45720, 45720)  # DrawingML defaults, 0.1/0.1/0.05/0.05 in
    if tx_body is None:
        return defaults
    bp = child(tx_body, "bodyPr")
    if bp is None:
        return defaults
    out = []
    for attr, default in zip(("lIns", "rIns", "tIns", "bIns"), defaults):
        try:
            out.append(int(bp.attrib.get(attr, str(default))))
        except Exception:
            out.append(default)
    return tuple(out)


def _default_font_for_placeholder(ph: dict | None) -> float:
    if not ph:
        return 18.0
    ptype = ph.get("type", "").upper()
    if ptype == "TITLE":
        return 32.0
    if ptype in ("CENTER_TITLE", "CTRTITLE"):
        return 40.0
    if ptype == "SUBTITLE":
        return 20.0
    if ptype in ("FOOTER", "SLIDE_NUMBER", "DATE", "HEADER"):
        return 10.0
    return 18.0


def _text_fit_for_shape(
    tx_body: ET.Element | None,
    paragraphs: list[dict],
    box_emu: list[int] | None,
    ph: dict | None,
) -> dict | None:
    if tx_body is None or box_emu is None or not any(p["text"] for p in paragraphs):
        return None
    li, ri, ti, bi = _body_insets(tx_body)
    width_pt = (box_emu[2] - li - ri) / 12700.0
    height_pt = (box_emu[3] - ti - bi) / 12700.0
    default_pt = _default_font_for_placeholder(ph)
    para_for_est = []
    for p in paragraphs:
        sizes = p.get("explicit_font_sizes_pt") or []
        font_pt = max(sizes) if sizes else default_pt
        para_for_est.append({
            "text": p["text"], "font_pt": font_pt,
            "line_spacing": p.get("line_spacing_pct") or 1.0,
            "line_spacing_pt": p.get("line_spacing_pt"),
            "space_after_pt": p.get("space_after_pt") or 0.0,
        })
    report = text_fit_report(para_for_est, width_pt, height_pt)
    report["confidence"] = "heuristic_explicit_sizes_only"
    report["assumed_font_pt_for_runs_without_size"] = default_pt
    return report


def _picture_record(pkg: Package, slide_part: str, el, geom_box: list[int] | None) -> dict:
    result = {
        "media_path": None, "media_exists": False, "media_sha256": None,
        "native_px": None, "display_box_emu": geom_box,
        "crop": {"left": 0.0, "top": 0.0, "right": 0.0, "bottom": 0.0},
        "aspect_distortion_pct": None,
    }
    blip = find(el, "./p:blipFill/a:blip")
    if blip is None:
        return result
    rid = blip.attrib.get(qn("r", "embed")) or blip.attrib.get(qn("r", "link"))
    if not rid:
        return result
    rel = pkg.by_id(slide_part, rid)
    if rel is None or not rel.resolved:
        return result
    result["media_path"] = rel.resolved
    result["media_exists"] = rel.resolved in pkg.names
    if result["media_exists"]:
        data = pkg.read(rel.resolved)
        result["media_sha256"] = sha256_bytes(data)
        px = _image_dimensions(data)
        result["native_px"] = list(px) if px else None
    result["crop"] = _crop_fractions(find(el, "./p:blipFill/a:srcRect"))
    crop = result["crop"]
    if geom_box and result["native_px"] and geom_box[2] > 0 and geom_box[3] > 0:
        vis_w = result["native_px"][0] * max(0.0, 1.0 - crop["left"] - crop["right"])
        vis_h = result["native_px"][1] * max(0.0, 1.0 - crop["top"] - crop["bottom"])
        if vis_w > 0 and vis_h > 0:
            disp_aspect = geom_box[2] / geom_box[3]
            native_aspect = vis_w / vis_h
            result["aspect_distortion_pct"] = round((disp_aspect / native_aspect - 1.0) * 100.0, 4)
    return result


def _shape_record(pkg: Package, slide_part: str, el, inherited: list[dict]) -> dict:
    kind, nv, geom = _shape_info(el)
    shape_id, name, ph = _nv_details(nv)
    box, rotation = _raw_geom(geom)
    geom_source = "shape" if box is not None else None
    if ph is not None and box is None:
        match = _match_inherited_placeholder(ph, inherited)
        if match and match.get("box_emu") is not None:
            box = list(match["box_emu"])
            geom_source = match.get("geometry_source")
    tx_body = find(el, "./p:txBody")
    paragraphs, sizes, fonts, colors = _paragraph_records(tx_body)
    text = "\n".join(p["text"] for p in paragraphs)
    record = {
        "shape_id": shape_id, "name": name, "kind": kind,
        "placeholder": ph,
        "box_emu": box, "geometry_source": geom_source, "rotation": rotation,
        "paragraphs": paragraphs, "text": text,
        "explicit_font_sizes_pt": sorted(set(round(s, 2) for s in sizes)),
        "explicit_fonts": sorted(fonts), "explicit_colors": sorted(colors),
    }
    if ph is not None:
        match = _match_inherited_placeholder(ph, inherited)
        if match:
            record["placeholder_style"] = {
                k: match.get(k) for k in ("idx", "type", "name", "box_emu", "geometry_source", "shape_kind")
            }
    if tx_body is not None and any(p["text"] for p in paragraphs):
        record["heuristic_text_fit"] = _text_fit_for_shape(tx_body, paragraphs, box, ph)
    if kind == "pic":
        record["picture"] = _picture_record(pkg, slide_part, el, box)
    if kind == "graphicFrame":
        tbl = find(el, "./a:graphic/a:graphicData/a:tbl")
        if tbl is not None:
            rows = findall(tbl, "./a:tr")
            record["graphic_type"] = "table"
            record["table_rows"] = len(rows)
            record["table_cols"] = max((len(children(tr, "tc")) for tr in rows), default=0)
        else:
            uri = ""
            gd = find(el, "./a:graphic/a:graphicData")
            if gd is not None:
                uri = gd.attrib.get("uri", "")
            record["graphic_type"] = "chart" if "chart" in uri else ("diagram" if "diagram" in uri else "graphicFrame")
    if kind == "grpSp":
        record["group_child_count"] = len(list(el))
    return record


def _notes_record(pkg: Package, slide_part: str) -> dict | None:
    rels = pkg.by_type(slide_part, REL_NOTES_SLIDE)
    if not rels:
        return None
    path = rels[0].resolved
    if not path or path not in pkg.names:
        return {"path": path, "text": "", "missing": True}
    try:
        root = pkg.xml(path)
    except Exception as exc:
        return {"path": path, "text": "", "error": str(exc)}
    sp_tree = find(root, "./p:cSld/p:spTree")
    paragraphs: list[str] = []
    if sp_tree is not None:
        for el in sp_tree:
            kind, nv, _ = _shape_info(el)
            if kind != "sp":
                continue
            _, _, ph = _nv_details(nv)
            if ph is None or ph.get("type", "").upper() not in ("BODY", "OBJ", "OBJECT"):
                continue
            tx = find(el, "./p:txBody")
            pars, _, _, _ = _paragraph_records(tx)
            paragraphs.extend(p["text"] for p in pars if p["text"] != "")
    return {"path": path, "text": "\n".join(paragraphs), "fingerprint": fingerprint_part(pkg, path)}


def audit_pptx(path: str | os.PathLike) -> dict:
    """Return a JSON-serializable audit of template lineage and slide content."""
    pkg = Package(path)
    diagnostics: list[dict] = []
    pres_path = pkg.presentation_path
    pres = pkg.presentation

    # Relationship integrity is checked package-wide, excluding external links.
    checked: set[tuple[str, str]] = set()
    for part in list(pkg.names):
        if not part.endswith(".rels"):
            continue
        if part == "_rels/.rels":
            owner = ""
        else:
            directory, name = posixpath.split(part)
            owner_dir = posixpath.dirname(directory)  # remove _rels
            owner = posixpath.join(owner_dir, name[:-5]) if owner_dir else name[:-5]
        for rel in pkg.rels(owner):
            if rel.target_mode.lower() == "external" or rel.resolved is None:
                continue
            key = (owner, rel.rid)
            if key in checked:
                continue
            checked.add(key)
            if rel.resolved not in pkg.names:
                diagnostics.append({
                    "severity": "error", "code": "missing_relationship_target",
                    "part": owner, "relationship_id": rel.rid,
                    "message": "relationship %s targets missing part %s" % (rel.rid, rel.resolved),
                    "target": rel.resolved,
                })
    diagnostics.extend(pkg.errors)

    sld_sz = find(pres, "./p:sldSz")
    cx = int(sld_sz.attrib.get("cx", "0")) if sld_sz is not None else 0
    cy = int(sld_sz.attrib.get("cy", "0")) if sld_sz is not None else 0

    masters: list[dict] = []
    master_by_path: dict[str, dict] = {}
    layouts: list[dict] = []
    layouts_by_path: dict[str, dict] = {}
    themes_by_path: dict[str, dict] = {}
    master_id_order = []
    for node in findall(pres, "./p:sldMasterIdLst/p:sldMasterId"):
        rid = node.attrib.get(qn("r", "id"))
        rel = pkg.by_id(pres_path, rid) if rid else None
        if rel and rel.resolved:
            master_id_order.append(rel.resolved)
    if not master_id_order:
        master_id_order = [r.resolved for r in pkg.by_type(pres_path, REL_SLIDE_MASTER)]
    for master_order, master_path in enumerate(master_id_order):
        if master_path not in pkg.names:
            diagnostics.append({"severity": "error", "code": "master_missing", "message": master_path})
            continue
        mroot = pkg.xml(master_path)
        csld = find(mroot, "./p:cSld")
        mname = csld.attrib.get("name", "") if csld is not None else ""
        master_phs = _extract_placeholders(mroot)
        theme_rels = pkg.by_type(master_path, REL_THEME)
        theme_path = theme_rels[0].resolved if theme_rels else None
        if theme_path and theme_path not in themes_by_path:
            themes_by_path[theme_path] = parse_theme(pkg, theme_path)
        theme = themes_by_path.get(theme_path) if theme_path else None
        master_entry = {
            "order": master_order, "path": master_path, "name": mname,
            "theme_path": theme_path,
            "theme_fingerprint": theme.get("fingerprint") if theme else None,
            "master_fingerprint": fingerprint_part(pkg, master_path),
            "placeholders": master_phs,
            "tx_styles_present": find(mroot, "./p:txStyles") is not None,
        }
        masters.append(master_entry)
        master_by_path[master_path] = master_entry

        layout_order: list[str] = []
        for node in findall(mroot, "./p:sldLayoutIdLst/p:sldLayoutId"):
            rid = node.attrib.get(qn("r", "id"))
            rel = pkg.by_id(master_path, rid) if rid else None
            if rel and rel.resolved:
                layout_order.append(rel.resolved)
        if not layout_order:
            layout_order = [r.resolved for r in pkg.by_type(master_path, REL_SLIDE_LAYOUT)]
        master_entry["layout_paths"] = layout_order
        for lorder, layout_path in enumerate(layout_order):
            if layout_path not in pkg.names:
                diagnostics.append({"severity": "error", "code": "layout_missing", "message": layout_path})
                continue
            lroot = pkg.xml(layout_path)
            lcsld = find(lroot, "./p:cSld")
            lname = lcsld.attrib.get("name", "") if lcsld is not None else ""
            phs = _extract_placeholders(lroot, master_phs)
            for p in phs:
                if p.get("box_emu") is None:
                    diagnostics.append({
                        "severity": "warning", "code": "unresolved_placeholder_geometry",
                        "message": "placeholder %s has no geometry from layout or master" % p.get("name"),
                        "part": layout_path,
                    })
            entry = {
                "order": len(layouts), "layout_index": lorder,
                "master_order": master_order, "master_name": mname, "master_path": master_path,
                "name": lname, "type": lroot.attrib.get("type", "custom"),
                "preserve": lroot.attrib.get("preserve", ""),
                "path": layout_path,
                "fingerprint": fingerprint_part(pkg, layout_path),
                "theme_path": theme_path,
                "master_fingerprint": master_entry["master_fingerprint"],
                "theme_fingerprint": theme.get("fingerprint") if theme else None,
                "placeholders": phs,
                "placeholder_counts": dict(Counter(p["type"] for p in phs)),
            }
            layouts.append(entry)
            layouts_by_path[layout_path] = entry

    slides: list[dict] = []
    all_fonts: set[str] = set()
    all_colors: set[str] = set()
    picture_count = 0
    notes_count = 0
    placeholder_count = 0
    slide_ids = findall(pres, "./p:sldIdLst/p:sldId")
    for index, sld_id in enumerate(slide_ids, 1):
        rid = sld_id.attrib.get(qn("r", "id"))
        rel = pkg.by_id(pres_path, rid) if rid else None
        if not rel or not rel.resolved or rel.resolved not in pkg.names:
            diagnostics.append({"severity": "error", "code": "slide_missing",
                                "message": "slide relationship %s is missing" % rid})
            continue
        slide_path = rel.resolved
        try:
            sroot = pkg.xml(slide_path)
        except Exception as exc:
            diagnostics.append({"severity": "error", "code": "slide_xml_invalid",
                                "part": slide_path, "message": str(exc)})
            continue
        csld = find(sroot, "./p:cSld")
        sname = csld.attrib.get("name", "") if csld is not None else ""
        lrels = pkg.by_type(slide_path, REL_SLIDE_LAYOUT)
        layout_path = lrels[0].resolved if lrels else None
        layout_entry = layouts_by_path.get(layout_path) if layout_path else None
        if layout_entry is None:
            diagnostics.append({
                "severity": "error", "code": "slide_layout_unresolved",
                "part": slide_path, "layout_path": layout_path,
                "message": "slide %d has no resolvable target slideLayout" % index,
            })
        inherited: list[dict] = []
        if layout_entry:
            inherited = layout_entry["placeholders"]
            master_entry = master_by_path.get(layout_entry["master_path"])
            if master_entry:
                # Slide geometry can inherit from the master if layout omitted it.
                inherited = inherited + [
                    p for p in master_entry["placeholders"]
                    if not any(q.get("idx") == p.get("idx") for q in inherited)
                ]
        sp_tree = find(sroot, "./p:cSld/p:spTree")
        shapes: list[dict] = []
        if sp_tree is not None:
            for el in sp_tree:
                if local_name(el.tag) not in ("sp", "pic", "graphicFrame", "cxnSp", "grpSp"):
                    continue
                rec = _shape_record(pkg, slide_path, el, inherited)
                shapes.append(rec)
                all_fonts.update(rec.get("explicit_fonts", []))
                all_colors.update(rec.get("explicit_colors", []))
                if rec.get("placeholder") is not None:
                    placeholder_count += 1
                if rec["kind"] == "pic":
                    picture_count += 1
        notes = _notes_record(pkg, slide_path)
        if notes is not None:
            notes_count += 1
        text_shapes = [s for s in shapes if s.get("text")]
        slides.append({
            "index": index, "path": slide_path, "name": sname,
            "layout_path": layout_path,
            "layout_name": layout_entry["name"] if layout_entry else None,
            "layout_order": layout_entry["order"] if layout_entry else None,
            "layout_fingerprint": layout_entry["fingerprint"] if layout_entry else None,
            "master_path": layout_entry["master_path"] if layout_entry else None,
            "master_name": layout_entry["master_name"] if layout_entry else None,
            "master_fingerprint": master_by_path.get(layout_entry["master_path"], {}).get("master_fingerprint") if layout_entry else None,
            "theme_path": layout_entry["theme_path"] if layout_entry else None,
            "theme_fingerprint": (themes_by_path.get(layout_entry["theme_path"]) or {}).get("fingerprint") if layout_entry else None,
            "show_master_shapes": sroot.attrib.get("showMasterSp", "1"),
            "shapes": shapes,
            "text_shape_count": len(text_shapes),
            "notes": notes,
        })

    severity_counts = Counter(d.get("severity") for d in diagnostics)
    result = {
        "tool": {"name": TOOL_NAME, "version": TOOL_VERSION},
        "schema": "templateline.audit.v1",
        "input": {"path": str(path), "size_bytes": pkg.size_bytes, "sha256": pkg.sha256},
        "summary": {
            "slide_count": len(slides), "master_count": len(masters),
            "layout_count": len(layouts), "theme_count": len(themes_by_path),
            "picture_count": picture_count, "notes_count": notes_count,
            "slide_placeholder_count": placeholder_count,
            "diagnostic_errors": severity_counts.get("error", 0),
            "diagnostic_warnings": severity_counts.get("warning", 0),
        },
        "presentation": {
            "path": pres_path, "slide_size_emu": [cx, cy],
            "slide_size_in": [round(cx / 914400.0, 4), round(cy / 914400.0, 4)],
            "fingerprint": fingerprint_part(pkg, pres_path),
        },
        "masters": masters,
        "layouts": layouts,
        "themes": list(themes_by_path.values()),
        "slides": slides,
        "observations": {
            "explicit_fonts_on_slides": sorted(all_fonts),
            "explicit_colors_on_slides": sorted(all_colors),
        },
        "diagnostics": diagnostics,
    }
    pkg.close()
    return result


def compact_audit(audit: dict) -> dict:
    """Small terminal summary; full evidence remains in the audit JSON."""
    return {
        "tool": audit.get("tool"),
        "schema": audit.get("schema"),
        "input": audit.get("input"),
        "summary": audit.get("summary"),
        "presentation": audit.get("presentation"),
        "masters": [{"order": m["order"], "name": m["name"], "path": m["path"],
                     "theme_path": m["theme_path"]} for m in audit.get("masters", [])],
        "layouts": [{"order": l["order"], "name": l["name"], "type": l["type"],
                     "placeholder_counts": l["placeholder_counts"],
                     "master_order": l["master_order"]} for l in audit.get("layouts", [])],
        "themes": [{"name": t.get("name"), "colors": t.get("colors"), "fonts": t.get("fonts")}
                   for t in audit.get("themes", [])],
        "slides": [{"index": s["index"], "layout_name": s.get("layout_name"),
                    "master_name": s.get("master_name"),
                    "text_shape_count": s.get("text_shape_count"),
                    "notes_present": bool(s.get("notes")),
                    "shapes": [{"shape_id": x["shape_id"], "kind": x["kind"],
                                "name": x["name"], "placeholder": x["placeholder"],
                                "text": x["text"]} for x in s["shapes"] if x.get("text") or x["kind"] == "pic"]}
                   for s in audit.get("slides", [])],
        "diagnostics": audit.get("diagnostics", []),
    }


__all__ = [
    "AuditError", "TOOL_NAME", "TOOL_VERSION", "audit_pptx", "compact_audit",
    "sha256_bytes", "sha256_file", "canonical_xml_bytes", "fingerprint_part",
    "estimate_text_width_em", "estimated_line_count", "text_fit_report",
    "Package", "qn", "find", "findall", "child", "children", "local_name",
    "REL_THEME", "REL_SLIDE_MASTER", "REL_SLIDE_LAYOUT", "REL_NOTES_SLIDE",
]
