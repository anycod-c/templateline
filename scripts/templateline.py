#!/usr/bin/env python3
"""TemplateLine: native-OOXML template lineage and deterministic slide adaptation.

Plain-text Python CLI.  ``audit`` and ``bootstrap`` use only the standard
library.  ``adapt`` requires python-pptx (and lxml, installed with it).
``verify`` uses stdlib auditing plus optional pypdf/Pillow for export checks.

The tool is a supervised assistant for an Agent.  It does not read papers,
invent scientific claims, choose evidence, or render slides.
"""
from __future__ import annotations

import argparse
from collections import Counter
import copy
from datetime import datetime, timezone
import io
import json
import math
import os
from pathlib import Path
import posixpath
import re
import shutil
import sys
import tempfile
import traceback
import uuid
import zipfile

HERE = Path(__file__).resolve().parent
if str(HERE) not in sys.path:
    sys.path.insert(0, str(HERE))

from tl_ooxml import (  # noqa: E402
    AuditError, TOOL_NAME, TOOL_VERSION, Package, audit_pptx, canonical_xml_bytes,
    child, children, compact_audit, estimated_line_count, find, findall,
    fingerprint_part, local_name, qn as xqn, sha256_bytes, sha256_file,
    text_fit_report, _image_dimensions,
)

SCHEMA_SPEC = "templateline.deck_spec.v1"
SCHEMA_ADAPT = "templateline.adapt_report.v1"
SCHEMA_VERIFY = "templateline.verify_report.v1"
SCHEMA_BOOTSTRAP = "templateline.bootstrap.v1"
EMU_IN = 914400
EMU_PT = 12700
TODAY_UTC = lambda: datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")

ROLE_DEFAULTS = {
    "title": {"min_pt": 24.0, "preferred_pt": 34.0, "max_pt": None, "line_spacing": 1.0, "space_after_ratio": 0.0},
    "subtitle": {"min_pt": 14.0, "preferred_pt": 20.0, "max_pt": None, "line_spacing": 1.05, "space_after_ratio": 0.0},
    "body": {"min_pt": 16.0, "preferred_pt": 24.0, "max_pt": None, "line_spacing": 1.10, "space_after_ratio": 0.35},
    "caption": {"min_pt": 10.5, "preferred_pt": 13.0, "max_pt": None, "line_spacing": 1.05, "space_after_ratio": 0.0},
    "textbox": {"min_pt": 14.0, "preferred_pt": 18.0, "max_pt": None, "line_spacing": 1.10, "space_after_ratio": 0.25},
    "aux": {"min_pt": 9.0, "preferred_pt": 10.5, "max_pt": None, "line_spacing": 1.0, "space_after_ratio": 0.0},
}
DEFAULT_DESIGN = {
    "title": copy.deepcopy(ROLE_DEFAULTS["title"]),
    "subtitle": copy.deepcopy(ROLE_DEFAULTS["subtitle"]),
    "body": copy.deepcopy(ROLE_DEFAULTS["body"]),
    "caption": copy.deepcopy(ROLE_DEFAULTS["caption"]),
    "textbox": copy.deepcopy(ROLE_DEFAULTS["textbox"]),
    "aux": copy.deepcopy(ROLE_DEFAULTS["aux"]),
    "safe_margin_ratio": 0.055,
    "caption_gap_pt": 4.0,
    "caption_max_fraction": 0.35,
    "fallback_inset_x_in": 0.04,
    "fallback_inset_y_in": 0.02,
    "fallback_bullet_char": "•",
    "fallback_sub_bullet_char": "–",
    "fallback_bullet_font": "Arial",
    "auto_page_numbers": False,
    "evidence_required": True,
    "notes_required": True,
    "max_level": 3,
}

ROLE_FAMILY = {
    "title": "title", "subtitle": "subtitle", "body": "body",
    "caption": "caption", "textbox": "textbox", "image": "image", "footer": "aux",
    "page_number": "aux", "date": "aux", "header": "aux",
}
ROLE_CANONICAL = {
    "picture": "image", "figure": "image", "bullets": "body",
    "paragraphs": "body", "text": "textbox", "pagenumber": "page_number",
    "page-number": "page_number", "slidenumber": "page_number",
    "slide_number": "page_number", "footnote": "caption",
}
ROLE_PRIORITY = {
    "title": 10, "subtitle": 20, "body": 30, "image": 40, "caption": 45,
    "textbox": 50, "footer": 60, "page_number": 70, "date": 80, "header": 90,
}
AUX_TYPES = {"SLIDE_NUMBER", "FOOTER", "DATE", "HEADER", "MEDIA_CLIP"}
THEME_FONT_TOKENS = {"+mj-lt", "+mj-ea", "+mj-cs", "+mn-lt", "+mn-ea", "+mn-cs"}
TITLE_TYPES = {"TITLE", "CENTER_TITLE"}
CONTENT_TYPES = {"BODY", "OBJECT", "PICTURE", "CHART", "TABLE", "MEDIA_CLIP"}
NATIVE_TYPES_BY_ROLE = {
    "title": ("TITLE", "CENTER_TITLE"),
    "subtitle": ("SUBTITLE",),
    "body": ("OBJECT", "BODY"),
    "image": ("OBJECT", "BODY", "PICTURE"),
    "caption": ("BODY",),
    "footer": ("FOOTER",),
    "page_number": ("SLIDE_NUMBER",),
    "date": ("DATE",),
    "header": ("HEADER",),
    "textbox": (),
}
XML_TO_ENUM = {
    "title": "TITLE", "ctrTitle": "CENTER_TITLE", "subTitle": "SUBTITLE",
    "body": "BODY", "obj": "OBJECT", "pic": "PICTURE", "chart": "CHART",
    "tbl": "TABLE", "sldNum": "SLIDE_NUMBER", "ftr": "FOOTER",
    "dt": "DATE", "hdr": "HEADER", "media": "MEDIA_CLIP",
}
ENUM_ALIASES = {
    "TITLE": {"TITLE"}, "CENTER_TITLE": {"CENTER_TITLE", "CTR_TITLE", "CTRTITLE"},
    "SUBTITLE": {"SUBTITLE", "SUB_TITLE"}, "BODY": {"BODY"},
    "OBJECT": {"OBJECT", "OBJ"}, "PICTURE": {"PICTURE", "PIC"},
    "CHART": {"CHART"}, "TABLE": {"TABLE", "TBL"},
    "SLIDE_NUMBER": {"SLIDE_NUMBER", "SLDNUM"}, "FOOTER": {"FOOTER", "FTR"},
    "DATE": {"DATE", "DT"}, "HEADER": {"HEADER", "HDR"},
    "MEDIA_CLIP": {"MEDIA_CLIP", "MEDIA"},
}


class TLInputError(Exception):
    """Invalid or unusable input, reported without a traceback by the CLI."""


class CapabilityError(TLInputError):
    """A required optional runtime package is missing."""


def _now() -> str:
    return TODAY_UTC()


def _round(value: float | None, ndigits: int = 3):
    return None if value is None else round(float(value), ndigits)


def _json_write(path: str | os.PathLike, data) -> None:
    target = Path(path)
    target.parent.mkdir(parents=True, exist_ok=True)
    payload = json.dumps(data, ensure_ascii=False, indent=2) + "\n"
    fd, tmp = tempfile.mkstemp(prefix=target.name + ".", suffix=".tmp", dir=str(target.parent))
    try:
        with os.fdopen(fd, "w", encoding="utf-8", newline="\n") as f:
            f.write(payload)
        os.replace(tmp, target)
    finally:
        if os.path.exists(tmp):
            os.unlink(tmp)


def _load_json(path: str | os.PathLike, what: str):
    try:
        with open(path, "r", encoding="utf-8-sig") as f:
            return json.load(f)
    except FileNotFoundError as exc:
        raise TLInputError("%s not found: %s" % (what, path)) from exc
    except json.JSONDecodeError as exc:
        raise TLInputError("%s is not valid JSON: %s (line %d, column %d)" % (
            what, path, exc.lineno, exc.colno)) from exc
    except OSError as exc:
        raise TLInputError("cannot read %s %s: %s" % (what, path, exc)) from exc


def _same_path(a: str | os.PathLike, b: str | os.PathLike) -> bool:
    try:
        return os.path.samefile(a, b)
    except Exception:
        return os.path.normcase(os.path.abspath(str(a))) == os.path.normcase(os.path.abspath(str(b)))


def _require_pptx():
    """Import python-pptx lazily and give a useful installation message."""
    try:
        import pptx
        from pptx import Presentation
        from pptx.util import Inches, Pt, Emu
        from pptx.enum.text import MSO_AUTO_SIZE, PP_ALIGN
        from pptx.dml.color import RGBColor
        from pptx.oxml.ns import qn as tqn
        from pptx.oxml.shapes.picture import CT_Picture
        from lxml import etree as LET
    except Exception as exc:
        raise CapabilityError(
            "adapt needs python-pptx (with lxml). Install it in the runtime, "
            "e.g. `python -m pip install python-pptx`, or use a Python that already "
            "provides it. Original error: %s" % exc
        ) from exc
    return {
        "pptx": pptx, "Presentation": Presentation, "Inches": Inches, "Pt": Pt, "Emu": Emu,
        "MSO_AUTO_SIZE": MSO_AUTO_SIZE, "PP_ALIGN": PP_ALIGN, "RGBColor": RGBColor,
        "tqn": tqn, "CT_Picture": CT_Picture, "LET": LET,
    }


# ---------------------------------------------------------------------------
# Specification normalization
# ---------------------------------------------------------------------------

def _is_number(value) -> bool:
    return isinstance(value, (int, float)) and not isinstance(value, bool) and math.isfinite(float(value))


def _normalize_role(raw_role: str) -> str:
    role = str(raw_role or "").strip().lower().replace(" ", "_").replace("-", "_")
    role = ROLE_CANONICAL.get(role, role)
    m = re.match(r"^(body|image|textbox|title|subtitle|caption|footer|page_number|date|header)(?:_?(\d+))?$", role)
    if not m:
        raise TLInputError("unsupported element role: %r" % raw_role)
    base = m.group(1)
    suffix = m.group(2)
    if base in ("body", "image", "textbox") and suffix and suffix != "1":
        return "%s_%s" % (base, suffix)
    return base


def _role_base(role: str) -> str:
    return role.split("_", 1)[0] if role.split("_", 1)[0] in ("body", "image", "textbox") else role


def _normalize_box(value, context: str):
    if value is None:
        return None
    if isinstance(value, dict):
        try:
            values = [float(value[k]) for k in ("x", "y", "w", "h")]
        except Exception as exc:
            raise TLInputError("%s.box must contain numeric x,y,w,h in inches" % context) from exc
    elif isinstance(value, (list, tuple)) and len(value) == 4:
        values = [float(x) for x in value]
    else:
        raise TLInputError("%s.box must be [x,y,w,h] in inches or {x,y,w,h}" % context)
    if not all(math.isfinite(x) for x in values) or values[2] <= 0 or values[3] <= 0:
        raise TLInputError("%s.box must have finite positive width/height" % context)
    return values


def _normalize_design(raw_design) -> dict:
    design = copy.deepcopy(DEFAULT_DESIGN)
    if raw_design is None:
        return design
    if not isinstance(raw_design, dict):
        raise TLInputError("design must be a JSON object")
    for key, value in raw_design.items():
        if key in ROLE_DEFAULTS:
            if not isinstance(value, dict):
                raise TLInputError("design.%s must be an object" % key)
            for subkey, subvalue in value.items():
                if subkey not in ROLE_DEFAULTS[key]:
                    raise TLInputError("unknown design.%s.%s" % (key, subkey))
                if subvalue is not None and not _is_number(subvalue):
                    raise TLInputError("design.%s.%s must be numeric or null" % (key, subkey))
                design[key][subkey] = subvalue
        else:
            if key not in DEFAULT_DESIGN:
                raise TLInputError("unknown design key: %s" % key)
            if key in ("auto_page_numbers", "evidence_required", "notes_required"):
                if not isinstance(value, bool):
                    raise TLInputError("design.%s must be boolean" % key)
            elif key in ("fallback_bullet_char", "fallback_sub_bullet_char", "fallback_bullet_font"):
                if not isinstance(value, str) or not value:
                    raise TLInputError("design.%s must be a non-empty string" % key)
            elif key == "max_level":
                if not isinstance(value, int) or isinstance(value, bool) or value < 0 or value > 8:
                    raise TLInputError("design.max_level must be an integer 0..8")
            elif not _is_number(value):
                raise TLInputError("design.%s must be numeric" % key)
            design[key] = value
    for key in ROLE_DEFAULTS:
        cfg = design[key]
        if cfg["min_pt"] is None or cfg["preferred_pt"] is None or cfg["min_pt"] <= 0 or cfg["preferred_pt"] <= 0:
            raise TLInputError("design.%s min_pt/preferred_pt must be positive" % key)
        if cfg["preferred_pt"] < cfg["min_pt"]:
            raise TLInputError("design.%s preferred_pt is below min_pt" % key)
        if cfg["max_pt"] is not None and cfg["max_pt"] < cfg["min_pt"]:
            raise TLInputError("design.%s max_pt is below min_pt" % key)
        if cfg["line_spacing"] <= 0 or cfg["space_after_ratio"] < 0:
            raise TLInputError("design.%s line_spacing/space_after_ratio invalid" % key)
    if not (0.0 <= design["safe_margin_ratio"] < 0.4):
        raise TLInputError("design.safe_margin_ratio must be in [0, 0.4)")
    if not (0.05 <= design["caption_max_fraction"] <= 0.8):
        raise TLInputError("design.caption_max_fraction must be in [0.05, 0.8]")
    return design


def _text_value(value, context: str, *, allow_list: bool = True) -> str:
    if isinstance(value, str):
        return value
    if allow_list and isinstance(value, list) and all(isinstance(x, (str, int, float)) for x in value):
        return "\n".join(str(x) for x in value)
    raise TLInputError("%s must be a string%s" % (context, " or scalar list" if allow_list else ""))


def _body_items(value, context: str) -> list[dict]:
    if isinstance(value, str):
        source = [value]
    elif isinstance(value, list):
        source = value
    else:
        raise TLInputError("%s must be a bullet string or a list" % context)
    items: list[dict] = []
    for idx, raw in enumerate(source):
        if isinstance(raw, str):
            text, level = raw, 0
        elif isinstance(raw, dict):
            text = raw.get("text", raw.get("value", ""))
            level = raw.get("level", 0)
            if not isinstance(text, (str, int, float)) or not isinstance(level, int) or isinstance(level, bool):
                raise TLInputError("%s[%d] needs string text and integer level" % (context, idx))
            text = str(text)
        else:
            raise TLInputError("%s[%d] must be a string or {text,level}" % (context, idx))
        level = max(0, int(level))
        lines = text.split("\n")
        for line in lines:
            if line.strip():
                items.append({"text": line, "level": level})
    return items


def _normalize_image(value, context: str) -> dict:
    if isinstance(value, str):
        value = {"path": value}
    if not isinstance(value, dict):
        raise TLInputError("%s must be a path string or object" % context)
    path = value.get("path", value.get("file"))
    if not isinstance(path, str) or not path.strip():
        raise TLInputError("%s.path is required" % context)
    return {
        "path": path,
        "alt": str(value.get("alt", value.get("description", "")) or ""),
        "box_in": _normalize_box(value.get("box"), context),
        "placeholder": value.get("placeholder"),
    }


def _normalize_evidence(raw, context: str) -> list:
    if raw is None:
        return []
    if not isinstance(raw, list):
        raise TLInputError("%s must be a list" % context)
    result = []
    for i, item in enumerate(raw):
        if isinstance(item, str):
            if item.strip():
                result.append(item.strip())
        elif isinstance(item, dict):
            if any(v not in (None, "", [], {}) for v in item.values()):
                result.append(item)
        else:
            raise TLInputError("%s[%d] must be a string or object" % (context, i))
    return result


def _make_element(role: str, context: str, *, order: int, raw: dict | None = None) -> dict:
    raw = raw or {}
    element = {
        "role": role, "base": _role_base(role), "order": order,
        "box_in": _normalize_box(raw.get("box"), context),
        "placeholder": raw.get("placeholder"),
        "align": raw.get("align"),
    }
    if element["align"] is not None and element["align"] not in ("left", "center", "right"):
        raise TLInputError("%s.align must be left, center or right" % context)
    if element["base"] == "body":
        source = raw.get("bullets", raw.get("paragraphs", raw.get("items", raw.get("text", []))))
        element["items"] = _body_items(source, context)
        element["text"] = "\n".join(item["text"] for item in element["items"])
    elif element["base"] == "image":
        element.update(_normalize_image(raw, context))
        element["text"] = ""
    else:
        text = raw.get("text", raw.get("value", ""))
        if element["base"] == "page_number" and raw.get("auto") is True and text in ("", None):
            text = "auto"
        if text is None:
            text = ""
        if not isinstance(text, (str, int, float)):
            raise TLInputError("%s.text must be a scalar string" % context)
        element["text"] = str(text)
    return element


def _role_from_explicit(raw: dict, context: str) -> str:
    if not isinstance(raw, dict) or not raw.get("role"):
        raise TLInputError("%s needs a role string" % context)
    return _normalize_role(raw["role"])


def normalize_spec(raw_spec, *, source_path: str | os.PathLike | None = None) -> dict:
    """Validate a deck spec and expand convenience fields into elements."""
    if not isinstance(raw_spec, dict):
        raise TLInputError("deck spec must be a JSON object")
    version = raw_spec.get("schema_version")
    if version not in (None, "1.0", SCHEMA_SPEC):
        raise TLInputError("unsupported schema_version %r; expected 1.0" % version)
    raw_slides = raw_spec.get("slides")
    if not isinstance(raw_slides, list) or not raw_slides:
        raise TLInputError("spec.slides must be a non-empty list")
    design = _normalize_design(raw_spec.get("design"))
    metadata = raw_spec.get("metadata")
    if metadata is not None and not isinstance(metadata, dict):
        raise TLInputError("spec.metadata must be an object when present")
    slides: list[dict] = []
    seen_ids: set[str] = set()
    for si, raw_slide in enumerate(raw_slides, 1):
        ctx = "slides[%d]" % (si - 1)
        if not isinstance(raw_slide, dict):
            raise TLInputError("%s must be an object" % ctx)
        sid = str(raw_slide.get("id") or "s%02d" % si)
        if sid in seen_ids:
            raise TLInputError("duplicate slide id %r" % sid)
        seen_ids.add(sid)
        kind = str(raw_slide.get("kind") or "content").strip().lower()
        if kind in ("title", "cover_slide"):
            kind = "cover"
        if kind in ("content_slide", "bullets"):
            kind = "content"
        raw_elements: list[tuple[str, dict]] = []

        def add(role: str, obj: dict, suffix: str):
            raw_elements.append((role, obj))

        if raw_slide.get("title") not in (None, ""):
            add("title", {"text": _text_value(raw_slide["title"], ctx + ".title")}, "title")
        if raw_slide.get("subtitle") not in (None, ""):
            add("subtitle", {"text": _text_value(raw_slide["subtitle"], ctx + ".subtitle")}, "subtitle")
        body_sources = []
        for key in ("bullets", "body", "paragraphs"):
            if raw_slide.get(key) not in (None, "", []):
                body_sources.append((key, raw_slide[key]))
        for bi, (key, value) in enumerate(body_sources, 1):
            role = "body" if bi == 1 else "body_%d" % bi
            add(role, {"bullets": value}, key)
        images = []
        if raw_slide.get("image") not in (None, "", []):
            images.append(raw_slide["image"])
        if raw_slide.get("images") not in (None, "", []):
            if not isinstance(raw_slide["images"], list):
                raise TLInputError("%s.images must be a list" % ctx)
            images.extend(raw_slide["images"])
        for ii, image in enumerate(images, 1):
            role = "image" if ii == 1 else "image_%d" % (ii + 1)
            obj = {"path": image} if isinstance(image, str) else dict(image)
            add(role, obj, "image")
        if raw_slide.get("caption") not in (None, ""):
            add("caption", {"text": _text_value(raw_slide["caption"], ctx + ".caption")}, "caption")
        for role in ("footer", "header", "date"):
            if raw_slide.get(role) not in (None, ""):
                add(role, {"text": _text_value(raw_slide[role], ctx + "." + role)}, role)
        if raw_slide.get("page_number") is True or design["auto_page_numbers"]:
            add("page_number", {"text": "auto", "auto": True}, "page_number")
        elif raw_slide.get("page_number") not in (None, "", False):
            value = raw_slide["page_number"]
            if value == "auto":
                add("page_number", {"text": "auto", "auto": True}, "page_number")
            else:
                add("page_number", {"text": _text_value(value, ctx + ".page_number")}, "page_number")
        explicit = raw_slide.get("elements", [])
        if explicit is not None:
            if not isinstance(explicit, list):
                raise TLInputError("%s.elements must be a list" % ctx)
            for ei, raw_el in enumerate(explicit):
                ectx = "%s.elements[%d]" % (ctx, ei)
                role = _role_from_explicit(raw_el, ectx)
                add(role, raw_el, "element")
        elements: list[dict] = []
        for ei, (role, obj) in enumerate(raw_elements):
            el = _make_element(role, "%s.%s" % (ctx, role), order=ei, raw=obj)
            el["uid"] = "%s-e%02d" % (sid, ei + 1)
            # A body supplied through convenience fields uses 'bullets'.
            if el["base"] == "body" and "items" not in el:
                el["items"] = []
            if el["base"] == "body" and not el["items"]:
                # Empty convenience fields were filtered above; explicit empty is allowed but flagged.
                el["items"] = []
            elements.append(el)
        # A user-supplied slide id is not guaranteed to be filesystem/XML safe; it is report-only.
        notes = raw_slide.get("notes", "")
        if notes is None:
            notes = ""
        if not isinstance(notes, (str, int, float)):
            raise TLInputError("%s.notes must be text" % ctx)
        evidence = _normalize_evidence(raw_slide.get("evidence"), ctx + ".evidence")
        claims = raw_slide.get("claims", [])
        if claims is None:
            claims = []
        if not isinstance(claims, list):
            raise TLInputError("%s.claims must be a list" % ctx)
        uncertainty = raw_slide.get("uncertainty", raw_slide.get("uncertainties", []))
        if uncertainty is None:
            uncertainty = []
        if not isinstance(uncertainty, list):
            raise TLInputError("%s.uncertainty must be a list" % ctx)
        layout_hint = raw_slide.get("layout")
        if isinstance(layout_hint, dict):
            layout_hint = copy.deepcopy(layout_hint)
        elif isinstance(layout_hint, str) and layout_hint.strip().lower() in ("", "auto", "none"):
            layout_hint = None
        slides.append({
            "index": si, "id": sid, "kind": kind,
            "layout_hint": layout_hint,
            "master_hint": raw_slide.get("master"),
            "elements": elements, "notes": str(notes),
            "evidence": evidence, "claims": claims, "uncertainty": uncertainty,
            "origin": raw_slide.get("origin"),
            "needs_review": bool(raw_slide.get("needs_review", False)),
        })
    if not any(s["elements"] for s in slides):
        raise TLInputError("spec contains slides but no content elements")
    return {
        "schema_version": "1.0", "case_id": raw_spec.get("case_id"),
        "metadata": metadata or {}, "design": design, "slides": slides,
        "source_path": str(source_path) if source_path is not None else None,
        "draft": bool(raw_spec.get("draft", False)),
    }


def _slide_flags(slide: dict) -> dict:
    kinds = Counter(el["base"] for el in slide["elements"])
    return {
        "has_image": kinds["image"] > 0, "has_caption": kinds["caption"] > 0,
        "has_body": kinds["body"] > 0, "body_blocks": kinds["body"],
        "image_blocks": kinds["image"], "has_subtitle": kinds["subtitle"] > 0,
    }


def _has_phrase(name: str, phrases) -> bool:
    return any(p.casefold() in name for p in phrases)


# ---------------------------------------------------------------------------
# Pure layout selection and placeholder allocation (shared by adapt + verify)
# ---------------------------------------------------------------------------

def canonical_ph_type(ph_type: str | None) -> str:
    raw = str(ph_type or "obj")
    return XML_TO_ENUM.get(raw, raw.upper() if raw.upper() in ENUM_ALIASES else raw.upper())


def _layout_score(layout: dict, kind: str, flags: dict) -> tuple[float, list[str]]:
    name = (layout.get("name") or "").casefold()
    types = [canonical_ph_type(p.get("type")) for p in layout.get("placeholders", [])]
    cnt = Counter(types)
    content_slots = sum(v for k, v in cnt.items() if k in CONTENT_TYPES)
    explanations: list[str] = []

    def add(points: float, why: str):
        nonlocal score
        score += points
        if points:
            explanations.append("%s:%g" % (why, points))

    score = 0.0
    if kind == "cover":
        add(8 if cnt["CENTER_TITLE"] else 0, "center_title")
        add(3 if cnt["TITLE"] else 0, "title")
        add(7 if cnt["SUBTITLE"] else 0, "subtitle")
        add(12 if _has_phrase(name, ("title slide", "封面", "标题幻灯片", "title cover")) else 0, "cover_name")
        add(-4 * content_slots, "extra_content_slots")
        add(-4 * cnt["PICTURE"], "picture_slot")
        add(-4 if _has_phrase(name, ("title only", "仅标题")) else 0, "title_only")
    elif kind == "section":
        add(6 if cnt["TITLE"] else 0, "title")
        add(2 if cnt["CENTER_TITLE"] else 0, "center_title")
        add(3 if cnt["SUBTITLE"] else 0, "subtitle")
        add(2 if cnt["BODY"] else 0, "body")
        add(12 if _has_phrase(name, ("section header", "section", "章节", "分节", "过渡", "part")) else 0, "section_name")
        add(-6 if _has_phrase(name, ("title and content", "标题和内容")) else 0, "not_content_layout")
        add(-2 * max(0, content_slots - 1), "extra_content_slots")
    elif kind == "figure":
        add(3 if cnt["TITLE"] else 0, "title")
        # Generic OBJECT/BODY content placeholders accept a native picture and
        # render correctly in both PowerPoint and LibreOffice.  PICTURE-type
        # placeholders are heavily de-prioritised: in a real LibreOffice render
        # an inserted picture there can leave the layout prompt ghost behind.
        add(4 if cnt["OBJECT"] else 0, "object_content_slot")
        add(2 if cnt["BODY"] else 0, "body_caption_slot")
        add(-16 * cnt["PICTURE"], "picture_placeholder_renderer_penalty")
        add(4 if _has_phrase(name, ("title and content", "标题和内容")) else 0, "generic_content_name")
        if flags["has_caption"]:
            caption_named = _has_phrase(name, (
                "content with caption", "内容与题注", "带题注", "caption",
            ))
            add(10 if caption_named else 0, "caption_layout")
            add(4 if cnt["BODY"] >= 1 else 0, "caption_body_slot")
        else:
            add(-6 if _has_phrase(name, ("with caption", "caption", "题注")) else 0, "unused_caption_slot")
        if flags["has_body"] and flags["has_image"]:
            add(10 if _has_phrase(name, ("two content", "两栏", "两列", "two-column")) else 0, "two_content_name")
            add(6 if content_slots >= 2 else 0, "second_content_slot")
        # Extra content slots beyond the ones used are mild tie-breakers only.
        add(-2 * max(0, content_slots - (2 if flags["has_body"] and flags["has_image"] else 1)), "extra_content_slots")
    elif kind == "closing":
        add(4 if cnt["TITLE"] or cnt["CENTER_TITLE"] else 0, "title")
        add(3 if cnt["SUBTITLE"] else 0, "subtitle")
        add(10 if _has_phrase(name, ("closing", "thank", "结束", "致谢", "结尾", "问答", "q&a")) else 0, "closing_name")
        add(2 if _has_phrase(name, ("title slide", "标题幻灯片", "封面")) else 0, "cover_style")
        add(-3 * content_slots, "extra_content_slots")
        add(-3 * cnt["PICTURE"], "picture_slot")
    elif kind == "blank":
        non_aux = sum(v for k, v in cnt.items() if k not in AUX_TYPES)
        add(30 if _has_phrase(name, ("blank", "空白")) else 0, "blank_name")
        add(-2 * non_aux, "fewer_placeholders")
    else:  # content and unknown kinds share the content intent
        add(4 if cnt["TITLE"] or cnt["CENTER_TITLE"] else 0, "title")
        add(6 if content_slots >= 1 else 0, "content_slot")
        add(8 if _has_phrase(name, ("title and content", "标题和内容", "正文", "bullets", "要点")) else 0, "content_name")
        if flags["has_body"] and flags["has_image"]:
            add(10 if _has_phrase(name, ("two content", "两栏", "两列", "two-column")) else 0, "two_content_name")
            add(8 if content_slots >= 2 else 0, "second_content_slot")
            add(-3 * max(0, content_slots - 2), "extra_content_slots")
        else:
            add(-2 * max(0, content_slots - 1), "extra_content_slots")
            add(-4 if _has_phrase(name, ("with caption", "caption", "题注")) and not flags["has_caption"] else 0, "unused_caption_slot")
            add(-3 if _has_phrase(name, ("picture", "图片")) and not flags["has_image"] else 0, "unused_picture_slot")
        add(-3 if _has_phrase(name, ("comparison", "比较")) else 0, "comparison_penalty")
    return score, explanations


def choose_layout(audit: dict, slide: dict) -> dict:
    """Select a target layout deterministically and explain every fallback."""
    layouts = audit.get("layouts", [])
    if not layouts:
        raise TLInputError("target presentation exposes no slide layouts")
    hint = slide.get("layout_hint")
    master_hint = slide.get("master_hint")
    requested = hint
    warnings: list[dict] = []
    candidates = list(layouts)
    master_reason = None

    def _master_match(layout, wanted) -> bool:
        if wanted is None:
            return True
        if isinstance(wanted, bool):
            return False
        if isinstance(wanted, (int, float)):
            return layout.get("master_order") == int(wanted)
        return str(wanted).casefold() in ((layout.get("master_name") or "").casefold(),)

    hint_master = hint.get("master") if isinstance(hint, dict) else None
    use_master = hint_master if hint_master is not None else master_hint
    if use_master is not None:
        filtered = [l for l in candidates if _master_match(l, use_master)]
        if filtered:
            candidates = filtered
            master_reason = "master_hint_%s" % use_master
        else:
            warnings.append({"code": "master_hint_not_found", "severity": "warning",
                             "message": "master hint %r not found; searched all masters" % use_master})
    explicit = None
    if isinstance(hint, dict):
        explicit = hint.get("index", hint.get("name", hint.get("layout")))
        if "master" in hint and "master" not in slide:
            pass
    elif hint is not None:
        explicit = hint
    if isinstance(explicit, bool):
        explicit = None
    if explicit is not None:
        chosen = None
        if isinstance(explicit, int):
            pool = candidates if use_master is not None and len(candidates) < len(layouts) else layouts
            if 0 <= explicit < len(pool):
                chosen = pool[explicit]
                return {"index": chosen["order"], "layout": chosen, "requested": requested,
                        "reason": "explicit_layout_index", "warnings": warnings,
                        "master_filter": master_reason}
        elif isinstance(explicit, str):
            exact = [l for l in candidates if (l.get("name") or "").casefold() == explicit.strip().casefold()]
            if not exact:
                exact = [l for l in layouts if (l.get("name") or "").casefold() == explicit.strip().casefold()]
            if exact:
                chosen = sorted(exact, key=lambda l: l["order"])[0]
                return {"index": chosen["order"], "layout": chosen, "requested": requested,
                        "reason": "explicit_layout_name", "warnings": warnings,
                        "master_filter": master_reason}
        warnings.append({
            "code": "layout_not_found", "severity": "warning", "requested": requested,
            "message": "requested layout %r not found; deterministic implicit selection used" % (requested,),
        })
    kind = slide.get("kind") or "content"
    flags = _slide_flags(slide)
    scored = []
    for l in candidates:
        score, why = _layout_score(l, kind, flags)
        scored.append((score, -int(l["order"]), l, why))
    scored.sort(key=lambda x: (x[0], x[1]), reverse=True)
    score, _, chosen, why = scored[0]
    return {
        "index": chosen["order"], "layout": chosen, "requested": requested,
        "reason": ("implicit_kind_" + kind) if requested is None else "implicit_after_layout_missing",
        "score": score, "score_evidence": why, "warnings": warnings,
        "master_filter": master_reason,
        "runner_up": {"name": scored[1][2]["name"], "order": scored[1][2]["order"], "score": scored[1][0]} if len(scored) > 1 else None,
    }


def _hint_matches(ph: dict, hint) -> bool:
    if isinstance(hint, bool) or hint is None:
        return False
    if isinstance(hint, int):
        return ph.get("idx") == hint
    if isinstance(hint, float) and hint.is_integer():
        return ph.get("idx") == int(hint)
    s = str(hint).strip()
    if not s:
        return False
    if re.fullmatch(r"\d+", s):
        return ph.get("idx") == int(s)
    if s.casefold() == (ph.get("name") or "").casefold():
        return True
    raw_type = str(ph.get("type") or "").upper()
    canonical = canonical_ph_type(raw_type)
    wanted = s.upper().replace(" ", "_").replace("-", "_")
    return wanted in (raw_type, canonical) or wanted in ENUM_ALIASES.get(canonical, set()) or wanted in ENUM_ALIASES.get(raw_type, set())


def allocate_elements(elements: list[dict], layout: dict, kind: str) -> tuple[dict, list[dict]]:
    """Assign native placeholders in a deterministic, role-aware order.

    Returns ({uid: allocation}, warnings).  Placeholder geometry is inherited
    from the layout/master audit; each idx is consumed at most once.
    """
    warnings: list[dict] = []
    # python-pptx clones content placeholders onto a new slide but not layout
    # footer/date/slide-number placeholders.  Treat those as free-textbox
    # fallbacks so adapt and independent verify share one deterministic plan.
    placeholders = [dict(p, _available=True) for p in layout.get("placeholders", [])
                    if canonical_ph_type(p.get("type")) not in AUX_TYPES]
    allocations: dict[str, dict] = {}
    if kind == "figure":
        order = sorted(elements, key=lambda e: (
            {"title": 0, "subtitle": 5, "image": 10, "caption": 20, "body": 30,
             "textbox": 40, "footer": 60, "page_number": 70, "date": 80, "header": 90}.get(e["base"], 50), e["order"]))
    else:
        order = sorted(elements, key=lambda e: (ROLE_PRIORITY.get(e["base"], 50), e["order"]))
    for el in order:
        base = el["base"]
        chosen = None
        reason = None
        if base == "textbox":
            allocations[el["uid"]] = {"placeholder": None, "reason": "textbox_role_is_always_free",
                                       "warnings": []}
            continue
        hint = el.get("placeholder")
        if hint is not None:
            for ph in placeholders:
                if ph["_available"] and _hint_matches(ph, hint):
                    chosen, reason = ph, "explicit_placeholder_hint"
                    break
            if chosen is None:
                warnings.append({"code": "placeholder_hint_unavailable", "severity": "warning",
                                 "element_uid": el["uid"], "message":
                                 "placeholder hint %r is absent or already used; role-based fallback applied" % (hint,)})
        candidate_types = list(NATIVE_TYPES_BY_ROLE.get(base, ()))
        if base == "image":
            available_types = {canonical_ph_type(p.get("type")) for p in placeholders}
            # A PICTURE+BODY layout (for example "Picture with Caption") uses
            # its BODY slot for the caption, not for the main figure.  Assign
            # the PICTURE candidate so geometry is right; adapt will then turn
            # it into an honestly-labelled free picture plus renderer warning.
            if "PICTURE" in available_types and "OBJECT" not in available_types:
                candidate_types = ["PICTURE", "BODY"]
        if base == "subtitle" and kind == "section" and "BODY" not in candidate_types:
            candidate_types.append("BODY")
        if chosen is None:
            for wanted_type in candidate_types:
                for ph in placeholders:
                    if not ph["_available"]:
                        continue
                    if canonical_ph_type(ph.get("type")) == wanted_type:
                        chosen, reason = ph, "role_type_match_" + wanted_type
                        break
                if chosen is not None:
                    break
        if chosen is not None:
            chosen["_available"] = False
            chosen_clean = {k: v for k, v in chosen.items() if k != "_available"}
            allocations[el["uid"]] = {"placeholder": chosen_clean, "reason": reason, "warnings": []}
        else:
            reason = "no_compatible_native_placeholder"
            allocations[el["uid"]] = {"placeholder": None, "reason": reason, "warnings": []}
    return allocations, warnings


# ---------------------------------------------------------------------------
# Geometry and typography planning
# ---------------------------------------------------------------------------

def _in_to_emu(inches: float) -> int:
    return int(round(float(inches) * EMU_IN))


def _box_to_inches(box: list[int] | None) -> list[float] | None:
    if not box:
        return None
    return [round(v / EMU_IN, 4) for v in box]


def _union_rect(rects: list[list[int]]) -> list[int] | None:
    if not rects:
        return None
    x = min(r[0] for r in rects)
    y = min(r[1] for r in rects)
    right = max(r[0] + r[2] for r in rects)
    bottom = max(r[1] + r[3] for r in rects)
    return [x, y, right - x, bottom - y]


def _layout_geometry(layout: dict, slide_w: int, slide_h: int, design: dict) -> dict:
    """Derive safe/content/title fallback rectangles from layout geometry."""
    margin = float(design["safe_margin_ratio"])
    safe_left = int(round(slide_w * margin))
    safe_right = slide_w - safe_left
    safe_top = int(round(slide_h * margin))
    safe_bottom = slide_h - safe_top
    phs = [p for p in layout.get("placeholders", []) if p.get("box_emu")]
    active = [p for p in phs if canonical_ph_type(p.get("type")) not in AUX_TYPES]
    if active:
        # Use template placeholder edges to tighten left/right/top, but keep
        # the slide-level bottom margin.  Layouts such as "Title Only" have no
        # content placeholder; their fallback region must still extend to the
        # bottom of the slide's safe area rather than stopping at the title.
        safe_left = min(safe_left, min(p["box_emu"][0] for p in active))
        safe_right = max(safe_right, max(p["box_emu"][0] + p["box_emu"][2] for p in active))
        safe_top = min(safe_top, min(p["box_emu"][1] for p in active))
    # Guard against a malformed layout whose placeholders are off-slide.
    safe_left = max(0, min(safe_left, slide_w - 1))
    safe_right = max(safe_left + 1, min(safe_right, slide_w))
    safe_top = max(0, min(safe_top, slide_h - 1))
    safe_bottom = max(safe_top + 1, min(safe_bottom, slide_h))
    gap = max(_in_to_emu(0.08), int(round(slide_h * 0.012)))
    gap_pt = round(gap / EMU_PT)
    safe_w = safe_right - safe_left
    safe_h = safe_bottom - safe_top
    title_phs = [p for p in active if canonical_ph_type(p.get("type")) in TITLE_TYPES]
    subtitle_phs = [p for p in active if canonical_ph_type(p.get("type")) == "SUBTITLE"]
    content_phs = [p for p in active if canonical_ph_type(p.get("type")) not in TITLE_TYPES | {"SUBTITLE"}]
    title_box = None
    if title_phs:
        title_box = _union_rect([p["box_emu"] for p in title_phs])
    title_h = max(_in_to_emu(0.65), min(_in_to_emu(1.2), int(round(slide_h * 0.15))))
    title_fb = title_box or [safe_left, safe_top, safe_w, min(title_h, safe_h)]
    title_bottom = title_fb[1] + title_fb[3]
    if content_phs:
        content = _union_rect([p["box_emu"] for p in content_phs])
    else:
        y = title_bottom + gap
        if title_box is None:
            y = safe_top + title_fb[3] + gap
        content = [safe_left, y, safe_w, max(_in_to_emu(0.25), safe_bottom - y)]
        if content[3] < _in_to_emu(0.25):
            content = [safe_left, safe_top, safe_w, safe_h]
    subtitle_fb = _union_rect([p["box_emu"] for p in subtitle_phs]) if subtitle_phs else None
    if subtitle_fb is None:
        # A subtitle without a native placeholder occupies the band below title.
        y = title_bottom + gap
        if content_phs:
            subtitle_fb = list(content)
        else:
            h = max(_in_to_emu(0.3), min(_in_to_emu(0.9), safe_bottom - y))
            subtitle_fb = [safe_left, y, safe_w, h]
    aux_band_h = max(_in_to_emu(0.18), min(_in_to_emu(0.3), int(round(slide_h * 0.04))))
    aux_gap = max(_in_to_emu(0.05), int(round(slide_w * 0.008)))
    footer_w = max(_in_to_emu(1.0), int(round(safe_w * 0.52)))
    page_w = max(_in_to_emu(0.7), int(round(safe_w * 0.10)))
    date_w = max(_in_to_emu(0.8), int(round(safe_w * 0.16)))
    return {
        "slide_emu": [slide_w, slide_h], "safe_margin_ratio": margin,
        "safe_rect_emu": [safe_left, safe_top, safe_right - safe_left, safe_bottom - safe_top],
        "gap_emu": gap, "gap_pt": gap_pt, "title_rect_emu": title_fb,
        "subtitle_rect_emu": subtitle_fb, "content_rect_emu": content,
        "footer_rect_emu": [safe_left, max(0, safe_bottom - aux_band_h), footer_w, aux_band_h],
        "page_number_rect_emu": [max(0, safe_right - page_w), max(0, safe_bottom - aux_band_h), page_w, aux_band_h],
        "date_rect_emu": [max(0, safe_right - page_w - date_w - aux_gap), max(0, safe_bottom - aux_band_h), date_w, aux_band_h],
        "header_rect_emu": [safe_left, safe_top, footer_w, aux_band_h],
    }


def _fallback_rect(el: dict, geom: dict) -> list[int]:
    base = el["base"]
    if base == "title":
        return list(geom["title_rect_emu"])
    if base == "subtitle":
        return list(geom["subtitle_rect_emu"])
    if base == "footer":
        return list(geom["footer_rect_emu"])
    if base == "page_number":
        return list(geom["page_number_rect_emu"])
    if base == "date":
        return list(geom["date_rect_emu"])
    if base == "header":
        return list(geom["header_rect_emu"])
    if base == "caption":
        c = geom["content_rect_emu"]
        h = max(_in_to_emu(0.24), int(round(c[3] * 0.22)))
        return [c[0], c[1] + c[3] - h, c[2], h]
    return list(geom["content_rect_emu"])


def _typography(design: dict, family: str) -> dict:
    return design[family]


def _font_ladder(base_pt: float, min_pt: float) -> list[float]:
    base = max(float(min_pt), float(base_pt))
    # Work in half-points, preferring whole-point steps until the minimum.
    current = round(base * 2.0) / 2.0
    minv = round(float(min_pt) * 2.0) / 2.0
    ladder: list[float] = []
    while current > minv + 1e-9:
        ladder.append(current)
        if abs(current - round(current)) < 1e-9 and current - 1.0 > minv:
            current = current - 1.0
        else:
            current = round((current - 0.5) * 2.0) / 2.0
    ladder.append(minv)
    # Deduplicate while preserving order.
    out: list[float] = []
    for v in ladder:
        if not out or abs(v - out[-1]) > 1e-9:
            out.append(v)
    return out


def _scene_paragraphs(el: dict) -> list[dict]:
    if el["base"] == "body":
        return [{"text": item["text"], "level": item.get("level", 0)} for item in el.get("items", [])]
    text = el.get("text", "")
    if el["base"] == "page_number" and text == "auto":
        return [{"text": "0000", "level": 0}]  # four digits are a conservative field-width placeholder
    return [{"text": line, "level": 0} for line in (text.split("\n") if text else [])]


def _level_sizes(base_pt: float, min_pt: float, max_level_in_scene: int) -> list[float]:
    factors = [1.0, 0.88, 0.80, 0.74, 0.70, 0.66, 0.62, 0.60, 0.58]
    out = []
    for level in range(max_level_in_scene + 1):
        out.append(max(float(min_pt), round(base_pt * factors[min(level, len(factors) - 1)] * 2.0) / 2.0))
    return out


def _inherited_font_pt_for_placeholder(layout_obj, ph_meta: dict | None) -> float | None:
    """Read an inherited default size from layout/master text styles.

    This is used only as the starting rung of the size ladder.  The chosen size
    is subsequently written explicitly to runs for deterministic rendering.
    """
    if not ph_meta:
        return None
    wanted_idx = ph_meta.get("idx")
    try:
        layout_ph = None
        for lp in layout_obj.placeholders:
            try:
                if int(lp.placeholder_format.idx) == int(wanted_idx):
                    layout_ph = lp
                    break
            except Exception:
                continue
        def xp_find(el, path):
            try:
                return el.xpath(path)
            except Exception:
                return []
        if layout_ph is not None:
            for path in (".//a:lstStyle/a:lvl1pPr/a:defRPr/@sz", ".//a:p/a:endParaRPr/@sz", ".//a:p/a:r/a:rPr/@sz"):
                values = xp_find(layout_ph._element, path)
                for val in values:
                    try:
                        return int(val) / 100.0
                    except Exception:
                        pass
        master = layout_obj.slide_master
        ph_type = canonical_ph_type(ph_meta.get("type"))
        style_name = "titleStyle" if ph_type in TITLE_TYPES else ("bodyStyle" if ph_type in ("BODY", "OBJECT", "SUBTITLE", "PICTURE", "CHART", "TABLE", "MEDIA_CLIP") else "otherStyle")
        root = master._element
        for val in xp_find(root, "./p:txStyles/p:%s/a:lvl1pPr/a:defRPr/@sz" % style_name):
            try:
                return int(val) / 100.0
            except Exception:
                pass
    except Exception:
        pass
    return None


def _plan_text_element(el: dict, rect: list[int], native_meta: dict | None, family: str,
                       design: dict, layout_obj=None) -> dict:
    """Choose the largest fitting font size on a deterministic ladder."""
    cfg = _typography(design, family)
    paragraphs = _scene_paragraphs(el)
    if el["base"] == "body" and not paragraphs:
        paragraphs = [{"text": "", "level": 0}]
    max_level = max((int(p.get("level", 0)) for p in paragraphs), default=0)
    max_level = min(max_level, int(design["max_level"]), 8)
    inherited = _inherited_font_pt_for_placeholder(layout_obj, native_meta) if native_meta and layout_obj is not None else None
    base_for_ladder = inherited if inherited is not None else float(cfg["preferred_pt"])
    if cfg.get("max_pt") is not None:
        base_for_ladder = min(base_for_ladder, float(cfg["max_pt"]))
    base_for_ladder = max(float(cfg["min_pt"]), float(base_for_ladder))
    if native_meta is None:
        if cfg.get("max_pt") is not None:
            base_for_ladder = min(base_for_ladder, float(cfg["max_pt"]))
        base_for_ladder = max(float(cfg["min_pt"]), base_for_ladder)
    inset_x = _in_to_emu(design["fallback_inset_x_in"]) if native_meta is None else 91440
    inset_y = _in_to_emu(design["fallback_inset_y_in"]) if native_meta is None else 45720
    width_pt = max(1.0, (rect[2] - 2 * inset_x) / EMU_PT)
    height_pt = max(1.0, (rect[3] - 2 * inset_y) / EMU_PT)
    scale = _level_sizes(base_for_ladder, cfg["min_pt"], max_level)
    ladder = _font_ladder(base_for_ladder, cfg["min_pt"])
    trace: list[dict] = []
    selected = None
    best_report = None
    for idx_candidate, base_pt in enumerate(ladder):
        level_sizes = _level_sizes(base_pt, cfg["min_pt"], max_level)
        estimates = []
        for p in paragraphs:
            level = min(int(p.get("level", 0)), max_level)
            font_pt = level_sizes[level]
            space_after = round(font_pt * float(cfg["space_after_ratio"]), 1)
            estimates.append({
                "text": p["text"], "font_pt": font_pt, "level": level,
                "line_spacing": float(cfg["line_spacing"]), "space_after_pt": space_after,
            })
        rep = text_fit_report(estimates, width_pt, height_pt)
        trace.append({"font_pt": round(base_pt, 2), "fits": rep["fits"],
                      "lines": rep["lines"], "estimated_height_pt": rep["estimated_height_pt"]})
        if rep["fits"]:
            selected, best_report = base_pt, rep
            break
        best_report = rep
    if selected is None:
        selected = ladder[-1]
        best_report["fits"] = False
    level_sizes = _level_sizes(selected, cfg["min_pt"], max_level)
    final_estimates = []
    for p in paragraphs:
        level = min(int(p.get("level", 0)), max_level)
        font_pt = level_sizes[level]
        final_estimates.append({
            "text": p["text"], "font_pt": font_pt, "level": level,
            "line_spacing": float(cfg["line_spacing"]),
            "space_after_pt": round(font_pt * float(cfg["space_after_ratio"]), 1),
        })
    final_report = text_fit_report(final_estimates, width_pt, height_pt)
    final_report["fits"] = bool(final_report["fits"])
    origin = "native_placeholder_fallback"
    if native_meta is None:
        origin = "free_textbox_preferred"
    elif inherited is not None and abs(selected - inherited) < 1e-6:
        origin = "template_inherited_size"
    elif inherited is not None:
        origin = "template_inherited_size_shrunk"
    return {
        "family": family, "role": el["base"], "paragraphs": final_estimates,
        "font_pt": round(selected, 2), "level_font_pt": [round(x, 2) for x in level_sizes],
        "inherited_font_pt": round(inherited, 2) if inherited is not None else None,
        "preferred_font_pt": float(cfg["preferred_pt"]), "min_pt": float(cfg["min_pt"]),
        "line_spacing": float(cfg["line_spacing"]), "space_after": "per_paragraph_ratio_%.2f" % cfg["space_after_ratio"],
        "font_origin": origin, "candidate_trace": trace, "fit": final_report,
        "inner_width_pt": round(width_pt, 2), "inner_height_pt": round(height_pt, 2),
        "native_margins_assumed_emu": [inset_x, inset_y] if native_meta is not None else None,
    }


def _caption_band_for(rect: list[int], fallback_caption_text: str, design: dict) -> int:
    cfg = design["caption"]
    font_pt = float(cfg["max_pt"] or cfg["preferred_pt"])
    font_pt = max(float(cfg["min_pt"]), font_pt)
    inner_w = max(1.0, (rect[2] - 2 * _in_to_emu(design["fallback_inset_x_in"])) / EMU_PT)
    lines = 0
    for ln in (fallback_caption_text or "").split("\n"):
        lines += estimated_line_count(ln, inner_w, font_pt)
    lines = max(1, lines)
    band_pt = lines * font_pt * 1.2 * float(cfg["line_spacing"]) + 2 * design["fallback_inset_y_in"] * 72.0 + 1.5
    band_emu = int(round(band_pt * EMU_PT))
    return max(_in_to_emu(0.18), min(band_emu, int(round(rect[3] * float(design["caption_max_fraction"])))))


def plan_geometry(elements: list[dict], allocations: dict, layout: dict, geom: dict,
                  slide_h: int, design: dict) -> tuple[dict, dict, list[dict]]:
    """Compute the rectangle for every element, including caption reservations."""
    warnings: list[dict] = []
    rects: dict[str, list[int]] = {}
    origins: dict[str, str] = {}
    reservations: dict[str, dict] = {}
    by_uid = {el["uid"]: el for el in elements}
    # First pass: every non-caption element.
    for el in elements:
        if el["base"] == "caption":
            continue
        alloc = allocations[el["uid"]]
        ph = alloc.get("placeholder")
        if el.get("box_in") is not None:
            rect = [_in_to_emu(v) for v in el["box_in"]]
            origin = "explicit_box_inches"
        elif ph is not None and ph.get("box_emu"):
            rect = list(ph["box_emu"])
            origin = "native_placeholder_geometry"
        else:
            rect = _fallback_rect(el, geom)
            origin = "fallback_geometry_for_" + el["base"]
        rects[el["uid"]] = rect
        origins[el["uid"]] = origin
    # Caption reservations (one primary free caption anchored to an image/body).
    reservation_done = False
    gap = int(design["caption_gap_pt"] * EMU_PT)
    for el in elements:
        if el["base"] != "caption":
            continue
        alloc = allocations[el["uid"]]
        ph = alloc.get("placeholder")
        if el.get("box_in") is not None:
            rects[el["uid"]] = [_in_to_emu(v) for v in el["box_in"]]
            origins[el["uid"]] = "explicit_box_inches"
            continue
        if ph is not None and ph.get("box_emu"):
            rects[el["uid"]] = list(ph["box_emu"])
            origins[el["uid"]] = "native_placeholder_geometry"
            continue
        if reservation_done:
            warnings.append({"code": "additional_caption_fallback", "severity": "warning",
                             "message": "more than one free caption; later captions use default band and may need explicit boxes",
                             "element_uid": el["uid"]})
            rects[el["uid"]] = _fallback_rect(el, geom)
            origins[el["uid"]] = "fallback_geometry_for_caption"
            continue
        anchor = None
        for candidate in elements:
            if candidate["base"] == "image" and candidate.get("path"):
                anchor = candidate
        if anchor is None:
            for candidate in elements:
                if candidate["base"] == "body" and candidate.get("items"):
                    anchor = candidate
        if anchor is not None:
            ar = list(rects[anchor["uid"]])
            band = _caption_band_for(ar, el.get("text", ""), design)
            remainder = ar[3] - band - gap
            min_anchor = _in_to_emu(0.32)
            if remainder >= min_anchor:
                cap_rect = [ar[0], ar[1] + ar[3] - band, ar[2], band]
                rects[anchor["uid"]] = [ar[0], ar[1], ar[2], remainder]
                origins[anchor["uid"]] = origins[anchor["uid"]] + "+caption_band_reserved"
                rects[el["uid"]] = cap_rect
                origins[el["uid"]] = "fallback_caption_band_reserved_from_" + anchor["uid"]
                reservations[el["uid"]] = {"anchor_uid": anchor["uid"], "band_emu": band, "gap_emu": gap}
                reservation_done = True
            else:
                warnings.append({"code": "caption_band_too_large", "severity": "warning",
                                 "element_uid": el["uid"], "anchor_uid": anchor["uid"],
                                 "message": "anchor box too small to reserve caption band; provide explicit boxes"})
                rects[el["uid"]] = _fallback_rect(el, geom)
                origins[el["uid"]] = "fallback_geometry_for_caption"
        else:
            rects[el["uid"]] = _fallback_rect(el, geom)
            origins[el["uid"]] = "fallback_geometry_for_caption"
    # Guard every rectangle against non-finite or zero geometry.
    slide_w = geom["slide_emu"][0]
    for el in elements:
        r = rects.get(el["uid"])
        if not r or len(r) != 4 or any((not isinstance(v, (int, float)) or not math.isfinite(v)) for v in r):
            raise TLInputError("element %s (%s) has no usable geometry" % (el["uid"], el["base"]))
        if r[2] <= 0 or r[3] <= 0:
            raise TLInputError("element %s (%s) has non-positive box" % (el["uid"], el["base"]))
        if r[0] < 0 or r[1] < 0 or r[0] + r[2] > slide_w + 2 or r[1] + r[3] > slide_h + 2:
            warnings.append({"code": "element_outside_slide", "severity": "warning",
                             "element_uid": el["uid"], "box_emu": list(r),
                             "message": "planned box is outside the slide; explicit box or template layout geometry needs review"})
    return rects, origins, warnings


def _intersection_area(a: list[int], b: list[int]) -> int:
    w = min(a[0] + a[2], b[0] + b[2]) - max(a[0], b[0])
    h = min(a[1] + a[3], b[1] + b[3]) - max(a[1], b[1])
    return max(0, w) * max(0, h)


# ---------------------------------------------------------------------------
# Adaptation (python-pptx + direct OOXML run formatting)
# ---------------------------------------------------------------------------

def _deterministic_pptx_bytes(data: bytes) -> bytes:
    """Normalize ZIP metadata and convert a template main part to a presentation.

    The OOXML payload is otherwise copied byte-for-byte.  Fixed timestamps make
    repeated runs with identical inputs byte-identical, which makes version
    hashes meaningful.
    """
    source = zipfile.ZipFile(io.BytesIO(data), "r")
    output = io.BytesIO()
    template_ct = "application/vnd.openxmlformats-officedocument.presentationml.template.main+xml"
    presentation_ct = "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"
    with source, zipfile.ZipFile(output, "w") as dest:
        for info in source.infolist():
            payload = source.read(info.filename)
            if info.filename == "[Content_Types].xml":
                text = payload.decode("utf-8")
                text = text.replace(template_ct, presentation_ct)
                payload = text.encode("utf-8")
            fixed = zipfile.ZipInfo(info.filename, date_time=(1980, 1, 1, 0, 0, 0))
            fixed.compress_type = info.compress_type if info.compress_type in (zipfile.ZIP_STORED, zipfile.ZIP_DEFLATED) else zipfile.ZIP_DEFLATED
            fixed.create_system = 0
            fixed.external_attr = (0o100644 & 0xFFFF) << 16
            dest.writestr(fixed, payload, compress_type=fixed.compress_type, compresslevel=6 if fixed.compress_type == zipfile.ZIP_DEFLATED else None)
    return output.getvalue()


def _atomic_write_bytes(path: str | os.PathLike, payload: bytes) -> None:
    target = Path(path)
    target.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp = tempfile.mkstemp(prefix=target.name + ".", suffix=".tmp", dir=str(target.parent))
    try:
        with os.fdopen(fd, "wb") as f:
            f.write(payload)
        os.replace(tmp, target)
    finally:
        if os.path.exists(tmp):
            os.unlink(tmp)


def _pptx_layout_objects(prs) -> list:
    result = []
    for master in prs.slide_masters:
        for layout in master.slide_layouts:
            result.append(layout)
    return result


def _map_layouts_to_objects(audit_layouts: list[dict], objects: list, notes_out: list[dict] | None = None) -> dict:
    mapping: dict[int, object] = {}
    used: set[int] = set()
    for entry in audit_layouts:
        idx = entry["order"]
        obj = objects[idx] if idx < len(objects) else None
        if obj is not None and (obj.name or "") == (entry.get("name") or ""):
            mapping[idx] = obj
            used.add(idx)
            continue
        for j, candidate in enumerate(objects):
            if j not in used and (candidate.name or "") == (entry.get("name") or ""):
                mapping[idx] = candidate
                used.add(j)
                if notes_out is not None:
                    notes_out.append({"code": "layout_order_realigned", "severity": "warning",
                                      "message": "python-pptx layout order differed from audit order for %r; matched by name" % entry.get("name")})
                break
    if len(mapping) != len(audit_layouts):
        missing = [e["name"] for e in audit_layouts if e["order"] not in mapping]
        raise TLInputError("cannot map python-pptx layouts to audited target layouts: %s" % missing)
    return mapping


def _reserve_rects_report(rect: list[int]) -> list[float]:
    return _box_to_inches(rect)


def _apply_fallback_rpr(rPr, base: str, mods: dict) -> None:
    """Theme-linked font references and text color for a free textbox run."""
    LET, tqn = mods["LET"], mods["tqn"]
    # A free textbox has no layout/master text style; reference theme tokens.
    solid = LET.SubElement(rPr, tqn("a:solidFill"))
    scheme = LET.SubElement(solid, tqn("a:schemeClr"))
    scheme.set("val", "tx1")
    prefix = "+mj-" if base == "title" else "+mn-"
    # DrawingML names the Latin theme slot "lt" (not "latin"): +mj-lt/+mn-lt.
    for tag, slot in (("latin", "lt"), ("ea", "ea"), ("cs", "cs")):
        node = LET.SubElement(rPr, tqn("a:" + tag))
        node.set("typeface", prefix + slot)


def _apply_bullet_xml(p, level: int, design: dict, mods: dict) -> None:
    LET, tqn = mods["LET"], mods["tqn"]
    pPr = p._p.get_or_add_pPr()
    level = max(0, min(int(level), 8))
    step = _in_to_emu(0.24)
    base = _in_to_emu(0.22)
    pPr.set("lvl", str(level))
    pPr.set("marL", str(base + level * step))
    pPr.set("indent", str(-base))
    bu_font = LET.SubElement(pPr, tqn("a:buFont"))
    bu_font.set("typeface", design["fallback_bullet_font"])
    bu_char = LET.SubElement(pPr, tqn("a:buChar"))
    bu_char.set("char", design["fallback_bullet_char"] if level == 0 else design["fallback_sub_bullet_char"])


def _add_page_number_field(p, font_pt: float, slide_index: int, uid: str,
                           fallback: bool, base: str, design: dict, mods: dict) -> None:
    LET, tqn = mods["LET"], mods["tqn"]
    fld = LET.SubElement(p._p, tqn("a:fld"))
    fld.set("id", "{" + str(uuid.uuid5(uuid.NAMESPACE_URL, "templateline-slide-number/" + uid)).upper() + "}")
    fld.set("type", "slidenum")
    rPr = LET.SubElement(fld, tqn("a:rPr"))
    rPr.set("lang", "en-US")
    rPr.set("sz", str(int(round(float(font_pt) * 100))))
    if fallback:
        _apply_fallback_rpr(rPr, base, mods)
    t = LET.SubElement(fld, tqn("a:t"))
    t.text = str(slide_index)


def _write_text_shape(shape, el: dict, plan: dict, *, fallback: bool, slide_index: int,
                      design: dict, mods: dict) -> dict:
    """Write paragraphs with explicit size/wrap and inherited theme styling."""
    MSO_AUTO_SIZE, Pt, Inches, PP_ALIGN = mods["MSO_AUTO_SIZE"], mods["Pt"], mods["Inches"], mods["PP_ALIGN"]
    tf = shape.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    if fallback:
        tf.margin_left = Inches(float(design["fallback_inset_x_in"]))
        tf.margin_right = Inches(float(design["fallback_inset_x_in"]))
        tf.margin_top = Inches(float(design["fallback_inset_y_in"]))
        tf.margin_bottom = Inches(float(design["fallback_inset_y_in"]))
    paragraphs = plan["paragraphs"]
    # An empty text frame still has one editable paragraph.
    if not paragraphs:
        p = tf.paragraphs[0]
        p.line_spacing = plan["line_spacing"]
        p.space_before = Pt(0)
        p.space_after = Pt(0)
        return {"paragraph_count": 1, "run_count": 0}
    auto_number = el["base"] == "page_number" and el.get("text", "").strip().lower() == "auto"
    base = el["base"]
    count_runs = 0
    for i, est in enumerate(paragraphs):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        level = max(0, min(int(est.get("level", 0)), 8))
        p.level = level
        p.line_spacing = float(plan["line_spacing"])
        p.space_before = Pt(0)
        p.space_after = Pt(est.get("space_after_pt", 0.0) if i < len(paragraphs) - 1 else 0.0)
        if el.get("align"):
            p.alignment = {"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT}[el["align"]]
        if fallback and base == "body":
            _apply_bullet_xml(p, level, design, mods)
        font_pt = float(est["font_pt"])
        if auto_number:
            _add_page_number_field(p, font_pt, slide_index, el["uid"] + "-p%d" % i,
                                   fallback, base, design, mods)
            count_runs += 1
            continue
        run = p.add_run()
        run.text = str(est.get("text", ""))
        run.font.size = Pt(font_pt)
        if fallback:
            _apply_fallback_rpr(run._r.get_or_add_rPr(), base, mods)
        count_runs += 1
    return {"paragraph_count": len(paragraphs), "run_count": count_runs}


def _fit_image_box(rect: list[int], px: tuple[int, int]) -> tuple[list[int], float]:
    pw, ph = px
    if pw <= 0 or ph <= 0:
        raise ValueError("image has non-positive pixel dimensions")
    scale = min(rect[2] / pw, rect[3] / ph)
    fw = max(1, int(round(pw * scale)))
    fh = max(1, int(round(ph * scale)))
    x = rect[0] + (rect[2] - fw) // 2
    y = rect[1] + (rect[3] - fh) // 2
    return [x, y, fw, fh], scale


def _insert_native_picture(ph_shape, slide, image_path: str, mods: dict):
    """Insert into PICTURE or generic content placeholders without cropping.

    python-pptx's public ``insert_picture`` is available for PICTURE
    placeholders.  Generic OBJECT/BODY content placeholders need the same
    supported OOXML placeholder-picture shape; we construct that shape through
    python-pptx's own oxml helper and then fit/reset its geometry explicitly.
    """
    type_name = getattr(ph_shape.placeholder_format.type, "name", str(ph_shape.placeholder_format.type))
    if type_name == "PICTURE":
        return ph_shape.insert_picture(str(image_path))
    # Generic content placeholder: reuse python-pptx's CT_Picture helper.
    image_part, rId = ph_shape.part.get_or_add_image_part(str(image_path))
    desc = image_part.desc if hasattr(image_part, "desc") else ""
    pic_el = mods["CT_Picture"].new_ph_pic(ph_shape.shape_id, ph_shape.name, desc, rId)
    old = ph_shape._element
    pic_el._nvXxPr.nvPr._insert_ph(old.ph)
    old.addprevious(pic_el)
    old.getparent().remove(old)
    from pptx.shapes.placeholder import PlaceholderPicture
    return PlaceholderPicture(pic_el, slide.shapes)


def _resolve_image(path_text: str, spec_dir: Path, assets_root: Path | None) -> tuple[Path, str]:
    p = Path(path_text)
    candidates = []
    if p.is_absolute():
        candidates.append(p)
    else:
        if assets_root is not None:
            candidates.append(assets_root / p)
        candidates.append(spec_dir / p)
    for c in candidates:
        if c.is_file():
            return c, "asset_found"
    return candidates[0], "asset_not_found"


def _missing_image_message(name: str) -> str:
    safe = re.sub(r"[\x00-\x1f]", "", name)[:160]
    return "[Missing image — replace before delivery: %s]" % safe


def _write_missing_image_box(slide, rect: list[int], name: str, design: dict, mods: dict, uid: str) -> dict:
    Inches, Pt, MSO_AUTO_SIZE = mods["Inches"], mods["Pt"], mods["MSO_AUTO_SIZE"]
    shape = slide.shapes.add_textbox(rect[0], rect[1], rect[2], rect[3])
    shape.name = "TL missing " + uid
    tf = shape.text_frame
    tf.clear()
    tf.word_wrap = True
    tf.auto_size = MSO_AUTO_SIZE.NONE
    tf.margin_left = Inches(0.04)
    tf.margin_right = Inches(0.04)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    p = tf.paragraphs[0]
    run = p.add_run()
    run.text = _missing_image_message(name)
    run.font.size = Pt(12)
    _apply_fallback_rpr(run._r.get_or_add_rPr(), "textbox", mods)
    return {"shape_id": int(shape.shape_id), "name": shape.name, "box_emu": rect}


def _semantic_status(errors: list[dict], warnings: list[dict]) -> str:
    if errors:
        return "partial"
    if warnings:
        return "ok_with_warnings"
    return "ok"


def _slide_overlap_findings(elements_report: list[dict]) -> list[dict]:
    findings = []
    visible = [e for e in elements_report if e.get("box_emu") and e.get("role_base") not in ("footer", "page_number", "date", "header")]
    for i in range(len(visible)):
        for j in range(i + 1, len(visible)):
            a, b = visible[i], visible[j]
            area = _intersection_area(a["box_emu"], b["box_emu"])
            smaller = min(a["box_emu"][2] * a["box_emu"][3], b["box_emu"][2] * b["box_emu"][3])
            if area > max(1, int(smaller * 0.035)):
                findings.append({
                    "code": "element_overlap_risk", "severity": "error",
                    "slide_index": a.get("slide_index"), "elements": [a.get("role"), b.get("role")],
                    "overlap_ratio_of_smaller": round(area / smaller, 3),
                    "message": "planned element boxes overlap (%s vs %s); use a two-content layout or explicit boxes" % (a.get("role"), b.get("role")),
                })
    return findings


def adapt_presentation(template_path: str | os.PathLike, raw_spec: dict, spec_path: str | os.PathLike,
                       output_path: str | os.PathLike, *, assets_root: str | os.PathLike | None = None) -> dict:
    """Adapt a normalized spec into a new deck using the target file as base."""
    template = str(template_path)
    spec_file = str(spec_path)
    out = Path(output_path)
    if out.suffix.lower() != ".pptx":
        raise TLInputError("output must end in .pptx")
    if not os.path.isfile(template):
        raise TLInputError("template not found: %s" % template)
    for protected in (template, spec_file):
        if out.exists() and _same_path(out, protected) or Path(os.path.abspath(out)) == Path(os.path.abspath(protected)):
            raise TLInputError("refusing to overwrite an input file: %s" % protected)
    mods = _require_pptx()
    Presentation = mods["Presentation"]
    spec = normalize_spec(raw_spec, source_path=spec_file)
    template_audit = audit_pptx(template)
    if template_audit["summary"]["master_count"] == 0 or template_audit["summary"]["layout_count"] == 0:
        raise TLInputError("target template has no usable slide master/layout")
    try:
        prs = Presentation(template)
    except Exception as exc:
        raise TLInputError("python-pptx cannot open target template: %s" % exc) from exc
    layout_objects = _pptx_layout_objects(prs)
    top_warnings: list[dict] = []
    top_errors: list[dict] = []
    mapping = _map_layouts_to_objects(template_audit["layouts"], layout_objects, top_warnings)
    slide_w, slide_h = int(prs.slide_width), int(prs.slide_height)
    if slide_w <= 0 or slide_h <= 0:
        raise TLInputError("target template has invalid slide size")
    design = spec["design"]
    assets_dir = Path(assets_root).resolve() if assets_root is not None else None
    spec_dir = Path(spec_file).resolve().parent
    # Remove template sample slides from the in-memory copy; masters/layouts/themes stay.
    sld_id_list = prs.slides._sldIdLst
    removed_sample_slides = len(list(sld_id_list))
    rid_attr = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
    for sld_id in list(sld_id_list):
        rid = sld_id.get(rid_attr)
        if rid:
            prs.part.drop_rel(rid)
        sld_id_list.remove(sld_id)

    slide_reports: list[dict] = []
    for slide_spec in spec["slides"]:
        si = slide_spec["index"]
        elements = slide_spec["elements"]
        kind = slide_spec["kind"]
        selection = choose_layout(template_audit, slide_spec)
        layout_entry = selection["layout"]
        layout_obj = mapping[layout_entry["order"]]
        slide_warnings: list[dict] = []
        slide_errors: list[dict] = []
        for w in selection["warnings"]:
            slide_warnings.append(dict(w, slide_index=si))
        picture_layout_phs = [p for p in layout_entry.get("placeholders", [])
                              if canonical_ph_type(p.get("type")) == "PICTURE"]
        if picture_layout_phs:
            slide_warnings.append({
                "code": "picture_placeholder_layout_renderer_risk", "severity": "warning",
                "slide_index": si,
                "placeholders": [{"idx": p.get("idx"), "name": p.get("name")} for p in picture_layout_phs],
                "message": "chosen layout contains PICTURE-type placeholder(s); some renderers (observed: LibreOffice) can leave a ghost prompt even when a free/native picture is present. Prefer an OBJECT/BODY content layout and inspect the real render.",
            })
        allocations, alloc_warnings = allocate_elements(elements, layout_entry, kind)
        for w in alloc_warnings:
            slide_warnings.append(dict(w, slide_index=si))
        geom = _layout_geometry(layout_entry, slide_w, slide_h, design)
        geom["gap_pt"] = geom["gap_emu"] / EMU_PT
        rects, origins, geo_warnings = plan_geometry(elements, allocations, layout_entry, geom, slide_h, design)
        for w in geo_warnings:
            slide_warnings.append(dict(w, slide_index=si))

        cur_slide = prs.slides.add_slide(layout_obj)
        actual_by_idx = {}
        for ph in cur_slide.placeholders:
            try:
                actual_by_idx[int(ph.placeholder_format.idx)] = ph
            except Exception:
                continue
        # The layout metadata is the allocation source.  If a placeholder was
        # not cloned by python-pptx, honestly fall back to a textbox instead.
        for el in elements:
            alloc = allocations[el["uid"]]
            meta = alloc.get("placeholder")
            if meta is None:
                continue
            actual = actual_by_idx.get(int(meta["idx"]))
            if actual is None:
                alloc["placeholder"] = None
                alloc["reason"] = "placeholder_not_cloned_by_engine"
                slide_warnings.append({
                    "code": "placeholder_not_cloned", "severity": "warning", "slide_index": si,
                    "element_uid": el["uid"], "placeholder_idx": meta["idx"],
                    "message": "layout declares placeholder idx=%s but the slide did not clone it; used deterministic textbox fallback" % meta["idx"],
                })
            else:
                alloc["_actual"] = actual
        element_reports: list[dict] = []
        ordered_elements = sorted(elements, key=lambda e: (ROLE_PRIORITY.get(e["base"], 50), e["order"]))
        for el in ordered_elements:
            alloc = allocations[el["uid"]]
            ph_meta = alloc.get("placeholder")
            actual_ph = alloc.get("_actual")
            rect = list(rects[el["uid"]])
            origin = origins[el["uid"]]
            base = el["base"]
            family = ROLE_FAMILY[base]
            is_fallback = ph_meta is None
            placement = "textbox_fallback"
            actual_shape_id = None
            actual_name = None
            fit_result = None
            element_warnings: list[dict] = []
            element_errors: list[dict] = []
            if base != "image":
                if is_fallback:
                    shape = cur_slide.shapes.add_textbox(rect[0], rect[1], rect[2], rect[3])
                    shape.name = "TL %s %s" % (base, el["uid"])
                    placement = "textbox_fallback"
                else:
                    shape = actual_ph
                    placement = "native_placeholder"
                    orig_box = ph_meta.get("box_emu")
                    if orig_box and [int(v) for v in orig_box] != rect:
                        shape.left = mods["Emu"](rect[0]); shape.top = mods["Emu"](rect[1])
                        shape.width = mods["Emu"](rect[2]); shape.height = mods["Emu"](rect[3])
                text_plan = _plan_text_element(el, rect, ph_meta, family, design, layout_obj if not is_fallback else None)
                write_info = _write_text_shape(shape, el, text_plan, fallback=is_fallback,
                                               slide_index=si, design=design, mods=mods)
                actual_shape_id, actual_name = int(shape.shape_id), shape.name
                fit_result = text_plan["fit"]
                if not fit_result["fits"]:
                    err = {"code": "text_overflow_risk", "severity": "error", "slide_index": si,
                           "element_uid": el["uid"], "message":
                           "%s does not fit at min %.1fpt; shorten/restructure or give a larger explicit box" % (base, float(text_plan["min_pt"])),
                           "fit": fit_result}
                    element_errors.append(err)
                element_reports.append({
                    "slide_index": si, "uid": el["uid"], "role": base, "role_base": base,
                    "text": el.get("text", ""), "paragraphs": [p["text"] for p in text_plan["paragraphs"]],
                    "box_emu": rect, "box_in": _reserve_rects_report(rect), "box_origin": origin,
                    "placement": placement, "native_placeholder": not is_fallback,
                    "placeholder_hint": el.get("placeholder"),
                    "placeholder": ({"idx": ph_meta.get("idx"), "type": ph_meta.get("type"),
                                     "canonical_type": canonical_ph_type(ph_meta.get("type")),
                                     "name": ph_meta.get("name")} if ph_meta else None),
                    "allocation_reason": alloc.get("reason"),
                    "shape_id": actual_shape_id, "shape_name": actual_name,
                    "font_pt": text_plan["font_pt"], "level_font_pt": text_plan["level_font_pt"],
                    "inherited_font_pt": text_plan["inherited_font_pt"],
                    "preferred_font_pt": text_plan["preferred_font_pt"],
                    "font_origin": text_plan["font_origin"],
                    "font_family_mode": "theme_inherited_through_native_placeholder" if not is_fallback else "theme_reference_tokens_on_free_textbox",
                    "line_spacing": text_plan["line_spacing"],
                    "space_after": text_plan["space_after"],
                    "font_size_candidates": text_plan["candidate_trace"],
                    "text_fit": fit_result, "write": write_info,
                    "warnings": element_warnings, "errors": element_errors,
                })
            else:
                image_path, resolve_status = _resolve_image(el.get("path", ""), spec_dir, assets_dir)
                error_reason = None
                px = None
                if resolve_status != "asset_found":
                    error_reason = "missing_image_asset"
                else:
                    try:
                        data = image_path.read_bytes()
                        px = _image_dimensions(data)
                        if not px or px[0] <= 0 or px[1] <= 0:
                            error_reason = "unreadable_image_dimensions"
                    except Exception as exc:
                        error_reason = "unreadable_image_asset: %s" % exc
                if error_reason is None:
                    try:
                        pic_mods = mods
                        # Validate by loading the image relationship first through
                        # the native path; failures fall back to a visible box.
                        fit_box, scale = _fit_image_box(rect, px)
                        candidate_type = canonical_ph_type(ph_meta.get("type")) if ph_meta else None
                        used_native = False
                        removed_candidate = None
                        if actual_ph is not None and candidate_type == "PICTURE":
                            # PICTURE placeholders leave a ghost prompt under
                            # LibreOffice even after public insert_picture.  Do not
                            # claim a native picture placeholder in that case.
                            removed_candidate = ph_meta
                            old_el = actual_ph._element
                            old_el.getparent().remove(old_el)
                            actual_ph = None
                            element_warnings.append({
                                "code": "picture_placeholder_unused_for_renderer_compat",
                                "severity": "warning", "slide_index": si, "element_uid": el["uid"],
                                "message": "PICTURE-type placeholder was removed and the picture is an editable free shape; generic OBJECT/BODY placeholders are preferred because LibreOffice may ghost PICTURE prompts",
                            })
                        if actual_ph is not None and candidate_type in ("OBJECT", "BODY"):
                            try:
                                pic = _insert_native_picture(actual_ph, cur_slide, str(image_path), pic_mods)
                                placement = "native_picture_placeholder"
                                used_native = True
                            except Exception as exc:
                                element_warnings.append({
                                    "code": "native_picture_insert_failed", "severity": "warning",
                                    "slide_index": si, "element_uid": el["uid"],
                                    "message": "native placeholder picture insert failed (%s); placed an editable free picture" % exc,
                                })
                                old_el = actual_ph._element
                                if old_el.getparent() is not None:
                                    old_el.getparent().remove(old_el)
                                removed_candidate = ph_meta
                                pic = cur_slide.shapes.add_picture(str(image_path), fit_box[0], fit_box[1], fit_box[2], fit_box[3])
                                placement = "picture_fallback"
                                actual_ph = None
                        else:
                            pic = cur_slide.shapes.add_picture(str(image_path), fit_box[0], fit_box[1], fit_box[2], fit_box[3])
                            placement = "picture_fallback" if actual_ph is None else placement
                        # Never stretch and never crop: reset any framework crop,
                        # then apply a centered contain fit.
                        pic.crop_left = 0.0; pic.crop_right = 0.0
                        pic.crop_top = 0.0; pic.crop_bottom = 0.0
                        pic.left = mods["Emu"](fit_box[0]); pic.top = mods["Emu"](fit_box[1])
                        pic.width = mods["Emu"](fit_box[2]); pic.height = mods["Emu"](fit_box[3])
                        actual_shape_id, actual_name = int(pic.shape_id), pic.name
                        # The container is `rect`; the visible picture is `fit_box`.
                        element_reports.append({
                            "slide_index": si, "uid": el["uid"], "role": base, "role_base": base,
                            "asset_input": el.get("path"), "asset_resolved": str(image_path.resolve()),
                            "asset_sha256": sha256_bytes(data), "asset_bytes": len(data),
                            "alt": el.get("alt", ""),
                            "box_emu": fit_box, "container_box_emu": rect,
                            "box_in": _reserve_rects_report(fit_box), "box_origin": origin,
                            "placement": placement, "native_placeholder": bool(used_native),
                            "placeholder_hint": el.get("placeholder"),
                            "placeholder": ({"idx": ph_meta.get("idx"), "type": ph_meta.get("type"),
                                             "canonical_type": canonical_ph_type(ph_meta.get("type")),
                                             "name": ph_meta.get("name")} if (used_native and ph_meta) else None),
                            "placeholder_candidate": ({"idx": ph_meta.get("idx"), "type": ph_meta.get("type"),
                                                      "canonical_type": canonical_ph_type(ph_meta.get("type")),
                                                      "name": ph_meta.get("name")} if (ph_meta and not used_native) else None),
                            "removed_placeholder_candidate": bool(removed_candidate),
                            "allocation_reason": alloc.get("reason"),
                            "shape_id": actual_shape_id, "shape_name": actual_name,
                            "image_px": list(px), "image_fit": "contain_centered_no_crop",
                            "scale_emu_per_px": round(scale, 6),
                            "cropped": False, "aspect_distortion_pct": 0.0,
                            "crop": {"left": 0.0, "top": 0.0, "right": 0.0, "bottom": 0.0},
                            "warnings": element_warnings, "errors": element_errors,
                        })
                        for w in element_warnings:
                            slide_warnings.append(w if "slide_index" in w else dict(w, slide_index=si))
                        for e in element_errors:
                            slide_errors.append(e if "slide_index" in e else dict(e, slide_index=si))
                        continue
                    except Exception as exc:
                        error_reason = "picture_insert_failed: %s" % exc
                # Visible, honest partial delivery for a missing/invalid picture.
                missing_name = el.get("alt") or Path(el.get("path", "image")).name or "image"
                missing_shape = _write_missing_image_box(cur_slide, rect, missing_name, design, mods, el["uid"])
                err = {"code": "image_not_placed", "severity": "error", "slide_index": si,
                       "element_uid": el["uid"], "reason": error_reason,
                       "asset_input": el.get("path"),
                       "message": "image could not be placed (%s); an editable missing-image notice was inserted" % error_reason}
                element_errors.append(err)
                element_reports.append({
                    "slide_index": si, "uid": el["uid"], "role": base, "role_base": base,
                    "asset_input": el.get("path"), "asset_resolved": str(image_path),
                    "asset_found": error_reason != "missing_image_asset",
                    "box_emu": rect, "box_in": _reserve_rects_report(rect), "box_origin": origin,
                    "placement": "missing_image_notice_textbox", "native_placeholder": False,
                    "shape_id": missing_shape["shape_id"], "shape_name": missing_shape["name"],
                    "missing_notice": _missing_image_message(missing_name),
                    "warnings": element_warnings, "errors": element_errors,
                })
            for w in element_warnings:
                slide_warnings.append(w if "slide_index" in w else dict(w, slide_index=si))
            for e in element_errors:
                slide_errors.append(e if "slide_index" in e else dict(e, slide_index=si))

        # Notes/evidence are first-class report fields; they are not invented by the tool.
        notes_text = slide_spec.get("notes", "")
        notes_written = False
        if notes_text.strip():
            try:
                cur_slide.notes_slide.notes_text_frame.text = notes_text
                notes_written = True
            except Exception as exc:
                slide_warnings.append({"code": "notes_write_failed", "severity": "warning",
                                       "slide_index": si, "message": "could not write notes: %s" % exc})
        elif design["notes_required"]:
            slide_warnings.append({"code": "missing_notes", "severity": "warning", "slide_index": si,
                                   "message": "speaker notes are empty; add concise spoken guidance"})
        evidence = slide_spec.get("evidence", [])
        if design["evidence_required"] and not evidence:
            slide_errors.append({"code": "missing_evidence", "severity": "error", "slide_index": si,
                                 "message": "slide has no evidence/source locator list"})
        else:
            for ev_i, ev in enumerate(evidence):
                if isinstance(ev, dict) and not any(ev.get(k) for k in ("source", "locator", "ref", "quote", "location")):
                    slide_warnings.append({"code": "evidence_locator_sparse", "severity": "warning",
                                           "slide_index": si, "evidence_index": ev_i,
                                           "message": "evidence object has no source/locator/ref/quote/location field"})
        if slide_spec.get("needs_review") or spec.get("draft"):
            slide_warnings.append({"code": "slide_needs_review", "severity": "warning", "slide_index": si,
                                   "message": "draft/needs_review slide: verify scientific wording and evidence before delivery"})
        overlap = _slide_overlap_findings(element_reports)
        for finding in overlap:
            finding["slide_index"] = si
            slide_errors.append(finding)
        slide_reports.append({
            "index": si, "id": slide_spec["id"], "kind": kind,
            "layout_selection": {
                "requested": selection.get("requested"), "chosen_name": layout_entry.get("name"),
                "chosen_order": layout_entry.get("order"), "chosen_master": layout_entry.get("master_name"),
                "chosen_master_order": layout_entry.get("master_order"),
                "reason": selection.get("reason"), "score": selection.get("score"),
                "score_evidence": selection.get("score_evidence"), "runner_up": selection.get("runner_up"),
                "layout_fingerprint": layout_entry.get("fingerprint"),
                "theme_fingerprint": layout_entry.get("theme_fingerprint"),
            },
            "layout_geometry": {
                "safe_rect_in": _box_to_inches(geom["safe_rect_emu"]),
                "content_rect_in": _box_to_inches(geom["content_rect_emu"]),
                "title_rect_in": _box_to_inches(geom["title_rect_emu"]),
                "gap_pt": _round(geom["gap_pt"], 2),
            },
            "elements": element_reports,
            "evidence": evidence, "claims": slide_spec.get("claims", []),
            "uncertainty": slide_spec.get("uncertainty", []),
            "origin": slide_spec.get("origin"), "needs_review": slide_spec.get("needs_review", False),
            "notes": {"provided": bool(notes_text.strip()), "written": notes_written,
                      "characters": len(notes_text), "text": notes_text},
            "native_element_count": sum(1 for e in element_reports if e.get("native_placeholder")),
            "fallback_element_count": sum(1 for e in element_reports if e.get("role_base") != "image" and not e.get("native_placeholder")),
            "warnings": slide_warnings, "errors": slide_errors,
        })
        top_warnings.extend(slide_warnings)
        top_errors.extend(slide_errors)

    # Save through memory, normalize ZIP timestamps/content type, then replace atomically.
    buf = io.BytesIO()
    try:
        prs.save(buf)
        payload = _deterministic_pptx_bytes(buf.getvalue())
    except Exception as exc:
        raise TLInputError("could not save adapted deck: %s" % exc) from exc
    if out.resolve() == Path(template).resolve() or (out.exists() and _same_path(out, template)):
        raise TLInputError("refusing to overwrite target template: %s" % template)
    _atomic_write_bytes(out, payload)
    output_sha = sha256_bytes(payload)
    report = {
        "tool": {"name": TOOL_NAME, "version": TOOL_VERSION},
        "schema": SCHEMA_ADAPT, "status": _semantic_status(top_errors, top_warnings),
        "generated_at": _now(),
        "inputs": {
            "template": {"path": str(Path(template).resolve()), "sha256": template_audit["input"]["sha256"]},
            "spec": {"path": str(Path(spec_file).resolve()), "sha256": sha256_file(spec_file)},
            "assets_root": str(assets_dir) if assets_dir else None,
        },
        "output": {"path": str(out.resolve()), "sha256": output_sha, "size_bytes": len(payload),
                   "slide_count": len(slide_reports), "format": "pptx",
                   "deterministic_zip": True},
        "spec_summary": {"schema_version": "1.0", "case_id": spec.get("case_id"),
                         "draft": spec.get("draft", False), "slide_count": len(slide_reports),
                         "metadata": spec.get("metadata", {})},
        "design_effective": design,
        "template_summary": {
            "slide_count": template_audit["summary"]["slide_count"],
            "removed_sample_slides": removed_sample_slides,
            "master_count": template_audit["summary"]["master_count"],
            "layout_count": template_audit["summary"]["layout_count"],
            "theme_count": template_audit["summary"]["theme_count"],
            "slide_size_emu": template_audit["presentation"]["slide_size_emu"],
            "slide_size_in": template_audit["presentation"]["slide_size_in"],
            "themes": [{"name": t.get("name"), "path": t.get("path"), "colors": t.get("colors"),
                        "fonts": t.get("fonts"), "fingerprint": t.get("fingerprint")}
                       for t in template_audit.get("themes", [])],
        },
        "layout_catalog": [{"order": l["order"], "layout_index": l["layout_index"], "name": l["name"],
                            "type": l.get("type"), "master_order": l["master_order"],
                            "master_name": l["master_name"], "path": l["path"],
                            "placeholder_counts": l["placeholder_counts"], "fingerprint": l["fingerprint"]}
                           for l in template_audit["layouts"]],
        "slides": slide_reports,
        "warnings": top_warnings, "errors": top_errors,
        "version_record": {
            "tool": "TemplateLine " + TOOL_VERSION,
            "python": sys.version.split()[0],
            "python_pptx": getattr(mods["pptx"], "__version__", "unknown"),
            "input_hashes": {"template": template_audit["input"]["sha256"],
                             "spec": sha256_file(spec_file)},
            "output_hash": output_sha,
            "note": "Hashes identify this run; deterministic_zip makes identical inputs byte-identical in the same runtime.",
        },
    }
    return report


# ---------------------------------------------------------------------------
# Independent verification of an adapted deck
# ---------------------------------------------------------------------------

def _norm_text(text) -> str:
    return re.sub(r"\s+", " ", str(text or "")).strip()


def _compact_text(text) -> str:
    return re.sub(r"\s+", "", str(text or ""))


def _expected_element_text(el: dict, slide_index: int) -> str:
    if el["base"] == "page_number" and el.get("text", "").strip().lower() == "auto":
        return str(slide_index)
    return el.get("text", "")


def _first_title_text(slide_spec: dict) -> str:
    for el in slide_spec["elements"]:
        if el["base"] == "title" and el.get("text", "").strip():
            return el["text"]
    for el in slide_spec["elements"]:
        if el["base"] not in ("image", "page_number", "footer", "date", "header") and el.get("text", "").strip():
            return el["text"]
    return ""


def _add_check(checks: list, check_id: str, ok: bool, severity: str, message: str,
               evidence=None, slide_index=None) -> None:
    entry = {
        "id": check_id, "ok": bool(ok),
        "status": "pass" if ok else ("fail" if severity in ("error", "warning") else "info"),
        "severity": "info" if ok else severity, "message": message,
    }
    if evidence is not None:
        entry["evidence"] = evidence
    if slide_index is not None:
        entry["slide_index"] = slide_index
    checks.append(entry)


def _check_pdf_export(pdf_path: str, normalized_spec: dict, deck_audit: dict, slide_w: int, slide_h: int) -> tuple[list[dict], dict]:
    checks: list[dict] = []
    info: dict = {"checked": False, "path": str(Path(pdf_path).resolve()) if Path(pdf_path).exists() else str(pdf_path)}
    try:
        from pypdf import PdfReader
    except Exception as exc:
        _add_check(checks, "pdf_dependency", False, "warning",
                   "pypdf is not installed; PDF page-count/text checks were not run (%s)" % exc)
        return checks, info
    try:
        reader = PdfReader(str(pdf_path))
        if getattr(reader, "is_encrypted", False):
            try:
                reader.decrypt("")
            except Exception:
                pass
        pages = list(reader.pages)
    except Exception as exc:
        _add_check(checks, "pdf_readable", False, "error", "PDF could not be read: %s" % exc)
        return checks, info
    info["checked"] = True
    info["page_count"] = len(pages)
    try:
        info["producer"] = str(reader.metadata.producer) if reader.metadata and reader.metadata.producer else None
    except Exception:
        info["producer"] = None
    expected_n = len(normalized_spec["slides"])
    _add_check(checks, "pdf_page_count", len(pages) == expected_n, "error",
               "PDF page count %d vs planned %d" % (len(pages), expected_n),
               {"pdf_pages": len(pages), "planned_slides": expected_n})
    aspect_details = []
    aspect_ok = True
    for i, page in enumerate(pages, 1):
        try:
            pw = float(page.mediabox.width)
            ph = float(page.mediabox.height)
            wanted = slide_w / slide_h
            ratio = pw / ph if ph else 0.0
            rel = abs(ratio / wanted - 1.0) if wanted else 1.0
            ok = ph > 0 and rel <= 0.015
            aspect_details.append({"page": i, "mediabox_pt": [round(pw, 2), round(ph, 2)],
                                   "aspect": round(ratio, 5), "slide_aspect": round(wanted, 5),
                                   "relative_error": round(rel, 5), "ok": ok})
            aspect_ok = aspect_ok and ok
        except Exception as exc:
            aspect_details.append({"page": i, "ok": False, "error": str(exc)})
            aspect_ok = False
    _add_check(checks, "pdf_page_aspect", aspect_ok and bool(pages), "error",
               "PDF page boxes preserve the PPTX slide aspect (tolerance 1.5%)",
               {"pages": aspect_details})
    # Text extraction from PDFs is renderer-dependent; absence of a title is
    # a warning for manual/rendered review, not proof of visual mismatch.
    page_texts: list[str] = []
    text_hits = 0
    text_checks = 0
    for i, slide_spec in enumerate(normalized_spec["slides"]):
        title = _first_title_text(slide_spec)
        compact_title = _compact_text(title)
        txt = ""
        if i < len(pages):
            try:
                txt = pages[i].extract_text() or ""
            except Exception as exc:
                txt = ""
        compact_page = _compact_text(txt)
        page_texts.append(txt)
        if compact_title:
            text_checks += 1
            if compact_title in compact_page:
                text_hits += 1
    nonempty_pages = sum(1 for txt in page_texts if _compact_text(txt))
    info["nonempty_text_pages"] = nonempty_pages
    info["title_text_hits"] = text_hits
    info["title_text_checks"] = text_checks
    if pages and nonempty_pages == 0:
        _add_check(checks, "pdf_text_extraction", False, "warning",
                   "PDF has no extractable text (image-only export, outlined glyphs or extraction limit); inspect rendered pages visually",
                   {"pages": len(pages)})
    elif text_checks and text_hits < text_checks:
        _add_check(checks, "pdf_title_text_parity", False, "warning",
                   "extracted PDF text contains %d/%d expected titles; renderer extraction may normalize CJK/Latin text, so inspect the actual pages" % (text_hits, text_checks),
                   {"nonempty_pages": nonempty_pages, "pages": len(pages)})
    else:
        _add_check(checks, "pdf_text_extraction", True, "info",
                   "PDF text extraction found %d/%d expected titles on %d/%d non-empty pages" % (text_hits, text_checks, nonempty_pages, len(pages)),
                   {"nonempty_pages": nonempty_pages, "pages": len(pages)})
    return checks, info


def _check_preview_images(previews_dir: str, slide_count: int) -> tuple[list[dict], dict]:
    checks: list[dict] = []
    directory = Path(previews_dir)
    info: dict = {"checked": False, "directory": str(directory.resolve()) if directory.exists() else str(directory)}
    if not directory.is_dir():
        _add_check(checks, "previews_directory", False, "error",
                   "preview directory does not exist: %s" % previews_dir)
        return checks, info
    files = sorted(p for p in directory.iterdir() if p.is_file() and p.suffix.lower() == ".png")
    info["png_count"] = len(files)
    _add_check(checks, "previews_count", len(files) == slide_count, "error",
               "PNG preview count %d vs planned slides %d" % (len(files), slide_count),
               {"png_files": [p.name for p in files], "planned_slides": slide_count})
    if not files:
        return checks, info
    info["checked"] = True
    pillow = None
    pillow_error = None
    try:
        from PIL import Image, ImageStat
        pillow = (Image, ImageStat)
    except Exception as exc:
        pillow_error = str(exc)
    details = []
    signature_ok = True
    visual_ok = True
    can_visual = pillow is not None
    for p in files:
        d = {"file": p.name, "bytes": p.stat().st_size}
        try:
            with open(p, "rb") as f:
                sig = f.read(24)
            d["png_signature"] = sig[:8] == b"\x89PNG\r\n\x1a\n"
            if d["png_signature"] and len(sig) >= 24:
                d["width"] = int.from_bytes(sig[16:20], "big")
                d["height"] = int.from_bytes(sig[20:24], "big")
            signature_ok = signature_ok and d["png_signature"] and d.get("width", 0) > 0 and d.get("height", 0) > 0
            if d["bytes"] < 500:
                d["visually_nontrivial"] = False
                visual_ok = False
            elif can_visual:
                Image, ImageStat = pillow
                with Image.open(p) as im:
                    im.load()
                    gray = im.convert("L")
                    stat = ImageStat.Stat(gray)
                    stddev = stat.stddev[0] if stat.stddev else 0.0
                    extrema = gray.getextrema()
                    d["stddev_luma"] = round(float(stddev), 3)
                    d["luma_extrema"] = list(extrema)
                    d["visually_nontrivial"] = bool(stddev >= 0.8 and extrema[0] != extrema[1])
                    visual_ok = visual_ok and d["visually_nontrivial"]
        except Exception as exc:
            d["error"] = str(exc)
            signature_ok = False
            visual_ok = False
        details.append(d)
    _add_check(checks, "previews_png_structure", signature_ok, "error",
               "each preview is a readable, non-empty-dimension PNG",
               {"files": details})
    if can_visual:
        _add_check(checks, "previews_nonblank", visual_ok, "error",
                   "each preview has non-trivial luminance variation (heuristic for non-blank pages)",
                   {"files": details})
    else:
        _add_check(checks, "previews_nonblank", False, "warning",
                   "Pillow unavailable (%s); PNG signatures/count checked but non-blank content was not assessed" % pillow_error)
    info["files"] = details
    return checks, info


def verify_presentation(template_path: str | os.PathLike, raw_spec: dict, spec_path: str | os.PathLike,
                        deck_path: str | os.PathLike, *, pdf_path: str | os.PathLike | None = None,
                        previews_dir: str | os.PathLike | None = None,
                        assets_root: str | os.PathLike | None = None,
                        adapt_report_path: str | os.PathLike | None = None,
                        require_render: bool = False, strict: bool = False) -> dict:
    """Re-read target/spec/deck and produce a structured evidence report."""
    checks: list[dict] = []
    per_slide: list[dict] = []
    spec = normalize_spec(raw_spec, source_path=spec_path)
    design = spec["design"]
    template_audit = audit_pptx(template_path)
    deck_audit = audit_pptx(deck_path)
    deck_sha = deck_audit["input"]["sha256"]
    spec_sha = sha256_file(spec_path)
    template_sha = template_audit["input"]["sha256"]
    # --- package/template identity checks ---------------------------------
    _add_check(checks, "deck_opens_as_pptx", True, "error",
               "deck is a readable ZIP/OOXML presentation",
               {"sha256": deck_sha, "size_bytes": deck_audit["input"]["size_bytes"]})
    _add_check(checks, "deck_relationship_integrity", deck_audit["summary"]["diagnostic_errors"] == 0,
               "error", "deck OOXML has no broken internal relationships",
               {"diagnostics": deck_audit["diagnostics"]})
    _add_check(checks, "target_has_native_structure",
               template_audit["summary"]["master_count"] > 0 and template_audit["summary"]["layout_count"] > 0,
               "error", "target exposes at least one slide master and layout",
               {"masters": template_audit["summary"]["master_count"], "layouts": template_audit["summary"]["layout_count"]})
    _add_check(checks, "slide_count", deck_audit["summary"]["slide_count"] == len(spec["slides"]),
               "error", "deck slide count matches the spec",
               {"deck": deck_audit["summary"]["slide_count"], "spec": len(spec["slides"])})
    deck_slides = deck_audit.get("slides", [])
    target_by_fp = {l["fingerprint"]: l for l in template_audit["layouts"]}
    theme_target_by_path = {t.get("path"): t for t in template_audit.get("themes", [])}
    # --- adapt report consistency (optional) ------------------------------
    adapt_info = None
    adapt_report_obj = None
    if adapt_report_path is not None:
        try:
            adapt_report = _load_json(adapt_report_path, "adapt report")
            adapt_report_obj = adapt_report
            adapt_info = {"path": str(Path(adapt_report_path).resolve())}
            out_sha = (adapt_report.get("output") or {}).get("sha256")
            in_tpl = ((adapt_report.get("inputs") or {}).get("template") or {}).get("sha256")
            in_spec = ((adapt_report.get("inputs") or {}).get("spec") or {}).get("sha256")
            ok = adapt_report.get("schema") == SCHEMA_ADAPT and out_sha == deck_sha and in_tpl == template_sha and in_spec == spec_sha
            adapt_info.update({"output_hash_match": out_sha == deck_sha,
                               "template_hash_match": in_tpl == template_sha,
                               "spec_hash_match": in_spec == spec_sha})
            _add_check(checks, "adapt_report_consistency", ok, "error",
                       "adapt report is the TemplateLine v1 report for this exact template, spec and deck hash",
                       adapt_info)
        except Exception as exc:
            adapt_info = {"path": str(adapt_report_path), "error": str(exc)}
            _add_check(checks, "adapt_report_consistency", False, "error",
                       "adapt report could not be validated: %s" % exc, adapt_info)
    # --- global theme-reference check -------------------------------------
    obs = deck_audit.get("observations", {})
    bad_fonts = [f for f in obs.get("explicit_fonts_on_slides", []) if str(f) not in THEME_FONT_TOKENS]
    bad_colors = [c for c in obs.get("explicit_colors_on_slides", []) if not str(c).startswith("scheme:")]
    _add_check(checks, "theme_token_integrity", not bad_fonts and not bad_colors, "error",
               "all explicit run fonts are theme-token references and all explicit run colors are scheme colors",
               {"explicit_fonts": obs.get("explicit_fonts_on_slides", []),
                "explicit_colors": obs.get("explicit_colors_on_slides", []),
                "non_theme_fonts": bad_fonts, "absolute_colors": bad_colors})
    _add_check(checks, "no_template_sample_slides", len(deck_audit.get("slides", [])) == len(spec["slides"]),
               "error", "template sample slides were removed; output contains only planned slides",
               {"output_slides": len(deck_audit.get("slides", [])), "planned": len(spec["slides"])})

    slide_w, slide_h = deck_audit["presentation"]["slide_size_emu"]
    target_theme_by_fp = {t.get("fingerprint"): t for t in template_audit.get("themes", [])}

    for slide_spec in spec["slides"]:
        si = slide_spec["index"]
        prefix = "slide_%02d" % si
        actual_slide = deck_slides[si - 1] if si - 1 < len(deck_slides) else None
        evidence_list: list[dict] = []
        expected_sel = choose_layout(template_audit, slide_spec)
        expected_layout = expected_sel["layout"]
        expected_fp = expected_layout["fingerprint"]
        expected_theme = theme_target_by_path.get(expected_layout.get("theme_path"))
        actual_layout_fp = actual_slide.get("layout_fingerprint") if actual_slide else None
        actual_theme_fp = actual_slide.get("theme_fingerprint") if actual_slide else None
        actual_master_fp = actual_slide.get("master_fingerprint") if actual_slide else None
        lineage_ok = bool(actual_slide and actual_layout_fp == expected_fp and actual_theme_fp == expected_layout.get("theme_fingerprint")
                          and actual_master_fp == expected_layout.get("master_fingerprint"))
        ev_lineage = {
            "expected_layout": {"name": expected_layout["name"], "order": expected_layout["order"],
                                "path": expected_layout["path"], "fingerprint": expected_fp,
                                "master_path": expected_layout["master_path"],
                                "theme_path": expected_layout["theme_path"]},
            "actual_layout": ({"name": actual_slide.get("layout_name"), "path": actual_slide.get("layout_path"),
                               "fingerprint": actual_layout_fp, "theme_fingerprint": actual_theme_fp,
                               "master_fingerprint": actual_master_fp} if actual_slide else None),
            "layout_fingerprint_match": actual_layout_fp == expected_fp,
            "theme_fingerprint_match": actual_theme_fp == expected_layout.get("theme_fingerprint"),
            "master_fingerprint_match": actual_master_fp == expected_layout.get("master_fingerprint"),
        }
        _add_check(checks, prefix + "_layout_lineage", lineage_ok, "error",
                   "slide %d inherits the deterministically selected target layout, master and theme (canonical-XML fingerprints)" % si,
                   ev_lineage, si)
        evidence_list.append({"check": prefix + "_layout_lineage", "ok": lineage_ok, **ev_lineage})
        if expected_theme:
            actual_theme = target_theme_by_fp.get(actual_theme_fp)
            theme_data_ok = bool(actual_theme and actual_theme.get("colors") == expected_theme.get("colors")
                                 and actual_theme.get("fonts") == expected_theme.get("fonts"))
            _add_check(checks, prefix + "_theme_data", theme_data_ok, "error",
                       "slide %d resolves to the target theme's color scheme and major/minor font scheme" % si,
                       {"target_theme": {"name": expected_theme.get("name"), "colors": expected_theme.get("colors"),
                                         "fonts": expected_theme.get("fonts")},
                        "actual_theme_found": bool(actual_theme)}, si)
        if actual_slide is None:
            per_slide.append({"index": si, "id": slide_spec["id"], "present": False})
            continue

        # Expected native/fallback allocation is recomputed from the target layout.
        expected_alloc, _ = allocate_elements(slide_spec["elements"], expected_layout, slide_spec["kind"])
        expected_elements = slide_spec["elements"]
        actual_shapes = list(actual_slide.get("shapes", []))
        used_shape_ids: set[str] = set()
        matched_elements: list[dict] = []
        actual_text_by_norm: dict[str, list[dict]] = {}
        for sh in actual_shapes:
            if sh.get("text", "").strip():
                actual_text_by_norm.setdefault(_norm_text(sh["text"]), []).append(sh)
        expected_text_norms: set[str] = set()
        expected_picture_shas: set[str] = set()
        role_evidence: list[dict] = []
        unplaced_errors = 0
        for el in expected_elements:
            uid, base = el["uid"], el["base"]
            alloc = expected_alloc[uid]
            ph = alloc.get("placeholder")
            expected_text = _expected_element_text(el, si)
            matched = None
            if base == "image":
                expected_path_text = el.get("path", "")
                image_path, resolve_status = _resolve_image(
                    expected_path_text, Path(spec_path).resolve().parent,
                    Path(assets_root).resolve() if assets_root is not None else None)
                found = resolve_status == "asset_found"
                # The current asset on disk is the primary evidence.  A report
                # hash can identify what was used at adapt time, but it must not
                # mask a missing or post-adapt modified source image.
                rep_el = None
                if adapt_report_obj is not None:
                    try:
                        rep_el = next((x for x in adapt_report_obj["slides"][si - 1]["elements"]
                                       if x.get("uid") == uid), None)
                    except Exception:
                        rep_el = None
                report_sha = rep_el.get("asset_sha256") if rep_el else None
                current_sha = None
                if found:
                    try:
                        current_sha = sha256_file(image_path)
                    except Exception:
                        current_sha = None
                expected_sha = current_sha or report_sha
                source_problem = None
                if not found:
                    source_problem = "source image is not available for independent verification: %s" % image_path
                elif current_sha is None:
                    source_problem = "source image exists but could not be hashed: %s" % image_path
                elif report_sha and current_sha != report_sha:
                    source_problem = "source image changed after adapt: current SHA-256 differs from adapt report"
                source_evidence_ok = source_problem is None
                if source_problem:
                    _add_check(checks, prefix + "_image_source_evidence_" + uid, False, "error",
                               source_problem,
                               {"asset": str(image_path), "found": found,
                                "current_sha256": current_sha, "report_sha256": report_sha,
                                "expected_use": "verify must match the current source asset, not only a historical report hash"}, si)
                if expected_sha:
                    expected_picture_shas.add(expected_sha)
                expected_native_image = ph is not None and canonical_ph_type(ph.get("type")) in ("OBJECT", "BODY")
                candidates = ([] if expected_sha is None else
                              [sh for sh in actual_shapes if sh.get("shape_id") not in used_shape_ids
                               and sh.get("kind") == "pic" and sh.get("picture")])
                for sh in candidates:
                    pic = sh.get("picture") or {}
                    if expected_sha and pic.get("media_sha256") != expected_sha:
                        continue
                    ph_actual = sh.get("placeholder")
                    if expected_native_image:
                        if not ph_actual or int(ph_actual.get("idx", -999)) != int(ph.get("idx")):
                            continue
                    else:
                        if ph_actual is not None:
                            continue
                    matched = sh
                    break
                if matched:
                    used_shape_ids.add(matched["shape_id"])
                    pic = matched.get("picture") or {}
                    crop = pic.get("crop") or {}
                    distortion = pic.get("aspect_distortion_pct")
                    no_crop = all(abs(float(v)) < 1e-9 for v in crop.values())
                    ratio_ok = distortion is not None and abs(float(distortion)) <= 1.0
                    geometry_ok = True
                    if matched.get("box_emu"):
                        b = matched["box_emu"]
                        geometry_ok = b[0] >= 0 and b[1] >= 0 and b[0] + b[2] <= slide_w + 2 and b[1] + b[3] <= slide_h + 2
                    expected_native = expected_native_image
                    actual_native = matched.get("placeholder") is not None
                    checks_here = {
                        "asset_sha_match": True, "no_crop": no_crop, "aspect_distortion_pct": distortion,
                        "aspect_ok_1pct": ratio_ok, "within_slide": geometry_ok,
                        "expected_native_placeholder": expected_native, "actual_native_placeholder": actual_native,
                        "source_evidence_ok": source_evidence_ok,
                    }
                    ok = (no_crop and ratio_ok and geometry_ok and expected_native == actual_native and source_evidence_ok)
                    _add_check(checks, prefix + "_image_" + uid, ok, "error",
                               "image %s is editable, inside the slide, uncropped and within 1%% aspect tolerance; SHA matches the source asset" % uid,
                               {"shape_id": matched["shape_id"], "shape_name": matched["name"],
                                "media_path": pic.get("media_path"), "media_sha256": pic.get("media_sha256"),
                                "expected_sha256": expected_sha, "current_asset_sha256": current_sha,
                                "report_asset_sha256": report_sha, "source_asset_found": found,
                                "source_evidence_ok": source_evidence_ok,
                                "box_emu": matched.get("box_emu"),
                                "crop": crop, **checks_here}, si)
                    role_evidence.append({"uid": uid, "role": base, "shape_id": matched["shape_id"],
                                          "expected_native": expected_native, "actual_native": actual_native,
                                          "text_match": True, "asset_sha256": expected_sha,
                                          "aspect_distortion_pct": distortion, "no_crop": no_crop,
                                          "replacement_policy": "contain_no_crop",
                                          "placeholder_candidate": (ph if ph is not None else None)})
                    matched_elements.append({"uid": uid, "role": base, "shape": matched})
                else:
                    unplaced_errors += 1
                    _add_check(checks, prefix + "_image_" + uid, False, "error",
                               "expected image %s could not be matched by native/fallback placement and source SHA" % uid,
                               {"expected_sha256": expected_sha, "expected_native_idx": ph.get("idx") if ph else None,
                                "expected_asset": expected_path_text}, si)
                    role_evidence.append({"uid": uid, "role": base, "matched": False,
                                          "expected_asset": expected_path_text})
                continue
            norm_expected = _norm_text(expected_text)
            expected_text_norms.add(norm_expected)
            for sh in actual_text_by_norm.get(norm_expected, []):
                if sh.get("shape_id") in used_shape_ids:
                    continue
                ph_actual = sh.get("placeholder")
                if ph is not None:
                    if ph_actual is None or int(ph_actual.get("idx", -999)) != int(ph.get("idx")):
                        continue
                else:
                    if ph_actual is not None:
                        continue
                matched = sh
                break
            if matched is None:
                unplaced_errors += 1
                _add_check(checks, prefix + "_element_" + uid, False, "error",
                           "expected %s %r was not found in the expected %s location" % (
                               base, expected_text[:90],
                               ("native placeholder idx=%s" % ph.get("idx")) if ph is not None else "free-text/textbox fallback"),
                           {"expected_text": expected_text, "expected_native": ph is not None,
                            "expected_placeholder": ph}, si)
                role_evidence.append({"uid": uid, "role": base, "matched": False, "expected_text": expected_text,
                                      "expected_native": ph is not None})
                continue
            used_shape_ids.add(matched["shape_id"])
            expected_native = ph is not None
            actual_native = matched.get("placeholder") is not None
            fit = matched.get("heuristic_text_fit") or {}
            fits = fit.get("fits") if fit else None
            sizes = matched.get("explicit_font_sizes_pt") or []
            family = ROLE_FAMILY[base]
            min_allowed = float(design[family]["min_pt"])
            size_ok = bool(sizes) and min(sizes) + 0.011 >= min_allowed
            geometry_ok = True
            if matched.get("box_emu"):
                b = matched["box_emu"]
                geometry_ok = b[0] >= 0 and b[1] >= 0 and b[0] + b[2] <= slide_w + 2 and b[1] + b[3] <= slide_h + 2
            else:
                geometry_ok = False
            theme_style_ok = all(str(f) in THEME_FONT_TOKENS for f in matched.get("explicit_fonts", [])) and \
                             all(str(c).startswith("scheme:") for c in matched.get("explicit_colors", []))
            ok = (fits is True) and size_ok and geometry_ok and theme_style_ok and (expected_native == actual_native)
            _add_check(checks, prefix + "_element_" + uid, ok, "error",
                       "%s %r uses the expected native/fallback placement, fits the box at >=%.1fpt, stays in bounds and references theme fonts/colors" % (base, expected_text[:80], min_allowed),
                       {"shape_id": matched["shape_id"], "shape_name": matched["name"],
                        "expected_native": expected_native, "actual_native": actual_native,
                        "placeholder": matched.get("placeholder"), "box_emu": matched.get("box_emu"),
                        "explicit_font_sizes_pt": sizes, "min_allowed_pt": min_allowed,
                        "fit": fit, "geometry_ok": geometry_ok, "theme_style_ok": theme_style_ok,
                        "text": matched.get("text")}, si)
            role_evidence.append({"uid": uid, "role": base, "shape_id": matched["shape_id"],
                                  "expected_native": expected_native, "actual_native": actual_native,
                                  "placeholder": matched.get("placeholder"), "text_match": True,
                                  "font_sizes_pt": sizes, "fits": fits,
                                  "box_emu": matched.get("box_emu")})
            matched_elements.append({"uid": uid, "role": base, "shape": matched})
        # No unexpected text or pictures may remain from a starter/sample deck.
        unexpected = []
        for sh in actual_shapes:
            if sh.get("shape_id") in used_shape_ids:
                continue
            if sh.get("text", "").strip() or (sh.get("kind") == "pic" and sh.get("picture")):
                unexpected.append({"shape_id": sh["shape_id"], "kind": sh["kind"], "name": sh["name"],
                                   "placeholder": sh.get("placeholder"), "text": sh.get("text", "")[:200]})
        _add_check(checks, prefix + "_no_unexpected_content", not unexpected, "error",
                   "slide %d contains no unmatched text or picture shapes (no silent sample/starter residue)" % si,
                   {"unexpected": unexpected, "expected_texts": sorted(expected_text_norms),
                    "expected_picture_shas": sorted(expected_picture_shas)}, si)
        # Overlap check across visible, matched content shapes; aux roles excluded.
        visible_shapes = []
        role_by_shape = {str(m["shape"]["shape_id"]): m["role"] for m in matched_elements}
        for m in matched_elements:
            role = m["role"]
            if role in ("footer", "page_number", "date", "header"):
                continue
            sh = m["shape"]
            if sh.get("box_emu"):
                visible_shapes.append((role, sh["box_emu"], sh["shape_id"]))
        overlaps = []
        for i in range(len(visible_shapes)):
            for j in range(i + 1, len(visible_shapes)):
                ra, ba, sa = visible_shapes[i]
                rb, bb, sb = visible_shapes[j]
                area = _intersection_area(ba, bb)
                smaller = min(ba[2] * ba[3], bb[2] * bb[3])
                if area > max(1, int(smaller * 0.035)):
                    overlaps.append({"roles": [ra, rb], "shape_ids": [sa, sb],
                                     "overlap_ratio_of_smaller": round(area / smaller, 3)})
        _add_check(checks, prefix + "_no_visible_overlap", not overlaps, "error",
                   "slide %d has no overlapping non-auxiliary text/picture boxes" % si,
                   {"overlaps": overlaps}, si)
        # Notes and evidence are compared as stored, not inferred from a label.
        actual_notes = (actual_slide.get("notes") or {}).get("text", "")
        notes_ok = _norm_text(actual_notes) == _norm_text(slide_spec.get("notes", ""))
        _add_check(checks, prefix + "_notes_match", notes_ok, "error",
                   "slide %d notes match the spec text" % si,
                   {"expected_chars": len(slide_spec.get("notes", "")), "actual_chars": len(actual_notes)}, si)
        if design["notes_required"] and not slide_spec.get("notes", "").strip():
            _add_check(checks, prefix + "_notes_present", False, "warning",
                       "slide %d has no speaker notes" % si, None, si)
        evidence = slide_spec.get("evidence", [])
        if design["evidence_required"] and not evidence:
            _add_check(checks, prefix + "_evidence_present", False, "error",
                       "slide %d has no mapping entries for its sources/evidence" % si, None, si)
        elif evidence:
            _add_check(checks, prefix + "_evidence_present", True, "info",
                       "slide %d has %d evidence mapping entr%s" % (si, len(evidence), "y" if len(evidence) == 1 else "ies"),
                       {"evidence_count": len(evidence)}, si)
            for e_i, ev in enumerate(evidence):
                if isinstance(ev, dict) and not any(ev.get(k) for k in ("source", "locator", "ref", "quote", "location")):
                    _add_check(checks, prefix + "_evidence_%d_specific" % e_i, False, "warning",
                               "evidence entry %d has no source/locator/ref/quote/location" % e_i, {"entry": ev}, si)
        if slide_spec.get("needs_review") or spec.get("draft"):
            _add_check(checks, prefix + "_draft_review", False, "warning",
                       "slide %d is marked draft/needs_review; evidence and scientific precision still require Agent review" % si, None, si)
        per_slide.append({
            "index": si, "id": slide_spec["id"], "present": True,
            "expected_layout": expected_sel["layout"]["name"], "actual_layout": actual_slide.get("layout_name"),
            "lineage": ev_lineage,
            "native_count": sum(1 for r in role_evidence if r.get("actual_native")),
            "fallback_count": sum(1 for r in role_evidence if r.get("matched", True) and not r.get("actual_native")),
            "elements": role_evidence,
            "unplaced_count": unplaced_errors,
            "evidence_count": len(evidence), "notes_present": bool(actual_notes.strip()),
            "notes_match": notes_ok,
        })
    # --- export/preview checks --------------------------------------------
    render_info = {"pdf": None, "previews": None}
    rendered_checked = False
    if pdf_path is not None:
        pdf_checks, pdf_info = _check_pdf_export(str(pdf_path), spec, deck_audit, slide_w, slide_h)
        checks.extend(pdf_checks)
        render_info["pdf"] = pdf_info
        rendered_checked = rendered_checked or bool(pdf_info.get("checked"))
    if previews_dir is not None:
        pv_checks, pv_info = _check_preview_images(str(previews_dir), len(spec["slides"]))
        checks.extend(pv_checks)
        render_info["previews"] = pv_info
        rendered_checked = rendered_checked or bool(pv_info.get("checked"))
    if not pdf_path and not previews_dir:
        checks.append({"id": "render_artifacts_not_checked", "ok": not require_render,
                       "status": "fail" if require_render else "info", "severity": "error" if require_render else "info",
                       "message": "No PDF or PNG preview directory was supplied; visual/export parity was NOT checked by this run."})
        if require_render:
            _add_check(checks, "render_required_but_missing", False, "error",
                       "--require-render was set but neither --pdf nor --previews-dir was supplied")
    if require_render and not rendered_checked:
        _add_check(checks, "render_required_but_not_verified", False, "error",
                   "--require-render was set, but neither a PDF nor a preview directory was successfully inspected by verify",
                   {"pdf_checked": bool((render_info.get("pdf") or {}).get("checked")),
                    "previews_checked": bool((render_info.get("previews") or {}).get("checked")),
                    "pdf_input_supplied": pdf_path is not None,
                    "previews_input_supplied": previews_dir is not None})
    failed_errors = [c for c in checks if not c["ok"] and c["severity"] == "error"]
    failed_warnings = [c for c in checks if not c["ok"] and c["severity"] == "warning"]
    status = "failed" if failed_errors else ("passed_with_warnings" if failed_warnings else "passed")
    report = {
        "tool": {"name": TOOL_NAME, "version": TOOL_VERSION},
        "schema": SCHEMA_VERIFY, "status": status, "generated_at": _now(),
        "inputs": {
            "template": {"path": str(Path(template_path).resolve()), "sha256": template_sha},
            "spec": {"path": str(Path(spec_path).resolve()), "sha256": spec_sha},
            "deck": {"path": str(Path(deck_path).resolve()), "sha256": deck_sha},
            "pdf": str(Path(pdf_path).resolve()) if pdf_path else None,
            "previews_dir": str(Path(previews_dir).resolve()) if previews_dir else None,
            "adapt_report": adapt_info,
        },
        "summary": {
            "checks_total": len(checks), "checks_passed": sum(1 for c in checks if c["ok"]),
            "failed_errors": len(failed_errors), "failed_warnings": len(failed_warnings),
            "strict": bool(strict), "rendered_checked": rendered_checked,
            "pdf_checked": render_info["pdf"] is not None,
            "previews_checked": render_info["previews"] is not None,
            "exit_code": 1 if (failed_errors or (strict and failed_warnings)) else 0,
        },
        "checks": checks,
        "per_slide": per_slide,
        "render": render_info,
        "limits": [
            "Template lineage is proven by canonical OOXML part fingerprints plus native placeholder structure, not by a visual impression.",
            "Text fit and overlap are deterministic box heuristics, not glyph raster measurements; the rendered PDF/PNG must be inspected by the Agent.",
            "PDF text extraction and PDF page box checks are structural consistency checks; they do not prove font substitution or visual parity.",
            "Evidence accuracy, scientific claims, uncertainty wording and audience fit require source review by the Agent and are not machine-verified here.",
            "PNG non-blank checks are heuristic only.",
        ],
    }
    return report


# ---------------------------------------------------------------------------
# Bootstrap: audit target/starter and draft a reviewable spec
# ---------------------------------------------------------------------------

_RASTER_EXTS = {".png", ".jpg", ".jpeg", ".gif", ".bmp", ".tif", ".tiff"}


def _box_in_or_none(box_emu) -> list[float] | None:
    if not box_emu or len(box_emu) != 4:
        return None
    return [round(float(v) / EMU_IN, 4) for v in box_emu]


def _draft_from_starter(starter_audit: dict, starter_path: str, out_dir: Path, *,
                        force: bool = False) -> tuple[list[dict], list[dict], list[dict]]:
    """Extract editable text/picture drafts; flag everything not migrated."""
    package = Package(starter_path)
    draft_slides: list[dict] = []
    draft_warnings: list[dict] = []
    extraction_log: list[dict] = []
    stem = re.sub(r"[^A-Za-z0-9._-]+", "-", Path(starter_path).stem).strip("-") or "starter"
    assets_dir = out_dir / "assets"
    planned_writes: list[tuple[Path, bytes]] = []
    for slide in starter_audit.get("slides", []):
        si = slide["index"]
        title = ""
        subtitle = ""
        subtitle_seen = False
        bullets: list[dict] = []
        explicit: list[dict] = []
        image_elements: list[dict] = []
        image_number = 0
        slide_warnings: list[dict] = []
        for shape in slide.get("shapes", []):
            kind = shape.get("kind")
            ph = shape.get("placeholder")
            ptype = canonical_ph_type(ph.get("type")) if ph else None
            text = (shape.get("text") or "").strip()
            if kind == "pic":
                pic = shape.get("picture") or {}
                media_path = pic.get("media_path")
                if not media_path or not pic.get("media_exists"):
                    slide_warnings.append({"code": "starter_picture_media_missing", "slide_index": si,
                                           "shape_id": shape.get("shape_id"),
                                           "message": "a starter picture has no readable embedded media"})
                    continue
                image_number += 1
                ext = Path(media_path).suffix.lower()
                if ext not in _RASTER_EXTS:
                    slide_warnings.append({"code": "starter_picture_format_needs_review", "slide_index": si,
                                           "shape_id": shape.get("shape_id"), "media_path": media_path,
                                           "message": "starter image format %s is exported for review but python-pptx may not insert it; provide a PNG/JPEG rendition if needed" % (ext or "?")})
                filename = "%s-s%02d-pic%02d%s" % (stem, si, image_number, ext or ".bin")
                dest = assets_dir / filename
                planned_writes.append((dest, package.read(media_path)))
                image_role = "image" if image_number == 1 else "image_%d" % image_number
                image_elements.append({"role": image_role, "path": "assets/" + filename,
                                       "alt": shape.get("name") or "", "origin_shape_id": shape.get("shape_id")})
                continue
            if kind == "graphicFrame":
                gtype = shape.get("graphic_type") or "graphicFrame"
                slide_warnings.append({"code": "starter_%s_not_migrated" % gtype, "slide_index": si,
                                       "shape_id": shape.get("shape_id"),
                                       "message": "starter %s is not auto-migrated; recreate it natively or supply an image" % gtype})
                continue
            if kind == "grpSp":
                slide_warnings.append({"code": "starter_group_not_migrated", "slide_index": si,
                                       "shape_id": shape.get("shape_id"),
                                       "message": "starter group shape is not traversed/extracted; inspect the original slide"})
                continue
            if not text:
                continue
            if ph is not None:
                if ptype in TITLE_TYPES and not title:
                    title = text
                elif ptype == "SUBTITLE" and not subtitle_seen:
                    subtitle, subtitle_seen = text, True
                elif ptype in ("BODY", "OBJECT"):
                    for p in shape.get("paragraphs", []):
                        if p.get("text", "").strip():
                            bullets.append({"text": p["text"], "level": int(p.get("level", 0))})
                elif ptype == "FOOTER":
                    explicit.append({"role": "footer", "text": text, "origin_shape_id": shape.get("shape_id")})
                elif ptype == "HEADER":
                    explicit.append({"role": "header", "text": text, "origin_shape_id": shape.get("shape_id")})
                elif ptype in ("DATE", "SLIDE_NUMBER"):
                    slide_warnings.append({"code": "starter_auxiliary_field_not_migrated", "slide_index": si,
                                           "shape_id": shape.get("shape_id"), "placeholder_type": ptype,
                                           "message": "starter date/slide-number field is not copied; use TemplateLine page_number/date options"})
                elif text:
                    box = _box_in_or_none(shape.get("box_emu"))
                    obj = {"role": "textbox", "text": text, "origin_shape_id": shape.get("shape_id")}
                    if box:
                        obj["box"] = box
                    explicit.append(obj)
            else:
                box = _box_in_or_none(shape.get("box_emu"))
                obj = {"role": "textbox", "text": text, "origin_shape_id": shape.get("shape_id")}
                if box:
                    obj["box"] = box
                explicit.append(obj)
        layout_name = (slide.get("layout_name") or "").casefold()
        title_l = title.casefold()
        if si == 1 and (title or subtitle):
            kind = "cover"
        elif _has_phrase(layout_name, ("section header", "章节", "分节", "过渡")) or (
            title and not bullets and not image_elements and si > 1 and si < len(starter_audit.get("slides", []))
        ):
            kind = "section"
        elif image_elements and not bullets:
            kind = "figure"
        elif si == len(starter_audit.get("slides", [])) and _has_phrase(title_l, ("thank", "谢谢", "致谢", "结束", "q&a", "问答")):
            kind = "closing"
        else:
            kind = "content"
        spec_slide = {
            "id": "s%02d" % si, "kind": kind,
            "title": title, "subtitle": subtitle, "bullets": bullets,
            "images": image_elements, "elements": explicit,
            "notes": (slide.get("notes") or {}).get("text", ""),
            "evidence": [],
            "needs_review": True,
            "origin": {"type": "starter_extract", "starter_slide_index": si,
                       "old_layout": slide.get("layout_name"), "old_layout_path": slide.get("layout_path"),
                       "old_slide_sha256": sha256_bytes(json.dumps(
                           {"text": [s.get("text") for s in slide.get("shapes", [])],
                            "notes": (slide.get("notes") or {}).get("text")}, ensure_ascii=False).encode("utf-8"))},
        }
        # Do not emit empty convenience fields; normalize_spec handles them,
        # but a clean draft is easier for an Agent to curate.
        if not title:
            spec_slide.pop("title", None)
        if not subtitle:
            spec_slide.pop("subtitle", None)
        if not bullets:
            spec_slide.pop("bullets", None)
        if not image_elements:
            spec_slide.pop("images", None)
        if not explicit:
            spec_slide.pop("elements", None)
        draft_slides.append(spec_slide)
        for w in slide_warnings:
            w.setdefault("slide_index", si)
            draft_warnings.append(w)
        extraction_log.append({"starter_slide_index": si, "kind": kind,
                               "text_shapes_extracted": sum(1 for s in slide.get("shapes", []) if s.get("text")),
                               "pictures_extracted": image_number, "warnings": len(slide_warnings)})
    # Check asset filename collisions before writing anything.
    for dest, _ in planned_writes:
        if dest.exists() and not force:
            raise TLInputError("bootstrap asset already exists (use --force to replace generated drafts): %s" % dest)
    for dest, payload in planned_writes:
        dest.parent.mkdir(parents=True, exist_ok=True)
        _atomic_write_bytes(dest, payload)
    package.close()
    return draft_slides, draft_warnings, extraction_log


def bootstrap_workspace(template_path: str | os.PathLike, out_dir: str | os.PathLike, *,
                        starter_path: str | os.PathLike | None = None,
                        case_path: str | os.PathLike | None = None,
                        force: bool = False) -> dict:
    """Create audit evidence and a clearly marked draft spec in the work dir."""
    template = str(template_path)
    out = Path(out_dir)
    if not os.path.isfile(template):
        raise TLInputError("template not found: %s" % template)
    template_audit = audit_pptx(template)
    if template_audit["summary"]["layout_count"] == 0:
        raise TLInputError("target has no slide layouts")
    stem = re.sub(r"[^A-Za-z0-9._-]+", "-", Path(template).stem).strip("-") or "template"
    starter_stem = re.sub(r"[^A-Za-z0-9._-]+", "-", Path(starter_path).stem).strip("-") if starter_path else None
    audit_target_path = out / (stem + ".template.audit.json")
    starter_audit_path = out / ((starter_stem or "starter") + ".starter.audit.json") if starter_path else None
    draft_path = out / "deck_spec.draft.json"
    summary_path = out / (stem + ".bootstrap.json")
    check_paths = [audit_target_path, draft_path, summary_path]
    if starter_audit_path:
        check_paths.append(starter_audit_path)
    for p in check_paths:
        if p.exists() and not force:
            raise TLInputError("bootstrap output exists (choose a fresh --out or pass --force): %s" % p)
    if starter_path and not os.path.isfile(str(starter_path)):
        raise TLInputError("starter deck not found: %s" % starter_path)
    starter_audit = audit_pptx(starter_path) if starter_path else None
    case = _load_json(case_path, "case file") if case_path else None
    if case is not None and not isinstance(case, dict):
        raise TLInputError("case file must contain a JSON object")
    case_id = case.get("case_id") if isinstance(case, dict) and isinstance(case.get("case_id"), (str, int)) and not isinstance(case.get("case_id"), bool) else None
    draft_warnings: list[dict] = []
    extraction_log: list[dict] = []
    out.mkdir(parents=True, exist_ok=True)
    _json_write(audit_target_path, template_audit)
    if starter_audit is not None and starter_audit_path is not None:
        _json_write(starter_audit_path, starter_audit)
        draft_slides, draft_warnings, extraction_log = _draft_from_starter(
            starter_audit, str(starter_path), out, force=force)
    else:
        draft_slides = []
        draft_warnings.append({"code": "no_starter_content_extracted", "severity": "info",
                               "message": "No --starter was supplied; author slides from the actual task materials before adapt."})
    draft = {"schema_version": "1.0", "draft": True, "case_id": case_id,
             "slides": draft_slides,
             "design": {"auto_page_numbers": False}}
    _json_write(draft_path, draft)
    summary = {
        "tool": {"name": TOOL_NAME, "version": TOOL_VERSION},
        "schema": SCHEMA_BOOTSTRAP, "generated_at": _now(), "status": "draft_needs_curation",
        "inputs": {"template": str(Path(template).resolve()), "starter": str(Path(starter_path).resolve()) if starter_path else None,
                   "case": str(Path(case_path).resolve()) if case_path else None},
        "artifacts": {
            "template_audit": str(audit_target_path.resolve()),
            "starter_audit": str(starter_audit_path.resolve()) if starter_audit_path else None,
            "draft_spec": str(draft_path.resolve()),
        },
        "template_summary": template_audit["summary"],
        "starter_summary": starter_audit["summary"] if starter_audit else None,
        "draft_slide_count": len(draft_slides), "draft_has_case_id": case_id is not None,
        "extraction_log": extraction_log,
        "warnings": draft_warnings,
        "next": "Read actual materials. Curate the draft (text, evidence, notes, boxes); draft output is NOT a deliverable.",
    }
    _json_write(summary_path, summary)
    summary["artifacts"]["bootstrap_summary"] = str(summary_path.resolve())
    return summary


# ---------------------------------------------------------------------------
# CLI
# ---------------------------------------------------------------------------

def _dependency_versions() -> dict:
    result = {"python": sys.version.split()[0], "python_pptx": None, "lxml": None, "Pillow": None, "pypdf": None}
    for label, module in (("python_pptx", "pptx"), ("lxml", "lxml"), ("Pillow", "PIL"), ("pypdf", "pypdf")):
        try:
            m = __import__(module)
            result[label] = getattr(m, "__version__", "available")
        except Exception:
            result[label] = None
    return result


def _print_json(data) -> None:
    # ASCII escapes avoid console-codepage failures while keeping the JSON lossless.
    print(json.dumps(data, ensure_ascii=True, indent=2))


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="templateline",
        description="TemplateLine — native OOXML template lineage and deterministic slide adaptation.")
    sub = p.add_subparsers(dest="command", required=True)
    a = sub.add_parser("audit", help="Deep OOXML audit of a .pptx; standard library only")
    a.add_argument("--input", required=True)
    a.add_argument("--out", help="Write the full audit JSON here; stdout becomes a compact summary")
    v = sub.add_parser("version", help="Show tool version and optional runtime capabilities")
    v.add_argument("--json", action="store_true", help="Machine-readable JSON (default)")
    b = sub.add_parser("bootstrap", help="Audit target, optionally extract a starter draft; no content invention")
    b.add_argument("--template", required=True)
    b.add_argument("--out", required=True, help="Work directory for audit evidence, draft spec and extracted assets")
    b.add_argument("--starter", help="Optional starting deck to extract into a reviewable target-agnostic draft")
    b.add_argument("--case", help="Optional case.json; only its case_id is carried into the draft")
    b.add_argument("--force", action="store_true", help="Replace generated draft files with the same names")
    d = sub.add_parser("adapt", help="Adapt a curated JSON spec using the target template as the native base")
    d.add_argument("--template", required=True)
    d.add_argument("--spec", required=True)
    d.add_argument("--out", required=True, help="Output .pptx (atomic; never the template/spec)")
    d.add_argument("--report", help="Write the full adapt report JSON here")
    d.add_argument("--assets-root", help="Directory used first to resolve relative image paths")
    d.add_argument("--strict", action="store_true", help="Exit 3 when warnings or errors remain")
    w = sub.add_parser("verify", help="Independently re-audit deck/template/spec and optional PDF/PNG exports")
    w.add_argument("--template", required=True)
    w.add_argument("--spec", required=True)
    w.add_argument("--deck", required=True)
    w.add_argument("--report", help="Write the full verify report JSON here")
    w.add_argument("--adapt-report", help="Optional adapt report whose hashes must match template/spec/deck")
    w.add_argument("--assets-root", help="Directory used first to resolve relative image paths")
    w.add_argument("--pdf", help="Real PDF exported from the deck; checks page count/aspect/extracted title text")
    w.add_argument("--previews-dir", help="Directory with one PNG per slide; checks count/PNG/non-blank heuristic")
    w.add_argument("--require-render", action="store_true", help="Fail if neither --pdf nor --previews-dir is supplied")
    w.add_argument("--strict", action="store_true", help="Exit 1 on warnings as well as errors")
    return p


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    try:
        if args.command == "version":
            _print_json({"tool": TOOL_NAME, "version": TOOL_VERSION,
                         "dependencies": _dependency_versions(),
                         "stdlib_only_commands": ["audit", "bootstrap"],
                         "pptx_write_command": "adapt", "optional_render_libs": ["pypdf", "Pillow"]})
            return 0
        if args.command == "audit":
            report = audit_pptx(args.input)
            if args.out:
                _json_write(args.out, report)
                _print_json(compact_audit(report))
            else:
                _print_json(report)
            return 0
        if args.command == "bootstrap":
            summary = bootstrap_workspace(args.template, args.out, starter_path=args.starter,
                                          case_path=args.case, force=args.force)
            _print_json(summary)
            return 0
        if args.command == "adapt":
            for protected in (args.template, args.spec):
                if args.report and _same_path(args.report, protected):
                    raise TLInputError("refusing to overwrite an input file with the adapt report: %s" % protected)
            if args.report and _same_path(args.report, args.out):
                raise TLInputError("--report and --out must be different files")
            raw_spec = _load_json(args.spec, "deck spec")
            report = adapt_presentation(args.template, raw_spec, args.spec, args.out,
                                        assets_root=args.assets_root)
            if args.report:
                _json_write(args.report, report)
            summary = {
                "ok": report["status"] != "partial", "status": report["status"],
                "output": report["output"],
                "report_path": str(Path(args.report).resolve()) if args.report else None,
                "summary": {
                    "slides": len(report["slides"]),
                    "warnings": len(report["warnings"]), "errors": len(report["errors"]),
                    "layouts": [{"slide": s["index"], "layout": s["layout_selection"]["chosen_name"],
                                 "reason": s["layout_selection"]["reason"]} for s in report["slides"]],
                    "native_elements": sum(s["native_element_count"] for s in report["slides"]),
                    "fallback_elements": sum(s["fallback_element_count"] for s in report["slides"]),
                },
                "next": "Render the .pptx with an available real renderer, inspect every page, then run verify with --pdf or --previews-dir.",
            }
            _print_json(summary)
            if args.strict and (report["warnings"] or report["errors"]):
                return 3
            return 0
        if args.command == "verify":
            for protected in (args.template, args.spec, args.deck):
                if args.report and _same_path(args.report, protected):
                    raise TLInputError("refusing to overwrite an input file with the verify report: %s" % protected)
            raw_spec = _load_json(args.spec, "deck spec")
            report = verify_presentation(
                args.template, raw_spec, args.spec, args.deck,
                pdf_path=args.pdf, previews_dir=args.previews_dir,
                assets_root=args.assets_root, adapt_report_path=args.adapt_report,
                require_render=args.require_render, strict=args.strict)
            if args.report:
                _json_write(args.report, report)
            failed = [{"id": c["id"], "severity": c["severity"], "message": c["message"]}
                      for c in report["checks"] if not c["ok"] and c["severity"] in ("error", "warning")]
            _print_json({
                "ok": report["summary"]["exit_code"] == 0,
                "status": report["status"], "summary": report["summary"],
                "report_path": str(Path(args.report).resolve()) if args.report else None,
                "failed_checks": failed[:40],
                "next": "If failed, inspect the full report and rendered pages; repair content/spec and rerun adapt + render + verify.",
            })
            return int(report["summary"]["exit_code"])
        raise TLInputError("unknown command")
    except CapabilityError as exc:
        _print_json({"ok": False, "error_type": "capability_missing", "error": str(exc)})
        print(json.dumps({"ok": False, "error_type": "capability_missing", "error": str(exc)}, ensure_ascii=True), file=sys.stderr)
        return 2
    except (TLInputError, AuditError) as exc:
        _print_json({"ok": False, "error_type": "input_error", "error": str(exc)})
        print(json.dumps({"ok": False, "error_type": "input_error", "error": str(exc)}, ensure_ascii=True), file=sys.stderr)
        return 2
    except FileNotFoundError as exc:
        _print_json({"ok": False, "error_type": "file_not_found", "error": str(exc)})
        print(json.dumps({"ok": False, "error_type": "file_not_found", "error": str(exc)}, ensure_ascii=True), file=sys.stderr)
        return 2
    except Exception as exc:
        _print_json({"ok": False, "error_type": "unexpected_error", "exception": type(exc).__name__, "error": str(exc)})
        if os.environ.get("TEMPLATELINE_DEBUG"):
            traceback.print_exc()
        print(json.dumps({"ok": False, "error_type": "unexpected_error", "exception": type(exc).__name__,
                          "error": str(exc)}, ensure_ascii=True), file=sys.stderr)
        return 2


if __name__ == "__main__":
    sys.exit(main())


__all__ = ["main", "audit_pptx", "adapt_presentation", "verify_presentation", "bootstrap_workspace"]
