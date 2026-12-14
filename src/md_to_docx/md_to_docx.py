#!/usr/bin/env python3
# /// script
# requires-python = ">=3.10"
# dependencies = ["python-docx", "pyyaml"]
# ///
"""
Convert onboarding-emails-detail.md to DOCX with proper line break preservation.

Usage:
    uv run md_to_docx.py <input.md> <output.docx>

Uses python-docx for fine-grained control over formatting,
especially preserving line breaks within email body blockquotes.
"""

import argparse
import hashlib
import io
import os
import re
import sys
import unicodedata
import urllib.parse
import urllib.request
from copy import deepcopy
from dataclasses import dataclass
from datetime import datetime, timezone
from pathlib import Path

import yaml
from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt, RGBColor, Twips

# --------------------------------------------------------------------------- #
# Styling configuration
#
# All styling is applied as *direct formatting* (fonts, sizes, colors, indents,
# spacing, borders, shading) rather than via named Word styles or a template.
# The defaults below reproduce the look the project shipped with its old .docx
# template. A YAML file may override any subset of these keys (see load_style).
#
# Units are explicit in key names: ``*_pt`` = points, ``*_in`` = inches. Colors
# are 6-digit hex strings without a leading ``#``.
# --------------------------------------------------------------------------- #
COMMENT_MODES = ("ignore", "note")

DEFAULT_STYLE = {
    # Global document-default font. Written to docDefaults/rPrDefault so every
    # style and run that does not set its own font inherits it. ``null`` here is
    # not meaningful (there must be a document default); it falls back to Aptos.
    "font": "Aptos",
    # Default heading typeface. Every heading level whose own ``font`` is
    # null/absent inherits this, so the heading face is set in one place. Set a
    # per-level ``font`` to override just that level.
    "heading_font": "Aptos Display",
    "page": {
        # Letter by default. Either a named size or explicit width/height inches.
        "size": "letter",  # "letter" | "a4"
        # Microsoft "Narrow" margins (0.5" all around) by default.
        "margins_in": {"top": 0.5, "bottom": 0.5, "left": 0.5, "right": 0.5},
    },
    "body": {
        # null => inherit the global default font (see top-level ``font``).
        "font": None,
        "size_pt": 11,
        "color": "000000",
        "space_before_pt": 0,
        "space_after_pt": 8,
        "line_spacing": 1.15,
    },
    # Per-level heading formatting (levels 1-6). Colors mirror the old template.
    # ``font: null`` (the default) means "inherit the top-level heading_font";
    # set a level's ``font`` to override just that level.
    #
    # ``rule`` draws a horizontal line under the heading. It's a mapping of
    # ``width_pt`` (line thickness), ``color`` (hex), and ``space_pt`` (gap
    # between the text and the line). ``rule: null`` (the default for H3-H6)
    # means no line. H1 and H2 get a rule by default.
    "headings": {
        1: {
            "font": None,
            "size_pt": 20,
            "color": "365F91",
            "bold": True,
            "italic": False,
            "space_before_pt": 18,
            "space_after_pt": 4,
            "rule": {"width_pt": 1.0, "color": "365F91", "space_pt": 2},
        },
        2: {
            "font": None,
            "size_pt": 16,
            "color": "4F81BD",
            "bold": True,
            "italic": False,
            "space_before_pt": 12,
            "space_after_pt": 4,
            "rule": {"width_pt": 0.75, "color": "4F81BD", "space_pt": 2},
        },
        3: {
            "font": None,
            "size_pt": 13,
            "color": "4F81BD",
            "bold": True,
            "italic": False,
            "space_before_pt": 10,
            "space_after_pt": 2,
            "rule": None,
        },
        4: {
            "font": None,
            "size_pt": 12,
            "color": "4F81BD",
            "bold": True,
            "italic": False,
            "space_before_pt": 10,
            "space_after_pt": 2,
            "rule": None,
        },
        5: {
            "font": None,
            "size_pt": 11,
            "color": "243F60",
            "bold": True,
            "italic": False,
            "space_before_pt": 8,
            "space_after_pt": 2,
            "rule": None,
        },
        6: {
            "font": None,
            "size_pt": 11,
            "color": "243F60",
            "bold": False,
            "italic": True,
            "space_before_pt": 8,
            "space_after_pt": 2,
            "rule": None,
        },
    },
    "inline_code": {
        "font": "Consolas",
        "size_pt": 10,
        "color": None,  # optional run color
        "fill": None,  # optional run shading (hex) or None
    },
    "code_block": {
        "font": "Consolas",
        "size_pt": 9,
        "fill": "F2F2F2",
        "padding_pt": 6,
        "space_before_pt": 8,
        "space_after_pt": 8,
        "indent_in": 0.25,  # left inset so the box doesn't run full-width
        "caption": {"size_pt": 8, "color": "808080", "italic": True},
    },
    "blockquote": {
        "bar_color": "365F91",  # same blue as Heading 1
        "bar_width_pt": 2.25,
        "bar_gap_pt": 12,
        "indent_in": 0.25,
        "space_after_pt": 4,
    },
    "comments": {"mode": "ignore"},  # one of COMMENT_MODES
    "comment": {
        "bar_color": "E36C09",  # orange; Blockquote stays blue
        "bar_width_pt": 2.25,
        "bar_gap_pt": 12,
        "indent_in": 0.25,
        "space_after_pt": 4,
    },
    "lists": {
        "bullet": {
            # Per-level bullet glyph + the font that renders it. These mirror
            # Word's own defaults: level 0 is Symbol's filled bullet (U+F0B7),
            # level 1 is a lowercase "o" in Courier New (a hollow bullet). Each
            # glyph must be paired with a font that actually contains it — the
            # Unicode bullet U+2022 is NOT present in the Symbol font.
            # Both levels use the Symbol font's filled bullet (U+F0B7). The
            # Symbol font has no open/hollow bullet glyph, so the sub-bullet
            # reuses the same mark rather than a broken glyph.
            "glyphs": ["\uf0b7", "\uf0b7"],  # level 0, level 1
            "glyph_fonts": ["Symbol", "Symbol"],
            # Level-0 indent matches the ordered list (0.5") so bullet and
            # numbered lists align; level 1 nests one step deeper.
            "indent_in": [0.5, 0.75],
            "space_after_pt": 2,
        },
        "ordered": {
            "indent_in": 0.5,
            "space_after_pt": 2,
            "restart_each_block": True,
        },
    },
    "table": {
        # Horizontal-rules-only look: a rule under each body row plus the header
        # underline (see "header" below). No outer top/bottom edges, no vertical
        # lines or side borders. "edges" lists which borders to draw; omit an
        # edge to leave it off. Valid edges: top, bottom, left, right, insideH,
        # insideV. Add "top"/"bottom" back to box the table.
        "border": {
            "style": "single",
            "width_pt": 0.75,
            "color": "808080",
            "edges": ["insideH"],
        },
        # A heavier rule directly under the header row.
        "header": {
            "bold": True,
            "fill": None,  # no shading behind the header
            "underline_width_pt": 1.0,
            "underline_color": "404040",
        },
        # Balanced vertical padding with a little left inset.
        "cell_margins_pt": {"top": 4, "bottom": 4, "left": 5, "right": 10},
        "width": "full",  # "full" | "auto"
        "indent_in": 0.25,  # left inset so the table doesn't run full-width
    },
    "hr": {
        # A markdown ``---`` renders as a horizontal line when ``rule`` is true.
        # ``width_pt``/``color`` control the line; ``space_after_pt`` is the gap
        # below it. Set ``rule: false`` to render just blank space instead.
        "space_after_pt": 6,
        "rule": True,
        "width_pt": 0.75,
        "color": "BFBFBF",
    },
    "links": {
        "color": "0563C1",
        "underline": True,
    },
}


# Named page sizes in (width_in, height_in).
_PAGE_SIZES = {
    "letter": (8.5, 11.0),
    "a4": (8.27, 11.69),
}


class StyleError(Exception):
    """Raised when a style config cannot be parsed."""


def _deep_merge(base: dict, override: dict) -> dict:
    """Recursively merge ``override`` into a copy of ``base``.

    Nested dicts merge key-by-key; scalars and lists replace. Keys present only
    in ``base`` are kept (so a partial YAML overrides just what it names).
    """
    result = deepcopy(base)
    for key, value in override.items():
        if key in result and isinstance(result[key], dict) and isinstance(value, dict):
            result[key] = _deep_merge(result[key], value)
        else:
            result[key] = deepcopy(value)
    return result


def _normalize_heading_keys(cfg: dict) -> dict:
    """Coerce YAML heading keys (which arrive as strings) to ints 1-6."""
    headings = cfg.get("headings")
    if isinstance(headings, dict):
        normalized = {}
        for k, v in headings.items():
            try:
                normalized[int(k)] = v
            except (ValueError, TypeError):
                normalized[k] = v
        cfg["headings"] = normalized
    return cfg


def load_style(path=None) -> dict:
    """Return the effective style config: defaults, optionally overridden by YAML.

    ``path`` points at a YAML file whose keys override the corresponding
    defaults (deep merge). Unknown keys are ignored. Invalid YAML raises
    :class:`StyleError`.
    """
    if path is None:
        return deepcopy(DEFAULT_STYLE)

    p = Path(path)
    if not p.is_file():
        raise StyleError(f"style config not found: {path}")
    try:
        loaded = yaml.safe_load(p.read_text(encoding="utf-8"))
    except yaml.YAMLError as exc:
        raise StyleError(f"invalid YAML in {path}: {exc}") from exc

    if loaded is None:
        return deepcopy(DEFAULT_STYLE)
    if not isinstance(loaded, dict):
        raise StyleError(f"style config must be a mapping, got {type(loaded).__name__}")

    if "comments" in loaded:
        valid = ", ".join(repr(m) for m in COMMENT_MODES)
        comments_cfg = loaded["comments"]
        if not isinstance(comments_cfg, dict):
            raise StyleError(
                f"comments must be a mapping with a 'mode' key "
                f"(comments.mode: one of {valid}), got {type(comments_cfg).__name__}"
            )
        if "mode" in comments_cfg and (
            not isinstance(comments_cfg["mode"], str)
            or comments_cfg["mode"] not in COMMENT_MODES
        ):
            raise StyleError(
                f"invalid comments.mode {comments_cfg['mode']!r}: must be one of {valid}"
            )

    loaded = _normalize_heading_keys(loaded)
    return _deep_merge(DEFAULT_STYLE, loaded)


def resolve_comments_mode(cli_value: "str | None", style: dict) -> str:
    """Return ``cli_value`` if given, else ``style['comments']['mode']``, else 'ignore'."""
    if cli_value is not None:
        return cli_value
    comments = style.get("comments") if isinstance(style, dict) else None
    if isinstance(comments, dict) and comments.get("mode") is not None:
        return comments["mode"]
    return "ignore"


def dump_default_style() -> str:
    """Return the default style config serialized as YAML (for --dump-config)."""
    return yaml.safe_dump(DEFAULT_STYLE, sort_keys=False, allow_unicode=True)


_HEX_COLOR_RE = re.compile(r"^[0-9A-Fa-f]{6}$")


def _as_hex(value):
    """Normalize a color value to a 6-digit hex string, or None.

    YAML parses an all-digit color like ``123456`` as an int, so we stringify
    and zero-pad to 6 digits before validating.
    """
    if value is None:
        return None
    if isinstance(value, int):
        value = f"{value:06d}"
    value = str(value).strip()
    return value.upper() if _HEX_COLOR_RE.match(value) else None


def _coerce_color(value, default, where):
    """Return an ``RGBColor`` from a hex string, or ``None`` when unset.

    Malformed values warn to stderr and fall back to ``default`` (which may be
    ``None``), so one bad color doesn't abort a conversion.
    """
    if value is None:
        value = default
    if value is None:
        return None
    hex_value = _as_hex(value)
    if hex_value:
        return RGBColor.from_string(hex_value)
    print(
        f"WARNING: invalid color {value!r} for {where}; using default", file=sys.stderr
    )
    default_hex = _as_hex(default)
    return RGBColor.from_string(default_hex) if default_hex else None


def _coerce_number(value, default, where):
    """Return a float from a numeric value, warning + falling back on error."""
    if value is None:
        return default
    try:
        return float(value)
    except (ValueError, TypeError):
        print(
            f"WARNING: invalid number {value!r} for {where}; using default",
            file=sys.stderr,
        )
        return default


class StyleConfig:
    """Typed, validated accessor over the merged style dict.

    Wraps the plain config dict (defaults deep-merged with any YAML) and exposes
    coercion helpers so render code can pull points/inches/colors without
    repeating validation. Malformed individual fields fall back to the default
    for that field (with a warning) rather than raising.
    """

    def __init__(self, cfg: dict = None):
        self._cfg = cfg if cfg is not None else deepcopy(DEFAULT_STYLE)

    @property
    def raw(self) -> dict:
        return self._cfg

    def section(self, name: str) -> dict:
        return self._cfg.get(name, {}) or {}

    def top(self, key: str, default=None):
        """Return a top-level scalar config value (e.g. ``font``), or default."""
        val = self._cfg.get(key, default)
        return val if val is not None else default

    # -- typed getters ------------------------------------------------------- #
    def num(self, section: str, key: str, default=0):
        return _coerce_number(
            self.section(section).get(key), default, f"{section}.{key}"
        )

    def color(self, section: str, key: str, default=None):
        return _coerce_color(
            self.section(section).get(key), default, f"{section}.{key}"
        )

    def flag(self, section: str, key: str, default=False):
        val = self.section(section).get(key, default)
        return bool(val)

    def text(self, section: str, key: str, default=None):
        val = self.section(section).get(key, default)
        return val if val is not None else default

    def heading(self, level: int) -> dict:
        headings = self._cfg.get("headings", {})
        return headings.get(level) or DEFAULT_STYLE["headings"].get(level, {})


# The style in effect for the current build_docx call. Inline helpers
# (_apply_run_flags/_emit_run) read this so they can apply body and inline-code
# formatting without threading a config argument through every call site. It is
# set at the start of build_docx and reset when done.
_ACTIVE_STYLE = StyleConfig(DEFAULT_STYLE)

# --------------------------------------------------------------------------- #
# Sibling Markdown link layer (pure functions, standard library only)
# --------------------------------------------------------------------------- #
_SCHEME_RE = re.compile(r"^[A-Za-z][A-Za-z0-9+.\-]*:")
_MD_EXT_RE = re.compile(r"\.(?:md|markdown)$", re.IGNORECASE)
_PCT_RUN_RE = re.compile(r"(?:%[0-9A-Fa-f]{2})+")
_PCT_SEQ_RE = re.compile(r"%[0-9A-Fa-f]{2}")
_SAFE_PATH = "/-._~"


@dataclass(frozen=True)
class SiblingTarget:
    path: str  # decoded, forward slashes, original extension
    fragment: str  # decoded, "" when absent or empty


@dataclass(frozen=True)
class WikiLink:
    note: str  # "" for a same-document ``[[#Heading]]``
    heading: str  # "" when absent
    label: str  # visible text (may contain inline formatting)


def wiki_parts(inner: str) -> "WikiLink | None":
    """Parse the text between ``[[`` and ``]]``; None when malformed."""
    if not isinstance(inner, str) or not inner.strip():
        return None
    target, sep, label = inner.partition("|")
    if sep and not label.strip():
        return None
    target = target.strip()
    note, _, heading = target.partition("#")
    note, heading = note.strip(), heading.strip()
    if not note and not heading:
        return None
    if sep:
        shown = label.strip()
    elif note:
        shown = target if heading else note
    else:
        shown = heading
    return WikiLink(note, heading, shown)


def percent_decode(s: str) -> str:
    """Decode runs of ``%XX`` as UTF-8; leave invalid runs and stray ``%`` as is."""

    def _dec(m):
        try:
            return bytes.fromhex(m.group(0).replace("%", "")).decode("utf-8")
        except (UnicodeDecodeError, ValueError):
            return m.group(0)

    return _PCT_RUN_RE.sub(_dec, s)


_ASCII_WHITESPACE = " \t\n\r\f\v"


def parse_link_target(raw: str) -> "SiblingTarget | None":
    """Return a SiblingTarget for a relative Markdown-file link, else None."""
    if not isinstance(raw, str):
        return None
    # Trim ASCII whitespace only, as CommonMark does for link destinations.
    # A bare str.strip() also removes Unicode whitespace such as U+0085, which
    # can turn a relative target like "\x85/a.md" into the absolute "/a.md".
    s = raw.strip(_ASCII_WHITESPACE)
    if not s:
        return None
    if s.startswith("<"):
        end = s.find(">")
        if end == -1:
            return None
        s = s[1:end]
    if not s or s.startswith("#"):
        return None
    if _SCHEME_RE.match(s):
        return None
    if s.startswith("/"):
        return None
    path_part, _, fragment_part = s.partition("#")
    path = percent_decode(path_part).replace("\\", "/")
    fragment = percent_decode(fragment_part)
    if not _MD_EXT_RE.search(path):
        return None
    return SiblingTarget(path, fragment)


def to_docx_target(raw_path: str) -> str:
    """Swap a Markdown extension for ``.docx``; return other input unchanged."""
    if not _MD_EXT_RE.search(raw_path):
        return raw_path
    path = raw_path.removeprefix("./")
    return _MD_EXT_RE.sub(".docx", path)


def encode_path(path: str) -> str:
    """Percent-encode a path for use as a hyperlink address."""
    return urllib.parse.quote(path, safe=_SAFE_PATH)


_URL_SAFE = "/:@!$&'()*+,;=-._~[]"


def _encode_once(s: str) -> str:
    """Percent-encode ``s`` while leaving existing valid ``%XX`` escapes alone."""
    out = []
    pos = 0
    for m in _PCT_SEQ_RE.finditer(s):
        out.append(urllib.parse.quote(s[pos : m.start()], safe=_URL_SAFE))
        out.append(m.group(0))
        pos = m.end()
    out.append(urllib.parse.quote(s[pos:], safe=_URL_SAFE))
    return "".join(out)


def normalize_base_url(raw: str) -> str:
    """Validate and normalize a ``--link-base-url`` value.

    Raises ``ValueError`` (naming the value) unless it is an http(s) URL with a
    host. Query and fragment are dropped (the CLI layer warns). The result has
    a lowercase scheme, no trailing ``/``, and is idempotent.
    """
    text = raw.strip() if isinstance(raw, str) else ""
    try:
        parts = urllib.parse.urlsplit(text)
        host = parts.hostname
    except ValueError:
        parts, host = None, None
    if (
        parts is None
        or parts.scheme.lower() not in ("http", "https")
        or not parts.netloc
        or not host
    ):
        raise ValueError(
            f"invalid --link-base-url: {raw!r} (expected an http or https URL "
            "with a host)"
        )
    url = f"{parts.scheme.lower()}://{_encode_once(parts.netloc)}{_encode_once(parts.path)}"
    return url.rstrip("/")


_SP_VIEW_RE = re.compile(r"(?i)^(.*)/Forms/[^/]+\.aspx$")


def sharepoint_folder_url(raw: str) -> "str | None":
    """Return the folder URL for a SharePoint library view URL, else None.

    A view URL has a path ending in ``/Forms/<name>.aspx``. The folder is the
    decoded ``id`` query value when present, otherwise the library root (the
    path prefix before ``/Forms/``). The result is not yet normalized.
    """
    try:
        parts = urllib.parse.urlsplit(raw.strip())
    except ValueError:
        return None
    m = _SP_VIEW_RE.match(parts.path)
    if not m:
        return None
    ids = urllib.parse.parse_qs(parts.query).get("id")
    folder = ids[0] if ids and ids[0] else m.group(1)
    return f"{parts.scheme}://{parts.netloc}{folder}"


def is_sharepoint_view_url(raw: str) -> bool:
    """True when ``raw`` is a SharePoint library view URL."""
    return sharepoint_folder_url(raw) is not None


def resolve_absolute(base: str, source_dir: tuple, docx_path: str) -> tuple:
    """Resolve ``docx_path`` against ``base`` from ``source_dir``.

    ``source_dir`` is the source file's directory (tuple of segments) relative
    to the base folder. Returns ``(url, climbed)``; ``climbed`` is True when a
    ``..`` segment tried to leave the base folder and was discarded. The URL
    never contains a fragment.
    """
    stack = list(source_dir)
    climbed = False
    for seg in docx_path.split("/"):
        if seg in ("", "."):
            continue
        if seg == "..":
            if stack:
                stack.pop()
            else:
                climbed = True
            continue
        stack.append(seg)
    return base.rstrip("/") + "/" + "/".join(encode_path(s) for s in stack), climbed


def slugify_heading(text: str) -> str:
    """Convert heading text to a GitHub-style anchor slug.

    Mirrors the common markdown TOC convention:
    - lowercase
    - strip inline markdown (**bold**, *italic*, `code`, links)
    - spaces -> hyphens
    - drop characters that aren't word chars, spaces, or hyphens
    """
    # Strip wiki links and inline markdown so the slug matches the rendered text
    text = re.sub(r"\[\[([^|\]]+)\|([^\]]+)\]\]", r"\2", text)
    text = re.sub(r"\[\[([^\]]+)\]\]", lambda m: m.group(1).split("/")[-1], text)
    text = re.sub(r"\[([^\]]+)\]\([^)]*\)", r"\1", text)  # [text](url) -> text
    text = re.sub(r"[*_`]", "", text)  # drop emphasis/code markers
    text = text.strip().lower()
    text = re.sub(r"[^\w\s-]", "", text)  # drop punctuation
    text = re.sub(r"\s+", "-", text)  # spaces -> hyphens
    text = re.sub(r"-+", "-", text)  # collapse repeated hyphens
    return text.strip("-")


BOOKMARK_MAX = 40


def bookmark_name(slug: str) -> str:
    """Return a deterministic Word bookmark name (``^_[A-Za-z0-9_]{1,39}$``)."""
    ascii_text = "".join(
        c for c in unicodedata.normalize("NFKD", slug) if not unicodedata.combining(c)
    )
    body = re.sub(r"[^A-Za-z0-9]+", "_", ascii_text).strip("_")
    if not body:
        if slug:
            body = "h_" + hashlib.sha1(slug.encode("utf-8")).hexdigest()[:8]
        else:
            body = "section"
    name = "_toc_" + body
    if len(name) > BOOKMARK_MAX:
        digest = hashlib.sha1(name.encode("utf-8")).hexdigest()[:8]
        name = name[: BOOKMARK_MAX - 9] + "_" + digest
    return name


def bookmark_for_fragment(fragment: str) -> str:
    """Convert a link fragment to the bookmark name of its target heading."""
    return bookmark_name(slugify_heading(percent_decode(fragment)))


def _warn_stderr(message: str) -> None:
    """Default warning sink: write one line to stderr."""
    print(message, file=sys.stderr)


@dataclass(frozen=True)
class LinkContext:
    enabled: bool = True  # False when --no-sibling-links
    base_url: "str | None" = None  # normalized, no trailing "/"
    link_suffix: str = ""  # "?web=1" with --sharepoint, else ""
    source_path: str = ""  # used in warning text
    source_dir: "Path | None" = None  # directory for existence checks
    source_rel_dir: tuple = ()  # source dir relative to the base folder
    tree_files: "frozenset | None" = None  # resolved paths; None outside -r
    warn: object = _warn_stderr


@dataclass(frozen=True)
class Rewritten:
    target: str  # relationship target; never contains "#"
    anchor: "str | None"  # bookmark name for w:anchor, or None


def _build_target(docx_path: str, ctx: LinkContext, written: str) -> str:
    """Return the relationship target (relative or absolute) for ``docx_path``."""
    if ctx.base_url:
        url, climbed = resolve_absolute(ctx.base_url, ctx.source_rel_dir, docx_path)
        if climbed:
            ctx.warn(
                f"WARNING: {ctx.source_path}: link target leaves the base URL "
                f"folder: {written}"
            )
        return url + ctx.link_suffix
    return encode_path(docx_path)


def rewrite_link(raw_target: str, ctx: "LinkContext | None") -> "Rewritten | None":
    """Rewrite a Sibling_Link target to a ``.docx`` target plus bookmark anchor.

    Returns None when ``ctx`` is None or disabled, or when ``raw_target`` is not
    a sibling Markdown link (the caller then uses the pre-existing branches).
    """
    if ctx is None or not ctx.enabled:
        return None
    parsed = parse_link_target(raw_target)
    if parsed is None:
        return None
    if ctx.source_dir is not None:
        try:
            candidate = (Path(ctx.source_dir) / parsed.path).resolve()
            exists = candidate.is_file()
        except (OSError, ValueError):
            candidate, exists = None, False
        outside = (
            exists and ctx.tree_files is not None and candidate not in ctx.tree_files
        )
        if not exists or outside:
            ctx.warn(f"WARNING: {ctx.source_path}: link target not found: {raw_target}")
    docx_path = to_docx_target(parsed.path)
    target = _build_target(docx_path, ctx, raw_target)
    anchor = bookmark_for_fragment(parsed.fragment) if parsed.fragment else None
    return Rewritten(target, anchor)


def rewrite_wiki_link(inner: str, ctx: "LinkContext | None"):
    """Rewrite ``[[Note...]]`` text; return ``(Rewritten, visible label)`` or None.

    No missing-file warning is emitted for wiki links. Same-document
    ``[[#Heading]]`` links return None (handled by the internal-link path).
    """
    if ctx is None or not ctx.enabled:
        return None
    wiki = wiki_parts(inner)
    if wiki is None or not wiki.note:
        return None
    if _MD_EXT_RE.search(wiki.note):
        docx_path = to_docx_target(wiki.note)
    else:
        docx_path = wiki.note + ".docx"
    target = _build_target(docx_path, ctx, inner)
    anchor = bookmark_for_fragment(wiki.heading) if wiki.heading else None
    if "|" in inner:
        label = wiki.label
    else:
        label = wiki.note.split("/")[-1]
        if wiki.heading:
            label += "#" + wiki.heading
    return Rewritten(target, anchor), label


def build_heading_anchors(blocks: list, legacy: bool = False) -> dict:
    """Build a map of anchor keys -> unique bookmark name for every heading.

    Registers each heading under both its GitHub-style slug (for
    ``[text](#slug)`` links) and its lowercased raw text (for Obsidian
    ``[[#Heading Text]]`` links). Duplicate slugs get a numeric suffix,
    matching GitHub's behavior. Bookmark names come from ``bookmark_name`` and
    are unique within the document. With ``legacy=True`` the old
    ``_toc_{idx}_{slug}`` naming is kept.
    """
    anchors = {}
    slug_counts = {}
    used = set()
    for idx, block in enumerate(blocks):
        if block.get("type") in ("h1", "h2", "h3", "h4", "h5", "h6"):
            base_slug = slugify_heading(block["text"])
            if not base_slug:
                base_slug = "section"
            count = slug_counts.get(base_slug, 0)
            slug = base_slug if count == 0 else f"{base_slug}-{count}"
            slug_counts[base_slug] = count + 1

            if legacy:
                bookmark = f"_toc_{idx}_{slug}"
            else:
                bookmark = bookmark_name(slug)
                n = 0
                while bookmark in used:
                    n += 1
                    bookmark = bookmark_name(f"{slug}-x{n}")
                used.add(bookmark)
            block["_bookmark"] = bookmark
            # Key by slug (GitHub anchors) and by raw lowercased text (Obsidian)
            anchors.setdefault(slug, bookmark)
            raw_key = re.sub(r"\s+", " ", block["text"].strip().lower())
            anchors.setdefault(raw_key, bookmark)
            # Also key by the raw text's own slug variations already covered by slug
    return anchors


_LIST_ITEM_RE = re.compile(r"^(\s*)(-|\d+\.)\s+(.*)$")


def _list_marker(line: str):
    """Return ``(indent_cols, ordered, text)`` if ``line`` starts a list item.

    ``indent_cols`` is the leading-whitespace width, ``ordered`` is True for a
    numbered marker (``1.``) and False for a bullet (``-``). Returns ``None`` for
    non-item lines.
    """
    m = _LIST_ITEM_RE.match(line)
    if not m:
        return None
    indent = len(m.group(1))
    ordered = m.group(2) != "-"
    return indent, ordered, m.group(3)


def _parse_list(lines: list, i: int):
    """Parse one contiguous list region into a nested block.

    Produces a block ``{"type": "list" | "numbered_list", "items": [...]}`` where
    each item is a node::

        {"text": str, "ordered": bool, "checked": Optional[bool],
         "children": [node, ...], "sub_items": [str, ...]}

    Nesting is normalized by indentation *order* (CommonMark-style): a line
    indented more than its parent becomes a child; a line indented less pops back
    to the nearest ancestor whose indent is less than or equal to it. Raw column
    counts don't need to be regular, which tolerates irregular hand-authored
    indentation. ``sub_items`` is a convenience mirror of direct unordered-child
    texts, kept for backward compatibility.

    An indented non-item line that follows a blank line starts a continuation
    paragraph (for example an indented image under a numbered step). It belongs
    to the nearest preceding item whose marker is indented less than the line,
    so the list, and its numbering, carries on past it. Such nodes gain a
    ``paragraphs`` key: a list of ``{"text": str, "after_children": int}``,
    where ``after_children`` is how many of the node's children precede the
    paragraph in the source. Nodes without continuation paragraphs have no
    ``paragraphs`` key.
    """
    # 1. Collect flat tokens. Item tokens carry their indent, marker kind, and
    #    joined text (soft-wrapped continuation lines merge into the owning
    #    item's text). Paragraph tokens ("para": True) are continuation
    #    paragraphs that start after a blank line.
    tokens = []  # dicts: {indent, ordered, text, checked} or {indent, para, text}
    top_ordered = _list_marker(lines[i])[1]
    after_blank = False

    def _append_continuation(tok, raw):
        # Soft wrap joins with a space (so inline emphasis spanning the wrap still
        # pairs); a trailing double-space forces a hard line break.
        piece = raw.strip()
        if tok["text"].endswith("  "):
            tok["text"] = tok["text"].rstrip() + "\n" + piece
        else:
            tok["text"] = tok["text"].rstrip("\n") + " " + piece

    while i < len(lines):
        marker = _list_marker(lines[i])
        if marker is not None:
            indent, ordered, raw_text = marker
            # Task-list checkbox prefix (- [ ] / - [x]); only meaningful for bullets.
            checked = None
            task = re.match(r"\[([ xX])\]\s+(.*)", raw_text)
            if task:
                checked = task.group(1).lower() == "x"
                raw_text = task.group(2)
            tokens.append(
                {
                    "indent": indent,
                    "ordered": ordered,
                    "text": raw_text.strip(),
                    "checked": checked,
                }
            )
            after_blank = False
            i += 1
            continue

        stripped = lines[i].strip()
        if stripped == "":
            # A blank line is tolerated if another item follows (loose list) or
            # an indented line follows (a continuation paragraph); otherwise it
            # ends the region.
            peek = i + 1
            while peek < len(lines) and lines[peek].strip() == "":
                peek += 1
            if peek < len(lines) and (
                _list_marker(lines[peek]) is not None
                or (tokens and lines[peek][:1] in (" ", "\t"))
            ):
                i = peek
                after_blank = True
                continue
            break

        line_indent = len(lines[i]) - len(lines[i].lstrip())
        if tokens and line_indent >= 1:
            if after_blank:
                # Indented line after a blank → a new continuation paragraph.
                tokens.append({"indent": line_indent, "para": True, "text": stripped})
                after_blank = False
            else:
                # Indented line with no blank before it → soft wrap of the most
                # recent item or continuation paragraph.
                _append_continuation(tokens[-1], lines[i])
            i += 1
            continue

        # A non-indented, non-item line ends the list.
        break

    # 2. Build the nested tree via an indent stack. Each stack frame tracks the
    #    indent column that opened a level and the node list at that level.
    root = []
    # stack entries: (indent_col, children_list_to_append_into, owning_node)
    stack = [(-1, root, None)]
    for tok in tokens:
        if tok.get("para"):
            # Attach to the nearest item whose marker indent is less than the
            # paragraph's indent. A paragraph indented no deeper than the
            # top-level marker still belongs to the last top-level item.
            while len(stack) > 2 and tok["indent"] <= stack[-1][0]:
                stack.pop()
            owner = stack[-1][2]
            if owner is None:
                continue  # no item to attach to (cannot happen in practice)
            owner.setdefault("paragraphs", []).append(
                {"text": tok["text"], "after_children": len(owner["children"])}
            )
            continue
        node = {
            "text": tok["text"],
            "ordered": tok["ordered"],
            "checked": tok["checked"],
            "children": [],
        }
        # Pop until the top of stack is a strict ancestor (its indent < this one).
        while len(stack) > 1 and tok["indent"] <= stack[-1][0]:
            stack.pop()
        stack[-1][1].append(node)
        # This node opens a new potential nesting level for deeper items.
        stack.append((tok["indent"], node["children"], node))

    # 3. Backward-compat mirror: direct unordered children's texts as sub_items.
    def _add_sub_items(nodes):
        for n in nodes:
            n["sub_items"] = [c["text"] for c in n["children"] if not c["ordered"]]
            _add_sub_items(n["children"])

    _add_sub_items(root)

    block_type = "numbered_list" if top_ordered else "list"
    return {"type": block_type, "items": root}, i


@dataclass(frozen=True)
class Comment:
    kind: str  # "html" | "obsidian"
    body: str  # delimiters removed, stripped
    start: int  # offset of the opening delimiter
    end: int  # offset just past the closing delimiter (len(text) if unclosed)
    block: bool  # True for a Block_Comment
    closed: bool  # False when no closing delimiter was found


_COMMENT_DELIMS = {"html": ("<!--", "-->"), "obsidian": ("%%", "%%")}


def find_comments(text: str) -> list:
    """Return the HTML (``<!-- -->``) and Obsidian (``%% %%``) comments in text.

    Frontmatter, fenced code blocks and inline code spans are skipped.
    Comments do not nest; an unclosed comment runs to the end of the text.
    """
    comments: list = []
    n = len(text)
    i = 0

    # Skip YAML frontmatter, using the same rule as parse_markdown.
    first_nl = text.find("\n")
    first = text if first_nl < 0 else text[:first_nl]
    if first.strip() == "---":
        pos = first_nl + 1 if first_nl >= 0 else n
        while pos < n:
            nl = text.find("\n", pos)
            line_end = n if nl < 0 else nl
            if text[pos:line_end].strip() == "---":
                pos = line_end
                break
            pos = line_end + 1
        i = min(pos + 1, n) if pos < n else n

    while i < n:
        at_line_start = i == 0 or text[i - 1] == "\n"

        # Fenced code block: copy through the closing fence untouched.
        # As in CommonMark, an opener whose info string contains a backtick
        # (e.g. ```x```) is an inline code span, not a fence.
        opener_end = text.find("\n", i)
        opener_line = text[i : n if opener_end < 0 else opener_end]
        if (
            at_line_start
            and text.startswith("```", i)
            and "`" not in opener_line.lstrip("`")
        ):
            nl = opener_end
            while nl >= 0:
                ls = nl + 1
                if text.startswith("```", ls):
                    nl = text.find("\n", ls)
                    break
                nl = text.find("\n", ls)
            i = n if nl < 0 else nl + 1
            continue

        ch = text[i]

        # Inline code span: N backticks ... next run of exactly N backticks.
        if ch == "`":
            j = i
            while j < n and text[j] == "`":
                j += 1
            run = j - i
            m = re.search(r"\n[ \t]*\n", text[j:])
            limit = n if m is None else j + m.start()
            k = j
            close = -1
            while k < limit:
                if text[k] == "`":
                    e = k
                    while e < limit and text[e] == "`":
                        e += 1
                    if e - k == run:
                        close = e
                        break
                    k = e
                else:
                    k += 1
            i = close if close >= 0 else j
            continue

        kind = None
        if text.startswith("<!--", i):
            kind = "html"
        elif text.startswith("%%", i):
            kind = "obsidian"
        if kind is None:
            i += 1
            continue

        opener, closer = _COMMENT_DELIMS[kind]
        body_start = i + len(opener)
        c = text.find(closer, body_start)
        closed = c >= 0
        body_end = c if closed else n
        end = c + len(closer) if closed else n

        ls = text.rfind("\n", 0, i) + 1
        before_ok = text[ls:i].strip(" \t") == ""
        nl = text.find("\n", end)
        after = text[end : n if nl < 0 else nl]
        after_ok = after.strip(" \t") == ""
        comments.append(
            Comment(
                kind=kind,
                body=text[body_start:body_end].strip(),
                start=i,
                end=end,
                block=before_ok and after_ok,
                closed=closed,
            )
        )
        i = end

    return comments


def _replace_comments(text: str, mode: str) -> tuple:
    """Remove comments (``ignore``) or swap them for placeholders (``note``).

    Returns ``(new_text, bodies)``. In ``note`` mode each non-empty comment body
    is appended to ``bodies`` and referenced by a ``\\x02C<n>\\x03`` line.
    """
    note = mode == "note"
    if note:
        text = text.replace("\x02", "").replace("\x03", "")
    bodies: list = []

    def placeholder(body: str) -> str:
        bodies.append(body)
        return f"\x02C{len(bodies) - 1}\x03"

    out: list = []
    out_len = 0
    pos = 0
    inline_marks: list = []  # (offset in joined output, body)
    n = len(text)
    for c in find_comments(text):
        if c.block:
            ls = text.rfind("\n", 0, c.start) + 1
            nl = text.find("\n", c.end)
            le = n if nl < 0 else nl
            piece = text[pos:ls]
            out.append(piece)
            out_len += len(piece)
            repl = f"\n{placeholder(c.body)}\n" if note and c.body else ""
            out.append(repl)
            out_len += len(repl)
            pos = le
        else:
            piece = text[pos : c.start]
            out.append(piece)
            out_len += len(piece)
            inline_marks.append((out_len, c.body))
            pos = c.end
    out.append(text[pos:])
    result = "".join(out)

    if not inline_marks:
        return result, bodies

    edits: dict = {}  # (start, end) -> replacement
    drops: set = set()
    inserts: dict = {}  # position -> list of placeholder lines
    for off, body in inline_marks:
        ls = result.rfind("\n", 0, off) + 1
        nl = result.find("\n", off)
        le = len(result) if nl < 0 else nl
        own_blank = result[ls:le].strip() == ""
        if own_blank and ls not in drops:
            drops.add(ls)
            if le < len(result):
                edits[(ls, le + 1)] = ""
            elif ls > 0:
                edits[(ls - 1, le)] = ""
            else:
                edits[(ls, le)] = ""
        if note and body:
            if own_blank:
                at = ls
            else:
                p = ls
                while True:
                    e = result.find("\n", p)
                    if e < 0:
                        at = len(result)
                        break
                    nxt = e + 1
                    ne = result.find("\n", nxt)
                    ne = len(result) if ne < 0 else ne
                    if nxt >= len(result):
                        at = len(result)
                        break
                    if result[nxt:ne].strip() == "":
                        at = nxt
                        break
                    p = nxt
            inserts.setdefault(at, []).append(placeholder(body))

    for at, phs in inserts.items():
        block = "".join(f"\n{ph}\n" for ph in phs)
        if at == len(result) and not result.endswith("\n"):
            block = "\n" + block
        key = (at, at)
        edits[key] = edits.get(key, "") + block

    for (s, e), repl in sorted(edits.items(), reverse=True):
        result = result[:s] + repl + result[e:]
    return result, bodies


def apply_comments(text: str, mode: str) -> str:
    """Return ``text`` with comments removed (``ignore``) or noted (``note``)."""
    return _replace_comments(text, mode)[0]


def parse_markdown(text: str, comments: str = "ignore") -> list:
    """Parse markdown into a list of blocks with type and content.

    ``comments`` is ``"ignore"`` (drop comments) or ``"note"`` (emit
    ``comment`` blocks).
    """
    blocks = []
    text, comment_bodies = _replace_comments(text, comments)
    lines = text.split("\n")
    i = 0

    # Skip YAML frontmatter if present
    if lines and lines[0].strip() == "---":
        i = 1
        while i < len(lines) and lines[i].strip() != "---":
            i += 1
        i += 1  # skip the closing ---

    while i < len(lines):
        line = lines[i]

        # Heading (ATX, levels 1-6). Level derives from the number of leading
        # '#' so ##### / ###### work and ordering bugs can't creep in.
        heading_match = re.match(r"^(#{1,6})\s+(.*)$", line)
        placeholder_match = re.match(r"^\x02C(\d+)\x03$", line)
        if placeholder_match and int(placeholder_match.group(1)) < len(comment_bodies):
            body = comment_bodies[int(placeholder_match.group(1))]
            paragraphs = []
            current: list = []
            for body_line in body.split("\n"):
                if body_line.strip():
                    current.append(body_line)
                elif current:
                    paragraphs.append("\n".join(current))
                    current = []
            if current:
                paragraphs.append("\n".join(current))
            blocks.append({"type": "comment", "paragraphs": paragraphs})

        elif heading_match:
            level = len(heading_match.group(1))
            blocks.append({"type": f"h{level}", "text": heading_match.group(2).strip()})

        # Horizontal rule
        elif line.strip() == "---":
            blocks.append({"type": "hr"})

        # Fenced code block (``` ... ```), optionally with a language info string.
        elif line.startswith("```"):
            info = line[3:].strip()
            language = info.split()[0] if info else ""
            code_lines = []
            i += 1  # skip the opening ```
            while i < len(lines) and not lines[i].startswith("```"):
                code_lines.append(lines[i])
                i += 1
            if i < len(lines):
                i += 1  # skip the closing ```
            blocks.append(
                {"type": "code_block", "lines": code_lines, "language": language}
            )
            continue

        # Blockquote (email body) — collect all consecutive > lines
        elif line.startswith("> ") or line.strip() == ">":
            quote_lines = []
            while i < len(lines) and (
                lines[i].startswith("> ") or lines[i].strip() == ">"
            ):
                content = lines[i][2:] if lines[i].startswith("> ") else ""
                quote_lines.append(content)
                i += 1
            blocks.append({"type": "blockquote", "lines": quote_lines})
            continue  # skip the i += 1 at the end

        # Table
        elif line.startswith("|"):
            table_lines = []
            while i < len(lines) and lines[i].startswith("|"):
                table_lines.append(lines[i])
                i += 1
            blocks.append({"type": "table", "lines": table_lines})
            continue

        # Bold metadata lines (From:, To:, Subject:, etc.) — group consecutive ones
        elif line.startswith(
            ("**From:**", "**To:**", "**Subject:**", "**CC:**", "**Body:**", "**Body")
        ):
            meta_lines = []
            while i < len(lines) and (
                lines[i].startswith("**From:")
                or lines[i].startswith("**To:")
                or lines[i].startswith("**Subject:")
                or lines[i].startswith("**CC:")
                or lines[i].startswith("**Body")
            ):
                meta_lines.append(lines[i].rstrip())
                i += 1
            blocks.append({"type": "meta", "lines": meta_lines})
            continue

        # List items — bullets (- ) or numbered (1. ), with arbitrary nesting.
        # One contiguous list region is consumed and built into a tree. The
        # top-level marker type picks the block type ("list" vs "numbered_list");
        # each node still carries its own ordered flag so mixed nesting renders
        # correctly.
        elif line.startswith("- ") or re.match(r"^\d+\.\s", line):
            block, i = _parse_list(lines, i)
            blocks.append(block)
            continue

        # Regular paragraph
        elif line.strip():
            # Collect consecutive non-empty lines as a paragraph
            # Preserve trailing double-space as line breaks
            para_lines = []
            while (
                i < len(lines)
                and lines[i].strip()
                and not lines[i].startswith("#")
                and not lines[i].startswith("|")
                and not lines[i].startswith("> ")
                and not lines[i].startswith("---")
                and not lines[i].startswith("- ")
                and not re.match(r"^\d+\.\s", lines[i])
                and not lines[i].startswith("**From:")
                and not lines[i].startswith("**To:")
                and not lines[i].startswith("**Subject:")
                and not lines[i].startswith("**Body")
            ):
                para_lines.append(lines[i])
                i += 1
            # Guard against no progress: if the paragraph collector consumed no
            # lines (e.g. the current line starts with "---" but isn't exactly a
            # horizontal rule, so it matches no block and the inner while stops
            # immediately), emit it as a one-line paragraph and advance so we
            # don't spin forever on the same line.
            if not para_lines:
                blocks.append({"type": "paragraph", "text": lines[i].strip()})
                i += 1
                continue
            # Join lines: if a line ends with 2+ spaces (markdown line break), use \n; otherwise space
            joined = ""
            prev_had_break = False
            for idx, pl in enumerate(para_lines):
                if idx > 0 and not prev_had_break:
                    joined += " "
                if pl.endswith("  "):
                    joined += pl.rstrip() + "\n"
                    prev_had_break = True
                else:
                    joined += pl
                    prev_had_break = False
            blocks.append({"type": "paragraph", "text": joined})
            continue

        i += 1

    return blocks


def _resolve_internal_anchor(target: str, anchors: dict):
    """Resolve a link target to a heading bookmark, or None if not internal/known.

    Handles:
    - ``#section-name``        (GitHub anchor)
    - ``#Section Name``        (raw heading text)
    - ``#Heading`` from ``[[#Heading]]`` (Obsidian, passed in without the #)
    """
    if not anchors:
        return None
    key = target.strip()
    key = key.removeprefix("#")
    # Try GitHub-style slug match first, then raw lowercased text match
    slug = key.lower()
    if slug in anchors:
        return anchors[slug]
    raw = re.sub(r"\s+", " ", key.strip().lower())
    if raw in anchors:
        return anchors[raw]
    # Last resort: slugify the target and try again (handles spaced anchors)
    slugged = slugify_heading(key)
    if slugged in anchors:
        return anchors[slugged]
    return None


def _build_hyperlink_run(text: str):
    """Build a ``w:r`` for a hyperlink, referencing the ``Hyperlink`` char style.

    The generated ``Hyperlink`` character style carries the configured color and
    underline, so the link is styled consistently and editable in Word.
    """
    run = OxmlElement("w:r")
    rPr = OxmlElement("w:rPr")
    rStyle = OxmlElement("w:rStyle")
    rStyle.set(qn("w:val"), STYLE_HYPERLINK)
    rPr.append(rStyle)
    run.append(rPr)
    t = OxmlElement("w:t")
    t.set(qn("xml:space"), "preserve")
    t.text = text
    run.append(t)
    return run


def _add_internal_hyperlink(paragraph, text: str, bookmark: str):
    """Add a run that hyperlinks to an internal bookmark (w:anchor)."""
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("w:anchor"), bookmark)
    hyperlink.append(_build_hyperlink_run(text))
    paragraph._p.append(hyperlink)


def _add_external_hyperlink(paragraph, text: str, url: str):
    """Add a run that hyperlinks to an external URL (creates a relationship)."""
    part = paragraph.part
    r_id = part.relate_to(
        url,
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink",
        is_external=True,
    )
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    hyperlink.append(_build_hyperlink_run(text))
    paragraph._p.append(hyperlink)


def _add_document_hyperlink(paragraph, href: str, anchor, runs):
    """Add one ``w:hyperlink`` to another document, with one ``w:r`` per RunSpec.

    ``href`` becomes an external relationship (``r:id``); ``anchor``, when not
    None, is written as ``w:anchor`` (the bookmark in the target document).
    Each run gets its flag-derived properties plus the ``Hyperlink`` rStyle.
    """
    from docx.opc.constants import RELATIONSHIP_TYPE as RT
    from docx.text.run import Run

    r_id = paragraph.part.relate_to(href, RT.HYPERLINK, is_external=True)
    hyperlink = OxmlElement("w:hyperlink")
    hyperlink.set(qn("r:id"), r_id)
    if anchor is not None:
        hyperlink.set(qn("w:anchor"), anchor)
    hyperlink.set(qn("w:history"), "1")
    for spec in runs:
        r = _build_hyperlink_run(spec.text)
        run = Run(r, paragraph)
        _apply_run_flags(run, spec.flags)
        # Hyperlink character style must win; it replaces any code char style,
        # so stamp the inline-code font directly in that case.
        rPr = r.get_or_add_rPr()
        for old in rPr.findall(qn("w:rStyle")):
            rPr.remove(old)
        rStyle = OxmlElement("w:rStyle")
        rStyle.set(qn("w:val"), STYLE_HYPERLINK)
        rPr.insert(0, rStyle)
        if "code" in spec.flags:
            sc = _ACTIVE_STYLE
            _apply_run_format(
                run,
                font=sc.text("inline_code", "font", "Consolas"),
                size_pt=sc.num("inline_code", "size_pt", 10),
                color=sc.color("inline_code", "color"),
                fill=sc.text("inline_code", "fill"),
            )
        hyperlink.append(r)
    paragraph._p.append(hyperlink)


def _apply_page_setup(doc, sc: "StyleConfig"):
    """Set page size and margins on the document's first section from config."""
    section = doc.sections[0]
    page = sc.section("page")
    size = str(page.get("size", "letter")).lower()
    if isinstance(page.get("size"), dict):
        w = _coerce_number(page["size"].get("width_in"), 8.5, "page.size.width_in")
        h = _coerce_number(page["size"].get("height_in"), 11.0, "page.size.height_in")
    else:
        w, h = _PAGE_SIZES.get(size, _PAGE_SIZES["letter"])
    section.page_width = Inches(w)
    section.page_height = Inches(h)

    margins = page.get("margins_in", {}) or {}
    section.top_margin = Inches(
        _coerce_number(margins.get("top"), 0.5, "page.margins_in.top")
    )
    section.bottom_margin = Inches(
        _coerce_number(margins.get("bottom"), 0.5, "page.margins_in.bottom")
    )
    section.left_margin = Inches(
        _coerce_number(margins.get("left"), 0.5, "page.margins_in.left")
    )
    section.right_margin = Inches(
        _coerce_number(margins.get("right"), 0.5, "page.margins_in.right")
    )


def _set_default_font(doc, font: str):
    """Set the document-default font on ``docDefaults/rPrDefault``.

    This is the lowest rung of Word's font-resolution ladder: any run, character
    style, or paragraph style that does not name its own font inherits this. We
    write ``w:rFonts`` (ascii/hAnsi/cs) so Latin, high-ANSI, and complex-script
    text all use it. A non-string/empty ``font`` is ignored (Word then falls back
    to its own default).
    """
    if not font or not isinstance(font, str):
        return
    styles_el = doc.styles.element  # <w:styles>
    docDefaults = styles_el.find(qn("w:docDefaults"))
    if docDefaults is None:
        docDefaults = OxmlElement("w:docDefaults")
        # docDefaults must be the first child of <w:styles>.
        styles_el.insert(0, docDefaults)
    rPrDefault = docDefaults.find(qn("w:rPrDefault"))
    if rPrDefault is None:
        rPrDefault = OxmlElement("w:rPrDefault")
        docDefaults.append(rPrDefault)
    rPr = rPrDefault.find(qn("w:rPr"))
    if rPr is None:
        rPr = OxmlElement("w:rPr")
        rPrDefault.append(rPr)
    existing = rPr.find(qn("w:rFonts"))
    if existing is not None:
        rPr.remove(existing)
    rFonts = OxmlElement("w:rFonts")
    for attr in ("ascii", "hAnsi", "cs"):
        rFonts.set(qn(f"w:{attr}"), font)
    # rFonts must lead the run properties.
    rPr.insert(0, rFonts)


def _get_or_add_style(doc, name: str, style_type):
    """Return the named style, creating it if the document doesn't have it.

    ``Normal`` (and the built-in ``Heading N``) already exist in a blank doc, so
    we fetch and update them in place; custom ids are added fresh.
    """
    try:
        return doc.styles[name]
    except KeyError:
        return doc.styles.add_style(name, style_type)


def _style_outline_level(style, level: int):
    """Set ``w:outlineLvl`` (0-based) on a paragraph style's ``pPr``.

    Putting the outline level on the style (not each paragraph) is what makes
    Word's navigation pane and PDF bookmarks treat the style as a heading.
    """
    pPr = style.element.get_or_add_pPr()
    existing = pPr.find(qn("w:outlineLvl"))
    if existing is not None:
        pPr.remove(existing)
    pPr.append(_make_element("w:outlineLvl", val=str(level)))


def _style_bottom_rule(style, *, width_pt=1.0, color="000000", space_pt=2):
    """Add a bottom border (horizontal rule) to a paragraph style's ``pPr``.

    Used for the under-heading rules on H1/H2. ``width_pt`` is the thickness
    (converted to eighths of a point for ``w:sz``), ``color`` the hex line color,
    and ``space_pt`` the gap between the text and the line. Replaces any existing
    ``w:pBdr`` so the call is idempotent, and inserts it in schema order (before
    ``w:spacing``/``w:ind``).
    """
    pPr = style.element.get_or_add_pPr()
    existing = pPr.find(qn("w:pBdr"))
    if existing is not None:
        pPr.remove(existing)
    pBdr = OxmlElement("w:pBdr")
    sz = str(max(1, int(round(width_pt * 8))))  # points -> eighths of a point
    bottom = _make_element(
        "w:bottom",
        val="single",
        sz=sz,
        space=str(int(round(space_pt))),
        color=_as_hex(color) or "000000",
    )
    pBdr.append(bottom)
    # w:pBdr must precede w:shd/w:spacing/w:ind in pPr (schema order).
    following = None
    for tag in ("w:shd", "w:spacing", "w:ind"):
        following = pPr.find(qn(tag))
        if following is not None:
            break
    if following is not None:
        following.addprevious(pBdr)
    else:
        pPr.append(pBdr)


# Theme-font attributes on a style's rFonts. python-docx's default template
# ships built-in styles (Heading N, Normal) whose rFonts reference these theme
# fonts (e.g. asciiTheme="majorHAnsi"). A theme reference WINS over an explicit
# w:ascii/w:hAnsi on the same element, so setting ``style.font.name`` alone is
# silently ignored by Word — it keeps using the theme font (Calibri). We strip
# these theme attributes whenever we set an explicit font on a style.
_RFONTS_THEME_ATTRS = ("asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme")


def _set_style_font(style, font: str):
    """Set an explicit font on a style and remove any theme-font references.

    ``style.font.name = font`` writes ``w:ascii``/``w:hAnsi``, but leaves any
    ``*Theme`` attributes in place, which override the explicit face. Removing
    the theme attributes makes the explicit font actually take effect in Word.
    """
    style.font.name = font
    rPr = style.element.find(qn("w:rPr"))
    if rPr is None:
        return
    rFonts = rPr.find(qn("w:rFonts"))
    if rFonts is None:
        return
    for attr in _RFONTS_THEME_ATTRS:
        theme_qn = qn(f"w:{attr}")
        if rFonts.get(theme_qn) is not None:
            del rFonts.attrib[theme_qn]


# Custom style ids for our block/char styles. Heading N reuse Word's built-in
# names so Word treats them as real headings (nav pane, TOC fields).
STYLE_QUOTE = "MdQuote"
STYLE_CODE = "MdCode"
STYLE_CODE_TITLE = "MdCodeTitle"
STYLE_CODE_CHAR = "MdCodeChar"
STYLE_HYPERLINK = "Hyperlink"
STYLE_COMMENT = "MdComment"

# Human-friendly display names shown in Word's style gallery. The styleId (the
# constants above) stays stable so paragraph references don't break; only the
# label changes. Avoid colliding with Word's built-in names (e.g. "Quote",
# "Code") so our styles show up as distinct gallery entries.
STYLE_DISPLAY_NAMES = {
    STYLE_QUOTE: "Blockquote",
    STYLE_CODE: "Code Block",
    STYLE_CODE_TITLE: "Code Block Title",
    STYLE_CODE_CHAR: "Inline Code",
    STYLE_COMMENT: "Comment Note",
}


def _hide_style_from_gallery(style):
    """Hide a style from Word's gallery / recommended view (keep the definition).

    Clears ``w:qFormat`` (so it drops out of the quick-styles gallery and the
    "recommended" filter) and sets ``w:semiHidden`` + ``w:unhideWhenUsed`` (so
    the Styles pane's default view also omits it until it's actually used). The
    style itself is left intact so any content already using it still renders.
    """
    pr = style.element
    qf = pr.find(qn("w:qFormat"))
    if qf is not None:
        pr.remove(qf)
    # semiHidden + unhideWhenUsed: Word hides these from the default pane view.
    for tag in ("w:semiHidden", "w:unhideWhenUsed"):
        if pr.find(qn(tag)) is None:
            pr.append(_make_element(tag))


# styleIds we keep visible in Word's Styles gallery. Everything else that the
# base template flags as a quick style gets hidden so the gallery isn't cluttered
# with styles md_to_docx never applies. Hyperlink is intentionally omitted (Word
# applies it automatically and doesn't surface it in the gallery anyway).
_GALLERY_KEEP_IDS = frozenset(
    {
        "Normal",
        "Heading1",
        "Heading2",
        "Heading3",
        "Heading4",
        "Heading5",
        "Heading6",
        STYLE_QUOTE,
        STYLE_CODE,
        STYLE_CODE_TITLE,
        STYLE_CODE_CHAR,
        STYLE_COMMENT,
    }
)


def _prune_gallery_styles(doc):
    """Remove gallery visibility from every style we don't apply.

    Sweeps all styles; any that the template flagged as a quick style but that
    isn't in :data:`_GALLERY_KEEP_IDS` is hidden via
    :func:`_hide_style_from_gallery`. Leaves our styles (and the essential
    built-ins) as the only entries in Word's gallery.
    """
    for style in doc.styles:
        try:
            style_id = style.style_id
            is_quick = style.quick_style
        except Exception:
            continue
        if is_quick and style_id not in _GALLERY_KEEP_IDS:
            _hide_style_from_gallery(style)


def _mark_style_visible(style, priority=None):
    """Make a style show up in Word's Styles gallery / pane.

    Word hides styles that aren't flagged as "recommended". Setting
    ``w:qFormat`` (via ``quick_style``) surfaces the style in the Home-tab
    gallery and the Styles pane's default view; ``w:uiPriority`` (via
    ``priority``) controls its sort order. Also clears ``semiHidden`` and
    ``unhideWhenUsed`` if present so nothing suppresses it.
    """
    style.quick_style = True
    if priority is not None:
        style.priority = priority
    # Clear any hide flags Word might otherwise honor.
    pr = style.element
    for tag in ("w:semiHidden", "w:unhideWhenUsed"):
        el = pr.find(qn(tag))
        if el is not None:
            pr.remove(el)
    return style


def _apply_code_box_to_pPr(pPr, fill, space_pt):
    """Add the code-block shaded box (four-sided border + shading) to a ``pPr``.

    The border color matches the fill so it's invisible; its ``w:space`` acts as
    interior padding. Inserts ``w:pBdr`` then ``w:shd`` in schema order (both
    precede ``w:spacing``/``w:ind``). Idempotent: removes any existing pBdr/shd.
    Shared by the ``Code Block`` style generator and the direct-formatting helper.
    """
    hexfill = _as_hex(fill) or "F2F2F2"
    for tag in ("w:pBdr", "w:shd"):
        existing = pPr.find(qn(tag))
        if existing is not None:
            pPr.remove(existing)

    pBdr = OxmlElement("w:pBdr")
    for side in ("top", "left", "bottom", "right"):
        pBdr.append(
            _make_element(
                f"w:{side}",
                val="single",
                sz="4",
                space=str(int(round(space_pt))),
                color=hexfill,
            )
        )
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), hexfill)

    # pBdr and shd must precede spacing/ind in pPr (schema order).
    following = None
    for tag in ("w:spacing", "w:ind"):
        following = pPr.find(qn(tag))
        if following is not None:
            break
    if following is not None:
        following.addprevious(pBdr)
        following.addprevious(shd)
    else:
        pPr.append(pBdr)
        pPr.append(shd)


def _define_paragraph_style(
    doc,
    name,
    *,
    display_name=None,
    font=None,
    size_pt=None,
    color=None,
    bold=None,
    italic=None,
    space_before_pt=None,
    space_after_pt=None,
    line_spacing=None,
    left_indent_in=None,
    right_indent_in=None,
    outline_level=None,
    base="Normal",
):
    """Create/update a named paragraph style from config values.

    ``name`` is the styleId (stable, referenced by paragraphs); ``display_name``
    is the human-friendly label Word shows in its style gallery (defaults to
    ``name``). ``font=None`` leaves the style's font unset so it inherits (from
    the base style or the document default) — this is how "null font means
    inherit" works. Every other ``None`` argument is likewise skipped.
    """
    style = _get_or_add_style(doc, name, WD_STYLE_TYPE.PARAGRAPH)
    if display_name is not None:
        style.name = display_name
    if base is not None and name != "Normal":
        # ``base`` may be a styleId (e.g. "MdCode"); prefer its display name so
        # the lookup doesn't hit python-docx's deprecated by-id path.
        base_key = STYLE_DISPLAY_NAMES.get(base, base)
        try:
            style.base_style = doc.styles[base_key]
        except (KeyError, Exception):
            pass
    fmt = style.font
    if font is not None:
        _set_style_font(style, font)
    if size_pt is not None:
        fmt.size = Pt(size_pt)
    if color is not None:
        fmt.color.rgb = (
            color
            if isinstance(color, RGBColor)
            else RGBColor.from_string(str(color).upper())
        )
    if bold is not None:
        fmt.bold = bold
    if italic is not None:
        fmt.italic = italic
    pf = style.paragraph_format
    if space_before_pt is not None:
        pf.space_before = Pt(space_before_pt)
    if space_after_pt is not None:
        pf.space_after = Pt(space_after_pt)
    if line_spacing is not None:
        pf.line_spacing = line_spacing
    if left_indent_in is not None:
        pf.left_indent = Inches(left_indent_in)
    if right_indent_in is not None:
        pf.right_indent = Inches(right_indent_in)
    if outline_level is not None:
        _style_outline_level(style, outline_level)
    return style


def _define_char_style(
    doc,
    name,
    *,
    display_name=None,
    font=None,
    size_pt=None,
    color=None,
    underline=None,
    fill=None,
):
    """Create/update a named character style from config values.

    ``name`` is the styleId; ``display_name`` is the gallery label (defaults to
    ``name``). Like the paragraph variant, ``None`` fields are left unset so they
    inherit. ``fill`` adds run-shading (``w:shd``) onto the style's run
    properties.
    """
    style = _get_or_add_style(doc, name, WD_STYLE_TYPE.CHARACTER)
    if display_name is not None:
        style.name = display_name
    fmt = style.font
    if font is not None:
        _set_style_font(style, font)
    if size_pt is not None:
        fmt.size = Pt(size_pt)
    if color is not None:
        fmt.color.rgb = (
            color
            if isinstance(color, RGBColor)
            else RGBColor.from_string(str(color).upper())
        )
    if underline is not None:
        fmt.underline = underline
    if fill is not None:
        hexfill = _as_hex(fill)
        if hexfill:
            rPr = style.element.get_or_add_rPr()
            existing = rPr.find(qn("w:shd"))
            if existing is not None:
                rPr.remove(existing)
            shd = OxmlElement("w:shd")
            shd.set(qn("w:val"), "clear")
            shd.set(qn("w:color"), "auto")
            shd.set(qn("w:fill"), hexfill)
            rPr.append(shd)
    return style


def _define_bar_paragraph_style(doc, style_id, display_name, sc, section, default_bar):
    """Define an indented paragraph style with a left bar, read from ``section``.

    The bar lives in the style's pPr (not per paragraph) so editing the one
    style restyles every paragraph that uses it. ``default_bar`` is the bar
    color used when the section sets none.
    """
    style = _define_paragraph_style(
        doc,
        style_id,
        display_name=display_name,
        space_after_pt=sc.num(section, "space_after_pt", 4),
        left_indent_in=sc.num(section, "indent_in", 0.25),
    )
    pPr = style.element.get_or_add_pPr()
    existing_bdr = pPr.find(qn("w:pBdr"))
    if existing_bdr is not None:
        pPr.remove(existing_bdr)
    pBdr = _build_blockquote_pBdr(
        color=sc.text(section, "bar_color", default_bar),
        width_pt=sc.num(section, "bar_width_pt", 2.25),
        gap_pt=sc.num(section, "bar_gap_pt", 12),
    )
    # w:pBdr must precede w:shd/w:spacing/w:ind in pPr (schema order); insert it
    # before whichever of those exists, else append.
    following = None
    for tag in ("w:shd", "w:spacing", "w:ind"):
        following = pPr.find(qn(tag))
        if following is not None:
            break
    if following is not None:
        following.addprevious(pBdr)
    else:
        pPr.append(pBdr)
    # Surface it in Word's Styles gallery / pane (priority just after headings).
    _mark_style_visible(style, priority=20)
    return style


def _build_styles(doc, sc: "StyleConfig", with_comment_style: bool = False):
    """Generate the document default font + all named styles from config.

    Runs once at the start of ``build_docx`` before any content is added, so
    every paragraph/run can reference a style by name. The ``MdComment`` style
    is defined only when ``with_comment_style`` is true.
    """
    # 1. Document default font: everything inherits this unless overridden.
    _set_default_font(doc, sc.top("font", "Aptos"))

    # 2. Normal (body). font=None => inherit the document default.
    _define_paragraph_style(
        doc,
        "Normal",
        font=sc.text("body", "font"),
        size_pt=sc.num("body", "size_pt", 11),
        color=sc.color("body", "color", default="000000"),
        space_before_pt=sc.num("body", "space_before_pt", 0),
        space_after_pt=sc.num("body", "space_after_pt", 8),
        line_spacing=sc.num("body", "line_spacing", 1.15),
        base=None,
    )

    # 3. Heading 1..6. Own font wins; otherwise inherit the top-level
    #    heading_font (so the heading face is set in one place).
    heading_font = sc.top("heading_font", "Aptos Display")
    for level in range(1, 7):
        h = sc.heading(level)
        own_font = h.get("font")
        font = own_font if own_font is not None else heading_font
        heading_style = _define_paragraph_style(
            doc,
            f"Heading {level}",
            font=font,
            size_pt=_coerce_number(h.get("size_pt"), 11, f"headings.{level}.size_pt"),
            color=_coerce_color(h.get("color"), "000000", f"headings.{level}.color"),
            bold=bool(h.get("bold", False)),
            italic=bool(h.get("italic", False)),
            space_before_pt=_coerce_number(
                h.get("space_before_pt"), 0, f"headings.{level}.space_before_pt"
            ),
            space_after_pt=_coerce_number(
                h.get("space_after_pt"), 0, f"headings.{level}.space_after_pt"
            ),
            outline_level=level - 1,
        )
        # Optional under-heading rule (bottom border on the style).
        rule = h.get("rule")
        if isinstance(rule, dict):
            _style_bottom_rule(
                heading_style,
                width_pt=_coerce_number(
                    rule.get("width_pt"), 1.0, f"headings.{level}.rule.width_pt"
                ),
                color=_as_hex(rule.get("color")) or "000000",
                space_pt=_coerce_number(
                    rule.get("space_pt"), 2, f"headings.{level}.rule.space_pt"
                ),
            )

    # 4. Blockquote paragraph style (indent + spacing + the left bar). Folding
    #    the bar into the style's pPr — rather than stamping it on each
    #    paragraph — makes the whole blockquote look editable in Word by editing
    #    the one style.
    _define_bar_paragraph_style(
        doc,
        STYLE_QUOTE,
        STYLE_DISPLAY_NAMES[STYLE_QUOTE],
        sc,
        "blockquote",
        "999999",
    )

    # 4b. Comment note style (same geometry as blockquote, orange bar), only
    #     when the document actually contains comment blocks.
    if with_comment_style:
        _define_bar_paragraph_style(
            doc,
            STYLE_COMMENT,
            STYLE_DISPLAY_NAMES[STYLE_COMMENT],
            sc,
            "comment",
            "E36C09",
        )

    # 5. Code-block paragraph style. The shaded box (four-sided border + fill)
    #    lives IN the style's pPr so it's editable in Word.
    #    The box border carries a w:space (from padding_pt) that offsets the
    #    border OUTWARD from the text. To keep the box's left edge flush with
    #    body text, indent the paragraph left by that same padding; the right
    #    inset is padding + the requested right inset so the box stops short of
    #    the margin.
    cb_pad_pt = sc.num("code_block", "padding_pt", 6)
    cb_pad_in = cb_pad_pt / 72.0
    cb_right_inset = sc.num("code_block", "indent_in", 0.25)
    cb_fill = sc.text("code_block", "fill", "F2F2F2")
    code_style = _define_paragraph_style(
        doc,
        STYLE_CODE,
        display_name=STYLE_DISPLAY_NAMES[STYLE_CODE],
        font=sc.text("code_block", "font", "Consolas"),
        size_pt=sc.num("code_block", "size_pt", 9),
        space_before_pt=sc.num("code_block", "space_before_pt", 8),
        space_after_pt=sc.num("code_block", "space_after_pt", 8),
        left_indent_in=cb_pad_in,
        right_indent_in=cb_right_inset + cb_pad_in,
    )
    _apply_code_box_to_pPr(code_style.element.get_or_add_pPr(), cb_fill, cb_pad_pt)
    _mark_style_visible(code_style, priority=21)

    # 5b. Code-block title/caption style (the language label). Based on Code
    #     Block so it inherits the box/indent/shading; overrides just the run
    #     look (small italic gray). ``next`` returns to Code Block after it.
    caption_cfg = sc.section("code_block").get("caption", {}) or {}
    title_style = _define_paragraph_style(
        doc,
        STYLE_CODE_TITLE,
        display_name=STYLE_DISPLAY_NAMES[STYLE_CODE_TITLE],
        base=STYLE_CODE,
        size_pt=_coerce_number(
            caption_cfg.get("size_pt"), 8, "code_block.caption.size_pt"
        ),
        color=_coerce_color(
            caption_cfg.get("color"), "808080", "code_block.caption.color"
        ),
        italic=bool(caption_cfg.get("italic", True)),
    )
    # "next style" = Code Block, so Enter after a title continues code.
    # w:next must sit after w:basedOn (schema order), before pPr/rPr.
    tel = title_style.element
    existing_next = tel.find(qn("w:next"))
    if existing_next is not None:
        tel.remove(existing_next)
    tnext = OxmlElement("w:next")
    tnext.set(qn("w:val"), STYLE_CODE)
    based = tel.find(qn("w:basedOn"))
    if based is not None:
        based.addnext(tnext)
    else:
        name_el = tel.find(qn("w:name"))
        (name_el if name_el is not None else tel).addnext(
            tnext
        ) if name_el is not None else tel.insert(0, tnext)
    _mark_style_visible(title_style, priority=21)

    # 6. Inline-code character style (monospace font/size, optional color/fill).
    code_char_style = _define_char_style(
        doc,
        STYLE_CODE_CHAR,
        display_name=STYLE_DISPLAY_NAMES[STYLE_CODE_CHAR],
        font=sc.text("inline_code", "font", "Consolas"),
        size_pt=sc.num("inline_code", "size_pt", 10),
        color=sc.color("inline_code", "color"),
        fill=sc.text("inline_code", "fill"),
    )
    _mark_style_visible(code_char_style, priority=22)

    # 8. Hyperlink character style (color + underline from links.*).
    _define_char_style(
        doc,
        STYLE_HYPERLINK,
        color=sc.color("links", "color", default="0563C1"),
        underline=sc.flag("links", "underline", True),
    )

    # 9. Declutter Word's gallery: hide the many template quick styles we never
    #    apply (Title, Subtitle, Quote, Intense Quote, List Paragraph, etc.),
    #    leaving only our styles and the essential headings/Normal.
    _prune_gallery_styles(doc)


def _apply_paragraph_format(
    paragraph,
    *,
    space_before_pt=None,
    space_after_pt=None,
    line_spacing=None,
    left_indent_in=None,
):
    """Apply direct paragraph-format properties, skipping any left as ``None``."""
    pf = paragraph.paragraph_format
    if space_before_pt is not None:
        pf.space_before = Pt(space_before_pt)
    if space_after_pt is not None:
        pf.space_after = Pt(space_after_pt)
    if line_spacing is not None:
        pf.line_spacing = line_spacing
    if left_indent_in is not None:
        pf.left_indent = Inches(left_indent_in)


def _apply_run_format(
    run,
    *,
    font=None,
    size_pt=None,
    color=None,
    bold=None,
    italic=None,
    strike=None,
    fill=None,
):
    """Apply direct run/character formatting, skipping any left as ``None``.

    ``color`` and ``fill`` accept an ``RGBColor`` (or hex string); ``fill`` adds
    run-level shading via ``w:shd`` on the run properties.
    """
    if font is not None:
        run.font.name = font
    if size_pt is not None:
        run.font.size = Pt(size_pt)
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.italic = italic
    if strike is not None:
        run.font.strike = strike
    if color is not None:
        run.font.color.rgb = (
            color
            if isinstance(color, RGBColor)
            else RGBColor.from_string(str(color).upper())
        )
    if fill is not None:
        hexfill = _as_hex(fill)
        if hexfill:
            rPr = run._r.get_or_add_rPr()
            existing = rPr.find(qn("w:shd"))
            if existing is not None:
                rPr.remove(existing)
            shd = OxmlElement("w:shd")
            shd.set(qn("w:val"), "clear")
            shd.set(qn("w:color"), "auto")
            shd.set(qn("w:fill"), hexfill)
            rPr.append(shd)


def _content_width_emu(paragraph):
    """Return the usable content width (page width minus margins) in EMU.

    Falls back to 6.5 inches when section geometry is unavailable.
    """
    try:
        section = paragraph.part.document.sections[0]
        width = section.page_width - section.left_margin - section.right_margin
        if width and width > 0:
            return width
    except Exception:
        pass
    return Inches(6.5)


# Remote-image fetch limits. Kept conservative so a slow or oversized response
# can't stall or blow up a conversion. python-docx only accepts raster formats
# (PNG/JPEG/GIF/BMP/TIFF); anything else falls back to alt text.
REMOTE_IMAGE_TIMEOUT = 10  # seconds
REMOTE_IMAGE_MAX_BYTES = 10 * 1024 * 1024  # 10 MiB


def _fetch_remote_image(url: str):
    """Download a remote image and return it as a ``BytesIO`` stream.

    Enforces a timeout and a maximum size. Raises on any network error, an
    oversized response, or a non-image content type; callers are expected to
    catch and fall back to alt text.
    """
    req = urllib.request.Request(url, headers={"User-Agent": "md-to-docx"})
    with urllib.request.urlopen(req, timeout=REMOTE_IMAGE_TIMEOUT) as resp:
        content_type = (resp.headers.get("Content-Type") or "").lower()
        if content_type and not content_type.startswith("image/"):
            raise ValueError(f"not an image content type: {content_type!r}")
        # Read one byte past the cap so we can detect an over-limit response.
        data = resp.read(REMOTE_IMAGE_MAX_BYTES + 1)
    if len(data) > REMOTE_IMAGE_MAX_BYTES:
        raise ValueError("remote image exceeds size limit")
    return io.BytesIO(data)


def _add_image(paragraph, src: str, alt: str, base_dir=None, allow_remote=False):
    """Embed an image into ``paragraph``; fall back to alt text otherwise.

    Local files are resolved against ``base_dir``. Remote ``http(s)`` sources are
    fetched only when ``allow_remote`` is true (opt-in), subject to a timeout and
    size cap. Missing/unreadable files, disallowed or failed remote fetches, and
    unsupported formats render the alt text (or a visible placeholder) instead of
    raising, so a bad image never aborts the conversion. Images wider than the
    content area are scaled down to fit while preserving aspect ratio.
    """

    def _fallback():
        paragraph.add_run(alt or "[image]")

    def _embed(image_source):
        run = paragraph.add_run()
        # Add at natural size first so we can measure, then cap the width.
        picture = run.add_picture(image_source)
        max_width = _content_width_emu(paragraph)
        if picture.width and picture.width > max_width:
            ratio = max_width / picture.width
            picture.width = int(picture.width * ratio)
            picture.height = int(picture.height * ratio)

    # Remote source.
    if re.match(r"^https?://", src, re.IGNORECASE):
        if not allow_remote:
            _fallback()
            return
        try:
            _embed(_fetch_remote_image(src))
        except Exception:
            # Network error, timeout, oversize, unsupported/corrupt format, etc.
            _fallback()
        return

    # Local source.
    path = Path(src)
    if not path.is_absolute() and base_dir is not None:
        path = Path(base_dir) / path

    if not path.is_file():
        _fallback()
        return

    try:
        _embed(str(path))
    except Exception:
        # Unreadable/corrupt image, unsupported format, etc.
        _fallback()


# CommonMark backslash escapes: a backslash before ASCII punctuation makes that
# punctuation literal (it cannot start emphasis, a link, code, etc.). We hide
# escaped punctuation inside a \x00ESC\x00<codepoint>\x00 sentinel so none of the
# inline regexes below can match it, then restore the literal character when the
# text is finally emitted as a run (see _unescape_sentinels / _emit_run).
_ASCII_PUNCT = r"""!"#$%&'()*+,\-./:;<=>?@[\\\]^_`{|}~"""
_ESCAPE_RE = re.compile(r"\\([" + _ASCII_PUNCT + r"])")


def _escape_punct(text: str) -> str:
    """Replace ``\\<punct>`` with an ESC sentinel so it survives inline parsing.

    A backslash before a non-punctuation character is left untouched (CommonMark
    treats it as a literal backslash).
    """
    return _ESCAPE_RE.sub(lambda m: f"\x00ESC\x00{ord(m.group(1))}\x00", text)


def _unescape_sentinels(text: str) -> str:
    """Restore ESC sentinels produced by :func:`_escape_punct` to literal chars."""
    if "\x00ESC\x00" not in text:
        return text
    return re.sub(r"\x00ESC\x00(\d+)\x00", lambda m: chr(int(m.group(1))), text)


def add_formatted_text(
    paragraph,
    text: str,
    anchors: dict = None,
    base_dir=None,
    allow_remote_images=False,
    link_ctx=None,
):
    """Add text to a paragraph, handling **bold**, *italic*, `code`, links, and \\n line breaks.

    Link handling:
    - ``[text](#anchor)`` and ``[[#Heading]]`` / ``[[#Heading|alias]]`` resolve to
      internal hyperlinks pointing at heading bookmarks (used for a clickable TOC).
    - ``[text](http...)`` becomes an external hyperlink.
    - Other ``[[wiki links]]`` degrade to plain text (as before).

    ``base_dir`` is the directory used to resolve relative image paths (see
    :func:`_add_image`); it defaults to the current working directory.
    ``allow_remote_images`` enables fetching ``http(s)`` image sources.

    ``link_ctx`` (a :class:`LinkContext`) enables sibling Markdown links and
    ``[[Note...]]`` wiki links as hyperlinks to ``.docx`` targets. With ``None``
    or a disabled context, the pre-feature behaviour is used unchanged.
    """
    links_on = link_ctx is not None and link_ctx.enabled
    # Hide backslash-escaped punctuation before any tokenization so escaped
    # markers (e.g. ``\*not italic\*``) cannot start a construct.
    text = _escape_punct(text)

    # Internal Obsidian heading links: [[#Heading]] or [[#Heading|alias]]
    def _obsidian_heading_link(m):
        target = m.group(1)
        alias = m.group(2) or target
        # Placeholder token; resolved during segment rendering below
        return f"\x00LINK\x00{target}\x00{alias}\x00"

    text = re.sub(
        r"\[\[#([^|\]]+)\|([^\]]+)\]\]",
        lambda m: f"\x00LINK\x00#{m.group(1)}\x00{m.group(2)}\x00",
        text,
    )
    text = re.sub(
        r"\[\[#([^\]]+)\]\]",
        lambda m: f"\x00LINK\x00#{m.group(1)}\x00{m.group(1)}\x00",
        text,
    )

    # Images ![alt](src) -> IMG token. Done BEFORE links so the leading '!' is
    # consumed and the src/alt aren't mistaken for a plain link.
    text = re.sub(
        r"!\[([^\]]*)\]\(([^)]+)\)",
        lambda m: f"\x00IMG\x00{m.group(2)}\x00{m.group(1)}\x00",
        text,
    )

    # Standard markdown links [text](target) -> placeholder token
    text = re.sub(
        r"\[([^\]]+)\]\(([^)]+)\)",
        lambda m: f"\x00LINK\x00{m.group(2)}\x00{m.group(1)}\x00",
        text,
    )

    # Angle autolinks <https://...> / <mailto:...> -> LINK token (label == URL).
    text = re.sub(
        r"<((?:https?://|mailto:)[^>\s]+)>",
        lambda m: f"\x00LINK\x00{m.group(1)}\x00{m.group(1)}\x00",
        text,
    )

    if links_on:
        # Wiki links to other notes become WIKI tokens; malformed ones
        # ([[]], [[Note|]]) stay as written; anything that cannot be carried in
        # a token (control sentinels, newlines) is flattened to its label.
        def _wiki_token(m):
            inner = m.group(1)
            wiki = wiki_parts(inner)
            if wiki is None:
                return m.group(0)
            if not wiki.note or "\x00" in inner or "\n" in inner:
                if "|" in inner:
                    return inner.partition("|")[2]
                return inner.split("/")[-1]
            return f"\x00WIKI\x00{inner}\x00"

        text = re.sub(r"\[\[([^\]]+)\]\]", _wiki_token, text)
    else:
        # Remaining (non-heading) wiki links: [[path/page]] -> page, [[page|alias]] -> alias
        text = re.sub(
            r"\[\[([^|\]]+)\|([^\]]+)\]\]", r"\2", text
        )  # [[target|alias]] -> alias
        text = re.sub(
            r"\[\[([^\]]+)\]\]", lambda m: m.group(1).split("/")[-1], text
        )  # [[path/page]] -> page

    # Split on newlines first to handle line breaks
    segments = text.split("\n")
    for seg_idx, segment in enumerate(segments):
        if seg_idx > 0:
            # Add a line break between segments
            paragraph.add_run().add_break()

        # Split out link/image placeholders so they aren't chopped by the emphasis regex
        link_parts = re.split(
            r"(\x00WIKI\x00[^\x00]*\x00"
            r"|(?:\x00LINK\x00|\x00IMG\x00)[^\x00]*\x00[^\x00]*\x00)",
            segment,
        )
        for lp in link_parts:
            img_match = re.match(r"\x00IMG\x00([^\x00]*)\x00([^\x00]*)\x00", lp)
            if img_match:
                src = _unescape_sentinels(img_match.group(1)).strip()
                alt = _unescape_sentinels(img_match.group(2))
                _add_image(
                    paragraph, src, alt, base_dir, allow_remote=allow_remote_images
                )
                continue

            wiki_match = (
                re.match(r"\x00WIKI\x00([^\x00]*)\x00$", lp) if links_on else None
            )
            if wiki_match:
                inner = wiki_match.group(1)
                rewritten = rewrite_wiki_link(inner, link_ctx)
                if rewritten is not None:
                    rw, wlabel = rewritten
                    runs = parse_label_runs(wlabel)
                    if runs:
                        _add_document_hyperlink(paragraph, rw.target, rw.anchor, runs)
                        continue
                    wlabel = _unescape_sentinels(wlabel)
                else:
                    wlabel = inner.split("/")[-1]
                paragraph.add_run(wlabel)
                continue

            link_match = re.match(r"\x00LINK\x00([^\x00]*)\x00([^\x00]*)\x00", lp)
            if link_match:
                target = _unescape_sentinels(link_match.group(1))
                label = _unescape_sentinels(link_match.group(2))
                bookmark = _resolve_internal_anchor(target, anchors)
                if bookmark:
                    _add_internal_hyperlink(paragraph, label, bookmark)
                    continue
                rewritten = rewrite_link(target, link_ctx)
                runs = (
                    parse_label_runs(link_match.group(2))
                    if rewritten is not None
                    else None
                )
                if rewritten is not None and runs:
                    _add_document_hyperlink(
                        paragraph, rewritten.target, rewritten.anchor, runs
                    )
                elif re.match(r"^(https?://|mailto:)", target.strip()):
                    _add_external_hyperlink(paragraph, label, target.strip())
                else:
                    # Unresolved internal anchor or relative link: render label as plain text
                    paragraph.add_run(label)
                continue

            # Render emphasis/code recursively so nested markers combine, e.g.
            # **`code`** is both bold and monospace, or ***bold italic***.
            _render_inline(paragraph, lp)


# Inline-emphasis tokens, ordered so the longest/most-specific markers win.
# Each entry: (compiled regex, formatting flag to add, whether inner text is
# itself markdown that should be re-processed). Code spans are literal — their
# contents are not re-parsed for emphasis.
# Underscore emphasis follows CommonMark's intra-word rule: an underscore
# delimiter is only a valid opener/closer at a word boundary. This prevents
# identifiers like ``date_updated`` or ``snake_case`` from being italicized.
# The delimiter must be preceded by start-of-string or a non-word char, and
# followed by start-of-string or a non-word char on the closing side. Asterisk
# emphasis has no such restriction (it may appear mid-word).
_INLINE_PATTERNS = [
    (re.compile(r"\*\*\*(.+?)\*\*\*", re.DOTALL), ("bold", "italic"), True),
    (
        re.compile(r"(?<![\w_])___(?!_)(.+?)(?<!_)___(?![\w_])", re.DOTALL),
        ("bold", "italic"),
        True,
    ),
    (re.compile(r"\*\*(.+?)\*\*", re.DOTALL), ("bold",), True),
    (
        re.compile(r"(?<![\w_])__(?!_)(.+?)(?<!_)__(?![\w_])", re.DOTALL),
        ("bold",),
        True,
    ),
    (re.compile(r"`([^`]+)`", re.DOTALL), ("code",), False),
    # Strikethrough (GFM). Placed after code so a ``~~`` inside a code span stays
    # literal, mirroring how emphasis is ignored inside code.
    (re.compile(r"~~(.+?)~~", re.DOTALL), ("strike",), True),
    (re.compile(r"\*(.+?)\*", re.DOTALL), ("italic",), True),
    (
        re.compile(r"(?<![\w_])_(?!_)(.+?)(?<!_)_(?![\w_])", re.DOTALL),
        ("italic",),
        True,
    ),
]


# Bare URL matcher for autolinking running text. Trailing punctuation is
# trimmed separately so a URL at the end of a sentence doesn't swallow the
# period/paren/etc.
_BARE_URL_RE = re.compile(r"https?://[^\s<>()]+")
_URL_TRAILING_PUNCT = ".,;:!?)]}'\""


def _apply_run_flags(run, flags):
    """Apply the accumulated formatting flags to a run, using the active style.

    Normal runs inherit their font/size/color from the paragraph style (or the
    document default) — we do NOT stamp those properties directly. Only emphasis
    (bold/italic/strike) and the inline-code character style are set here.
    """
    if "bold" in flags:
        run.bold = True
    if "italic" in flags:
        run.italic = True
    if "strike" in flags:
        run.font.strike = True
    if "code" in flags:
        # Apply the inline-code character style so inline code is monospace.
        try:
            run.style = run.part.document.styles[STYLE_DISPLAY_NAMES[STYLE_CODE_CHAR]]
        except (KeyError, Exception):
            # Fallback: stamp the code font directly if the style is missing.
            sc = _ACTIVE_STYLE
            _apply_run_format(
                run,
                font=sc.text("inline_code", "font", "Consolas"),
                size_pt=sc.num("inline_code", "size_pt", 10),
                color=sc.color("inline_code", "color"),
                fill=sc.text("inline_code", "fill"),
            )


def _emit_run(paragraph, text, flags):
    """Add a run with the accumulated formatting flags applied.

    Non-code text is scanned for bare URLs, which become external hyperlinks.
    URLs inside a code span are left literal.
    """
    if text == "":
        return
    # Restore any backslash-escaped punctuation hidden during inline parsing.
    text = _unescape_sentinels(text)
    if text == "":
        return

    # Inside a code span, don't linkify — emit a single styled run verbatim.
    if "code" in flags:
        _apply_run_flags(paragraph.add_run(text), flags)
        return

    # Split the text around bare URLs, emitting external hyperlinks for them and
    # normally-styled runs for the rest.
    pos = 0
    for m in _BARE_URL_RE.finditer(text):
        url = m.group(0)
        # Trim trailing sentence punctuation off the URL, leaving it as text.
        trimmed = url.rstrip(_URL_TRAILING_PUNCT)
        trailing = url[len(trimmed) :]
        before = text[pos : m.start()]
        if before:
            _apply_run_flags(paragraph.add_run(before), flags)
        _add_external_hyperlink(paragraph, trimmed, trimmed)
        if trailing:
            _apply_run_flags(paragraph.add_run(trailing), flags)
        pos = m.end()
    remainder = text[pos:]
    if remainder:
        _apply_run_flags(paragraph.add_run(remainder), flags)


def _render_inline(paragraph, text, flags=frozenset()):
    """Recursively render inline markdown emphasis/code, stacking formatting.

    Finds the earliest emphasis or code token, emits the text before it with the
    current flags, then recurses into the token's inner content with the added
    flag so combinations like **`code`** (bold + monospace) or ***bold italic***
    render correctly. Code spans are treated as literal and not re-parsed.
    """
    for seg_text, seg_flags in _iter_inline_segments(text, flags):
        _emit_run(paragraph, seg_text, seg_flags)


def _iter_inline_segments(text, flags=frozenset()):
    """Yield ``(text, flags)`` segments from the inline emphasis/code tokenizer.

    Finds the earliest emphasis or code token, yields the text before it with
    the current flags, recurses into the token's inner content with the added
    flag, then continues with whatever follows. Code spans are not re-parsed.
    Segments may be empty; callers skip those.
    """
    # Find the earliest-matching pattern in the text.
    best = None  # (start, match, add_flags, recurse_inner)
    for pattern, add_flags, recurse_inner in _INLINE_PATTERNS:
        m = pattern.search(text)
        if m is not None and (best is None or m.start() < best[0]):
            best = (m.start(), m, add_flags, recurse_inner)

    if best is None:
        yield text, flags
        return

    start, m, add_flags, recurse_inner = best
    # Text before the token keeps the current flags.
    yield text[:start], flags

    new_flags = flags.union(add_flags)
    inner = m.group(1)
    if recurse_inner:
        yield from _iter_inline_segments(inner, new_flags)
    else:
        yield inner, new_flags

    # Continue with whatever follows the token.
    yield from _iter_inline_segments(text[m.end() :], flags)


@dataclass(frozen=True)
class RunSpec:
    text: str
    flags: frozenset  # inline formats active for this run


# Nested constructs inside a hyperlink label, flattened to their visible text.
_LABEL_LINK_RE = re.compile(r"\x00LINK\x00[^\x00]*\x00([^\x00]*)\x00")
_LABEL_MD_LINK_RE = re.compile(r"(?<!!)\[([^\[\]]*)\]\([^()\s]*\)")


def parse_label_runs(label):
    """Split a hyperlink label into formatted :class:`RunSpec` items.

    Uses the same tokenizer as :func:`_render_inline`. Nested links are
    flattened to their label text. Adjacent segments with equal flags merge, so
    an unformatted label yields exactly one run; an empty label yields none.
    """
    label = _LABEL_LINK_RE.sub(r"\1", label)
    label = _LABEL_MD_LINK_RE.sub(r"\1", label)
    runs = []
    for seg_text, seg_flags in _iter_inline_segments(label):
        seg_text = _unescape_sentinels(seg_text)
        if seg_text == "":
            continue
        if runs and runs[-1].flags == seg_flags:
            runs[-1] = RunSpec(runs[-1].text + seg_text, seg_flags)
        else:
            runs.append(RunSpec(seg_text, frozenset(seg_flags)))
    return runs


def _make_element(tag, **attrs):
    """Create an OxmlElement with w: namespace attributes."""
    el = OxmlElement(tag)
    for k, v in attrs.items():
        el.set(qn(f"w:{k}"), v)
    return el


# Blockquote left-bar styling. Matches the "Blockquote Example" in the template
# (see create_template.py): a gray vertical bar on the left plus a hanging indent.
BLOCKQUOTE_BAR_COLOR = "999999"  # medium gray vertical bar
BLOCKQUOTE_BAR_SIZE = "18"  # border thickness in eighths of a point (~2.25pt)
BLOCKQUOTE_BAR_SPACE = "12"  # space between bar and text, in points


def _build_blockquote_pBdr(color=BLOCKQUOTE_BAR_COLOR, width_pt=2.25, gap_pt=12):
    """Build a ``w:pBdr`` with a single left bar for a blockquote.

    ``width_pt`` is the bar thickness in points (converted to the eighths-of-a-
    point ``sz`` unit); ``gap_pt`` is the space between bar and text in points.
    Shared by the ``MdQuote`` style generator and the direct-formatting helper.
    """
    pBdr = OxmlElement("w:pBdr")
    sz = str(max(1, int(round(width_pt * 8))))  # points -> eighths of a point
    left = _make_element(
        "w:left",
        val="single",
        sz=sz,
        space=str(int(round(gap_pt))),
        color=_as_hex(color) or "999999",
    )
    pBdr.append(left)
    return pBdr


def _apply_blockquote_bar(
    paragraph, color=BLOCKQUOTE_BAR_COLOR, width_pt=2.25, gap_pt=12
):
    """Add a left vertical bar (paragraph border) to a blockquote paragraph.

    Applied as a direct border. Kept for callers that style a paragraph without
    the ``MdQuote`` style; normal blockquotes now get the bar from the style.
    """
    pPr = paragraph._p.get_or_add_pPr()
    # Remove any existing borders so repeated calls stay idempotent.
    existing = pPr.find(qn("w:pBdr"))
    if existing is not None:
        pPr.remove(existing)
    pPr.append(_build_blockquote_pBdr(color=color, width_pt=width_pt, gap_pt=gap_pt))


# Code-block styling: a light gray fill plus a same-color border on all four
# sides. The border's w:space attribute (in points) is what gives the code text
# breathing room inside the shaded box — Word has no separate padding property
# for shading, so a matching-color border is the standard way to fake it.
CODE_BLOCK_FILL = "F2F2F2"  # light gray background
CODE_BLOCK_BORDER_SPACE = "6"  # padding between border and text, in points


def _apply_code_block_box(
    paragraph, fill=CODE_BLOCK_FILL, space=CODE_BLOCK_BORDER_SPACE
):
    """Give a code paragraph a shaded background with interior padding (direct).

    Kept as a direct-formatting utility; the normal render path now carries the
    box on the ``Code Block`` style instead. Delegates to the shared builder.
    """
    _apply_code_box_to_pPr(
        paragraph._p.get_or_add_pPr(),
        fill,
        _coerce_number(space, 6, "code_block.padding_pt"),
    )


def _split_table_row(line: str):
    """Split a markdown table row into cell strings.

    Splits on unescaped ``|`` only, so ``\\|`` is treated as a literal pipe
    inside a cell (GFM). The escaped pipe is unescaped to ``|`` in the result,
    and ``<br>`` is converted to a newline so it renders as an in-cell line
    break. Leading/trailing empty cells (from the surrounding ``|``) are dropped.
    """
    # Split on a pipe not preceded by a backslash.
    parts = re.split(r"(?<!\\)\|", line)
    # Drop the empty first/last segments produced by the leading/trailing pipe.
    if parts and parts[0].strip() == "":
        parts = parts[1:]
    if parts and parts[-1].strip() == "":
        parts = parts[:-1]
    cells = []
    for c in parts:
        c = c.replace("\\|", "|")  # literal pipe
        c = re.sub(r"<br\s*/?>", "\n", c, flags=re.IGNORECASE)  # in-cell break
        cells.append(c.strip())
    return cells


def _parse_table_alignments(separator_line: str):
    """Parse a markdown table separator row into per-column alignments.

    Returns a list of ``WD_ALIGN_PARAGRAPH`` values (or ``None`` for the default
    left) — one per column. Alignment comes from the colons in each cell:
    ``:---`` left, ``:---:`` center, ``---:`` right, ``---`` unspecified (None).
    """
    aligns = []
    cells = separator_line.strip().split("|")[1:-1]
    for cell in cells:
        c = cell.strip()
        left = c.startswith(":")
        right = c.endswith(":")
        if left and right:
            aligns.append(WD_ALIGN_PARAGRAPH.CENTER)
        elif right:
            aligns.append(WD_ALIGN_PARAGRAPH.RIGHT)
        elif left:
            aligns.append(WD_ALIGN_PARAGRAPH.LEFT)
        else:
            aligns.append(None)  # unspecified -> default (left)
    return aligns


def _apply_custom_table_style(doc, table, sc: "StyleConfig"):
    """Apply direct table formatting (borders, margins, width) from config.

    No named table style is referenced; borders are drawn directly via
    ``w:tblBorders`` so the look is fully controlled by ``table.*``.
    """
    border = sc.section("table").get("border", {}) or {}
    b_style = border.get("style", "single")
    b_color = _as_hex(border.get("color")) or "808080"
    b_size = str(
        max(
            2,
            int(
                round(
                    _coerce_number(
                        border.get("width_pt"), 0.75, "table.border.width_pt"
                    )
                    * 8
                )
            ),
        )
    )
    # Which edges get a visible line; any others are explicitly turned off.
    enabled_edges = border.get("edges")
    if enabled_edges is None:
        enabled_edges = ["insideH"]
    enabled_edges = set(enabled_edges)

    margins = sc.section("table").get("cell_margins_pt", {}) or {}

    def _pt_to_dxa(v, d):
        return str(int(round(_coerce_number(v, d, "table.cell_margins_pt") * 20)))

    tbl = table._tbl
    tblPr = tbl.find(qn("w:tblPr"))
    if tblPr is None:
        tblPr = OxmlElement("w:tblPr")
        tbl.insert(0, tblPr)

    # Draw only the enabled edges; disabled edges are set to 'nil' so no line
    # shows (this is how you get a horizontal-rules-only table).
    existing_bdr = tblPr.find(qn("w:tblBorders"))
    if existing_bdr is not None:
        tblPr.remove(existing_bdr)
    tblBorders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        if edge in enabled_edges:
            tblBorders.append(
                _make_element(
                    f"w:{edge}", val=b_style, sz=b_size, space="0", color=b_color
                )
            )
        else:
            tblBorders.append(_make_element(f"w:{edge}", val="nil"))
    tblPr.append(tblBorders)

    # tblLook: emphasize first row/column.
    existing_look = tblPr.find(qn("w:tblLook"))
    if existing_look is not None:
        tblPr.remove(existing_look)
    tblPr.append(
        _make_element(
            "w:tblLook",
            val="04A0",
            firstRow="1",
            lastRow="0",
            firstColumn="1",
            lastColumn="0",
            noHBand="0",
            noVBand="1",
        )
    )

    # Cell margins from config (points -> dxa).
    existing_mar = tblPr.find(qn("w:tblCellMar"))
    if existing_mar is not None:
        tblPr.remove(existing_mar)
    tblCellMar = OxmlElement("w:tblCellMar")
    tblCellMar.append(
        _make_element("w:top", w=_pt_to_dxa(margins.get("top"), 3.6), type="dxa")
    )
    tblCellMar.append(
        _make_element("w:left", w=_pt_to_dxa(margins.get("left"), 5.4), type="dxa")
    )
    tblCellMar.append(
        _make_element("w:bottom", w=_pt_to_dxa(margins.get("bottom"), 3.6), type="dxa")
    )
    tblCellMar.append(
        _make_element("w:right", w=_pt_to_dxa(margins.get("right"), 5.4), type="dxa")
    )
    tblPr.append(tblCellMar)

    # Right-only inset: the table is narrowed on the right so it doesn't run the
    # full content width. For the LEFT edge, Word insets cell text from the table
    # border by the cell's left margin; a small positive tblInd equal to that
    # margin lines the table border up so cell text sits near the body margin.
    indent_in = _coerce_number(
        sc.section("table").get("indent_in"), 0.0, "table.indent_in"
    )
    cell_left_dxa = int(_pt_to_dxa(margins.get("left"), 5.4))
    existing_ind = tblPr.find(qn("w:tblInd"))
    if existing_ind is not None:
        tblPr.remove(existing_ind)
    tblPr.append(_make_element("w:tblInd", w=str(cell_left_dxa), type="dxa"))

    # Width: full (100%) or auto.
    existing_w = tblPr.find(qn("w:tblW"))
    if existing_w is not None:
        tblPr.remove(existing_w)
    if sc.text("table", "width", "full") == "full":
        # A full-width table is narrowed by the inset (as a fraction of the
        # content width) so its right edge stops short of the right margin.
        pct = 5000
        if indent_in > 0:
            try:
                section = doc.sections[0]
                content_in = (
                    section.page_width - section.left_margin - section.right_margin
                ) / 914400.0  # EMU -> in
                if content_in > 0:
                    pct = max(0, int(round(5000 * (1 - indent_in / content_in))))
            except Exception:
                pass
        tblPr.append(_make_element("w:tblW", w=str(pct), type="pct"))
    else:
        tblPr.append(_make_element("w:tblW", w="0", type="auto"))

    existing_layout = tblPr.find(qn("w:tblLayout"))
    if existing_layout is not None:
        tblPr.remove(existing_layout)
    tblPr.append(_make_element("w:tblLayout", type="autofit"))


def _apply_table_header(table, sc: "StyleConfig"):
    """Style the header row: bold text, optional fill, and an underline rule.

    The header underline is drawn as a per-cell bottom border so it can be
    heavier/darker than the row rules, matching the reference style.
    """
    header = sc.section("table").get("header", {}) or {}
    if not table.rows:
        return
    make_bold = bool(header.get("bold", True))
    fill = _as_hex(header.get("fill"))
    ul_color = _as_hex(header.get("underline_color")) or "404040"
    ul_size = header.get("underline_width_pt")
    ul_size = (
        str(
            max(
                2,
                int(
                    round(
                        _coerce_number(ul_size, 1.0, "table.header.underline_width_pt")
                        * 8
                    )
                ),
            )
        )
        if ul_size is not None
        else None
    )

    for cell in table.rows[0].cells:
        tcPr = cell._tc.get_or_add_tcPr()
        if fill:
            existing = tcPr.find(qn("w:shd"))
            if existing is not None:
                tcPr.remove(existing)
            shd = OxmlElement("w:shd")
            shd.set(qn("w:val"), "clear")
            shd.set(qn("w:color"), "auto")
            shd.set(qn("w:fill"), fill)
            tcPr.append(shd)
        # Per-cell bottom border = the header underline rule.
        if ul_size is not None:
            existing_bdr = tcPr.find(qn("w:tcBorders"))
            if existing_bdr is not None:
                tcPr.remove(existing_bdr)
            tcBorders = OxmlElement("w:tcBorders")
            tcBorders.append(
                _make_element(
                    "w:bottom", val="single", sz=ul_size, space="0", color=ul_color
                )
            )
            tcPr.append(tcBorders)
        if make_bold:
            for para in cell.paragraphs:
                for run in para.runs:
                    run.bold = True


def _fix_narrow_column_widths(table, available_twips=9360):
    """After cells are populated, set proportional column widths based on content.

    ``available_twips`` is the usable width the columns must sum to (content
    width minus any table indent). Defaults to 6.5in (9360 twips).
    """
    tbl = table._tbl
    num_cols = len(table.columns)
    if num_cols < 2:
        return

    # Calculate max content length per column
    col_max_len = [0] * num_cols
    for row in table.rows:
        for c_idx, cell in enumerate(row.cells):
            if c_idx < num_cols:
                text_len = len(cell.text)
                col_max_len[c_idx] = max(col_max_len[c_idx], text_len)

    # Calculate proportional widths based on content length
    # Use sqrt to dampen the ratio — prevents huge disparities
    import math

    col_weights = [math.sqrt(max(length, 1)) for length in col_max_len]
    total_weight = sum(col_weights)

    col_widths_twips = [int(available_twips * w / total_weight) for w in col_weights]

    # Set gridCol widths in tblGrid
    tblGrid = tbl.find(qn("w:tblGrid"))
    if tblGrid is not None:
        gridCols = tblGrid.findall(qn("w:gridCol"))
        for c_idx, gridCol in enumerate(gridCols):
            if c_idx < num_cols:
                gridCol.set(qn("w:w"), str(col_widths_twips[c_idx]))

    # Set cell widths to match
    for row in table.rows:
        for c_idx, cell in enumerate(row.cells):
            if c_idx < num_cols:
                tcPr = cell._tc.find(qn("w:tcPr"))
                if tcPr is None:
                    tcPr = OxmlElement("w:tcPr")
                    cell._tc.insert(0, tcPr)
                existing_tcW = tcPr.find(qn("w:tcW"))
                if existing_tcW is not None:
                    tcPr.remove(existing_tcW)
                tcW = _make_element("w:tcW", w=str(col_widths_twips[c_idx]), type="dxa")
                tcPr.append(tcW)


def _new_num_id(doc, abstract_num_id):
    """Create a new num entry referencing the given abstractNumId. Returns the new numId.

    Includes a level override to restart numbering at 1, which ensures
    each numbered list block starts fresh.
    """
    numbering_elm = doc.part.numbering_part._element
    nums = numbering_elm.findall(qn("w:num"))
    max_num_id = max((int(n.get(qn("w:numId"))) for n in nums), default=0)
    new_num_id = max_num_id + 1

    new_num = OxmlElement("w:num")
    new_num.set(qn("w:numId"), str(new_num_id))
    new_num.append(_make_element("w:abstractNumId", val=str(abstract_num_id)))

    # Add level override to force restart at 1
    lvl_override = OxmlElement("w:lvlOverride")
    lvl_override.set(qn("w:ilvl"), "0")
    start_override = OxmlElement("w:startOverride")
    start_override.set(qn("w:val"), "1")
    lvl_override.append(start_override)
    new_num.append(lvl_override)

    numbering_elm.append(new_num)
    return new_num_id


def _set_list_numbering(paragraph, num_id: int, ilvl: int = 0):
    """Attach a ``w:numPr`` (numId + level) to a paragraph for list numbering."""
    pPr = paragraph._p.get_or_add_pPr()
    numPr = OxmlElement("w:numPr")
    numPr.append(_make_element("w:ilvl", val=str(ilvl)))
    numPr.append(_make_element("w:numId", val=str(num_id)))
    pPr.append(numPr)


def _get_numbering_element(doc):
    """Return the document's numbering part XML element, creating it if absent.

    A blank ``Document()`` may not ship a numbering part until a list is used;
    ``numbering_part`` on python-docx creates a default one on access.
    """
    return doc.part.numbering_part._element


def _make_list_level(
    ilvl: int,
    num_fmt: str,
    lvl_text: str,
    left_twips: int,
    hanging_twips: int = 360,
    font: str = None,
):
    """Build a ``w:lvl`` element for an abstractNum (bullet or decimal)."""
    lvl = OxmlElement("w:lvl")
    lvl.set(qn("w:ilvl"), str(ilvl))
    lvl.append(_make_element("w:start", val="1"))
    lvl.append(_make_element("w:numFmt", val=num_fmt))
    lvl.append(_make_element("w:lvlText", val=lvl_text))
    lvl.append(_make_element("w:lvlJc", val="left"))
    pPr = OxmlElement("w:pPr")
    ind = OxmlElement("w:ind")
    ind.set(qn("w:left"), str(left_twips))
    ind.set(qn("w:hanging"), str(hanging_twips))
    pPr.append(ind)
    lvl.append(pPr)
    if font:
        rPr = OxmlElement("w:rPr")
        rFonts = OxmlElement("w:rFonts")
        rFonts.set(qn("w:ascii"), font)
        rFonts.set(qn("w:hAnsi"), font)
        rFonts.set(qn("w:cs"), font)
        rFonts.set(qn("w:hint"), "default")
        rPr.append(rFonts)
        lvl.append(rPr)
    return lvl


# abstractNumIds we create in code. Large offset to avoid colliding with any
# default abstracts python-docx may ship.
_ABSTRACT_BULLET = 9001
_ABSTRACT_ORDERED = 9002

# How many nesting levels the bullet/ordered abstracts define. Items deeper than
# this are clamped to the last level when rendered.
_LIST_MAX_LEVELS = 5


def _ensure_numbering(doc, sc: "StyleConfig"):
    """Create our own bullet and decimal abstractNum definitions once per doc.

    Returns ``(bullet_abstract_id, ordered_abstract_id)``. Indents and glyphs
    come from ``lists.*``. Idempotent: only injects if not already present.
    """
    numbering_elm = _get_numbering_element(doc)
    existing_ids = {
        int(a.get(qn("w:abstractNumId")))
        for a in numbering_elm.findall(qn("w:abstractNum"))
    }

    bullet = sc.section("lists").get("bullet", {}) or {}
    # Per-level glyphs and their fonts. Each glyph must live in its paired font
    # (e.g. U+F0B7 exists in Symbol, but U+2022 does not).
    glyphs = bullet.get("glyphs") or ["\uf0b7", "o"]
    # Backward compat: an older single "bullet_font" applies to every level.
    if bullet.get("glyph_fonts"):
        glyph_fonts = bullet["glyph_fonts"]
    else:
        one_font = bullet.get("bullet_font", "Symbol")
        glyph_fonts = [one_font, one_font]
    b_indents = bullet.get("indent_in") or [0.25, 0.5]
    ordered = sc.section("lists").get("ordered", {}) or {}
    o_indent = _coerce_number(ordered.get("indent_in"), 0.5, "lists.ordered.indent_in")

    def _in_to_twips(v):
        return int(round(float(v) * 1440))

    def _glyph(i, fallback):
        return glyphs[i] if i < len(glyphs) else fallback

    def _gfont(i):
        return (
            glyph_fonts[i]
            if i < len(glyph_fonts)
            else (glyph_fonts[-1] if glyph_fonts else "Symbol")
        )

    def _bindent(i, fallback):
        return b_indents[i] if i < len(b_indents) else fallback

    # Both abstracts define this many levels so deeply nested lists render.
    _LIST_LEVELS = _LIST_MAX_LEVELS
    # Default fallbacks for levels beyond the configured glyph/indent arrays:
    # cycle disc/circle/square and step the indent by 0.25" per level.
    _default_glyphs = [
        "\uf0b7",
        "o",
        "\uf0a7",
    ]  # disc, circle, square (Symbol/Wingdings)

    if _ABSTRACT_BULLET not in existing_ids:
        abn = OxmlElement("w:abstractNum")
        abn.set(qn("w:abstractNumId"), str(_ABSTRACT_BULLET))
        for lvl in range(_LIST_LEVELS):
            glyph = _glyph(lvl, _default_glyphs[lvl % len(_default_glyphs)])
            font = _gfont(lvl) if lvl < len(glyph_fonts) else "Symbol"
            indent = _bindent(lvl, 0.25 * (lvl + 1))
            abn.append(
                _make_list_level(lvl, "bullet", glyph, _in_to_twips(indent), font=font)
            )
        # abstractNum must precede num elements; insert at the front.
        numbering_elm.insert(0, abn)

    if _ABSTRACT_ORDERED not in existing_ids:
        abn = OxmlElement("w:abstractNum")
        abn.set(qn("w:abstractNumId"), str(_ABSTRACT_ORDERED))
        for lvl in range(_LIST_LEVELS):
            # Each level numbers independently (%1., %2., ... keyed to its ilvl)
            # and indents one step deeper than the ordered base.
            indent = o_indent + 0.25 * lvl
            abn.append(
                _make_list_level(lvl, "decimal", f"%{lvl + 1}.", _in_to_twips(indent))
            )
        numbering_elm.insert(0, abn)

    return _ABSTRACT_BULLET, _ABSTRACT_ORDERED


_bookmark_id_counter = [0]


def _add_bookmark(paragraph, name: str):
    """Wrap a paragraph's content start with a Word bookmark so internal
    hyperlinks (w:anchor) can jump to it.

    The bookmarkStart is inserted *after* the paragraph's <w:pPr> (paragraph
    properties), not at index 0. OOXML requires <w:pPr> to be the first child
    of <w:p>; inserting the bookmark ahead of it produces a malformed paragraph
    that desktop Word tolerates but strict renderers (SharePoint / Word Online)
    reject — they drop the <w:pPr>, which silently demotes styled headings to
    Normal. Placing the bookmark after pPr keeps the paragraph well-formed."""
    _bookmark_id_counter[0] += 1
    bm_id = str(_bookmark_id_counter[0])
    start = OxmlElement("w:bookmarkStart")
    start.set(qn("w:id"), bm_id)
    start.set(qn("w:name"), name)
    end = OxmlElement("w:bookmarkEnd")
    end.set(qn("w:id"), bm_id)
    p = paragraph._p
    # Insert bookmarkStart directly after <w:pPr> if present, else at the start.
    pPr = p.find(qn("w:pPr"))
    if pPr is not None:
        pPr.addnext(start)
    else:
        p.insert(0, start)
    p.append(end)


def _set_outline_level(paragraph, level: int):
    """Set the paragraph's Word outline level (0-based) for nav pane / bookmarks.

    We no longer use named "Heading N" styles, so we mark the outline level
    directly. This keeps the document navigable and preserves PDF bookmarks.
    """
    pPr = paragraph._p.get_or_add_pPr()
    existing = pPr.find(qn("w:outlineLvl"))
    if existing is not None:
        pPr.remove(existing)
    pPr.append(_make_element("w:outlineLvl", val=str(level - 1)))


_HEADING_LINK_RE = re.compile(r"\[\[[^\]]+\]\]|\[[^\]]+\]\([^)]+\)")


def _add_heading(
    doc,
    text: str,
    level: int,
    sc: "StyleConfig",
    anchors=None,
    base_dir=None,
    allow_remote_images=False,
    link_ctx=None,
):
    """Add a heading using the generated ``Heading N`` paragraph style.

    The style carries font/size/color/bold/italic/spacing and the outline level.
    No direct run formatting is stamped — this is the key difference from the old
    direct-formatting approach.

    A heading that contains link syntax (``[text](target)`` or ``[[wiki]]``) is
    rendered through :func:`add_formatted_text` so the links become hyperlinks.
    Other headings stay a single plain run, exactly as before.
    """
    p = doc.add_paragraph(style=f"Heading {level}")
    if _HEADING_LINK_RE.search(text):
        add_formatted_text(
            p,
            text,
            anchors,
            base_dir=base_dir,
            allow_remote_images=allow_remote_images,
            link_ctx=link_ctx,
        )
    else:
        p.add_run(text)
    return p


def _list_level_indent_twips(doc, abstract_num_id, ilvl):
    """Return ``(left, hanging)`` twips for one level of an abstractNum.

    Falls back to a 0.25" step per level with a 360-twip hanging indent when
    the level or its ``w:ind`` is missing.
    """
    fallback = (360 * (ilvl + 1), 360)
    numbering_elm = _get_numbering_element(doc)
    for abn in numbering_elm.findall(qn("w:abstractNum")):
        if abn.get(qn("w:abstractNumId")) != str(abstract_num_id):
            continue
        for lvl in abn.findall(qn("w:lvl")):
            if lvl.get(qn("w:ilvl")) != str(ilvl):
                continue
            ind = lvl.find(qn("w:pPr") + "/" + qn("w:ind"))
            if ind is None:
                return fallback
            left = int(ind.get(qn("w:left"), fallback[0]))
            hanging = int(ind.get(qn("w:hanging"), 0))
            return left, hanging
    return fallback


def _set_paragraph_indent(paragraph, left_twips, hanging_twips=0):
    """Set a paragraph's left indent, plus an optional hanging indent."""
    pf = paragraph.paragraph_format
    pf.left_indent = Twips(left_twips)
    pf.first_line_indent = Twips(-hanging_twips) if hanging_twips else None


def _render_list_block(
    doc,
    items,
    sc: "StyleConfig",
    anchors,
    bullet_abstract,
    numbered_abstract,
    base_dir=None,
    allow_remote_images=False,
    link_ctx=None,
):
    """Render a (possibly nested) list block into ``doc``.

    ``items`` is the node tree from :func:`_parse_list`. Each node carries its own
    ``ordered`` flag, so bullets, numbered items, and mixed nesting are handled by
    one recursive walk. One bullet numId and one ordered numId are allocated per
    top-level block (lazily) so numbering restarts for each new list.

    Task items (``checked`` is not None) carry no list numbering, so Word shows
    only the checkbox glyph and not a bullet as well. They get the bullet
    level's indent with the glyph in the hanging position. Continuation
    paragraphs (a node's ``paragraphs``) are unnumbered paragraphs indented to
    the item's text, placed in source order among the node's children.
    """
    bullet_after = _coerce_number(
        sc.section("lists").get("bullet", {}).get("space_after_pt"),
        2,
        "lists.bullet.space_after_pt",
    )
    ordered_after = _coerce_number(
        sc.section("lists").get("ordered", {}).get("space_after_pt"),
        2,
        "lists.ordered.space_after_pt",
    )
    num_ids = {}  # "bullet" | "ordered" -> numId, created on first use

    def _walk(nodes, depth):
        # Clamp depth to the deepest level the abstracts define.
        ilvl = min(depth, _LIST_MAX_LEVELS - 1)
        for node in nodes:
            ordered = node.get("ordered", False) if isinstance(node, dict) else False
            checked = node.get("checked") if isinstance(node, dict) else None
            abstract = numbered_abstract if ordered else bullet_abstract
            space_after = ordered_after if ordered else bullet_after
            p = doc.add_paragraph()
            _apply_paragraph_format(p, space_after_pt=space_after)
            if checked is not None:
                # Task item: checkbox glyph in the hanging position, no bullet.
                left, hanging = _list_level_indent_twips(doc, abstract, ilvl)
                _set_paragraph_indent(p, left, hanging)
                p.add_run(("\u2611" if checked else "\u2610") + "\t")
            else:
                key = "ordered" if ordered else "bullet"
                if key not in num_ids:
                    num_ids[key] = _new_num_id(doc, abstract)
                _set_list_numbering(p, num_ids[key], ilvl=ilvl)
            add_formatted_text(
                p,
                node["text"] if isinstance(node, dict) else node,
                anchors,
                base_dir=base_dir,
                allow_remote_images=allow_remote_images,
                link_ctx=link_ctx,
            )
            if not isinstance(node, dict):
                continue
            children = node.get("children") or []
            paras = node.get("paragraphs") or []
            # Interleave children and continuation paragraphs in source order.
            start = 0
            for para in paras:
                cut = min(para.get("after_children", len(children)), len(children))
                if cut > start:
                    _walk(children[start:cut], depth + 1)
                    start = cut
                cp = doc.add_paragraph()
                _apply_paragraph_format(cp, space_after_pt=space_after)
                left, _ = _list_level_indent_twips(doc, abstract, ilvl)
                _set_paragraph_indent(cp, left)
                add_formatted_text(
                    cp,
                    para["text"],
                    anchors,
                    base_dir=base_dir,
                    allow_remote_images=allow_remote_images,
                    link_ctx=link_ctx,
                )
            if start < len(children):
                _walk(children[start:], depth + 1)

    _walk(items, 0)


def build_docx(
    blocks: list,
    output_path: str,
    title=None,
    author=None,
    date=None,
    base_dir=None,
    allow_remote_images=False,
    style=None,
    link_ctx=None,
    announce=True,
):
    """Build the DOCX from parsed blocks, applying named styles from ``style``.

    ``title``, ``author``, and ``date`` are optional document metadata written to
    the file's core properties (Word's Title/Author fields); each is omitted when
    left as ``None``. ``base_dir`` resolves relative image paths; it defaults to
    the current working directory when not supplied. ``allow_remote_images``
    enables fetching ``http(s)`` image sources (off by default). ``style`` is a
    merged style dict (see :func:`load_style`); when ``None`` the built-in
    defaults are used. ``link_ctx`` is an optional :class:`LinkContext`; when it
    is ``None`` or disabled the pre-feature link behaviour and heading bookmark
    names are used. ``announce`` controls the ``Saved:`` line.
    """
    if base_dir is None:
        base_dir = Path.cwd()
    if style is None:
        style = load_style()
    sc = StyleConfig(style)

    # Publish the active style so inline helpers can read body/inline-code config.
    global _ACTIVE_STYLE
    _ACTIVE_STYLE = sc

    # Start from a blank document, generate named styles, then add content.
    doc = Document()
    _apply_page_setup(doc, sc)
    _build_styles(
        doc,
        sc,
        with_comment_style=any(b.get("type") == "comment" for b in blocks),
    )

    # Build the heading anchor map (also tags each heading block with a
    # "_bookmark" name) so TOC links can resolve to real internal hyperlinks.
    links_on = link_ctx is not None and link_ctx.enabled
    anchors = build_heading_anchors(blocks, legacy=not links_on)

    # Create our own list numbering definitions (bullet + decimal) so lists work
    # without a template's numbering part. Each defines several nesting levels.
    bullet_abstract, numbered_abstract = _ensure_numbering(doc, sc)

    for block in blocks:
        if block["type"] in ("h1", "h2", "h3", "h4", "h5", "h6"):
            level = int(block["type"][1])
            h = _add_heading(
                doc,
                block["text"],
                level,
                sc,
                anchors,
                base_dir=base_dir,
                allow_remote_images=allow_remote_images,
                link_ctx=link_ctx,
            )
            if block.get("_bookmark"):
                _add_bookmark(h, block["_bookmark"])

        elif block["type"] == "hr":
            p = doc.add_paragraph()
            _apply_paragraph_format(p, space_after_pt=sc.num("hr", "space_after_pt", 6))
            # Draw the horizontal line as a bottom border, width/color from config.
            if sc.flag("hr", "rule", True):
                sz = str(max(1, int(round(sc.num("hr", "width_pt", 0.75) * 8))))
                pPr = p._p.get_or_add_pPr()
                pBdr = OxmlElement("w:pBdr")
                pBdr.append(
                    _make_element(
                        "w:bottom",
                        val="single",
                        sz=sz,
                        space="1",
                        color=_as_hex(sc.text("hr", "color", "BFBFBF")) or "BFBFBF",
                    )
                )
                pPr.append(pBdr)

        elif block["type"] == "meta":
            p = doc.add_paragraph()
            _apply_paragraph_format(p, space_after_pt=2)
            first = True
            for meta_line in block["lines"]:
                if not first:
                    p.add_run("\n")
                add_formatted_text(
                    p,
                    meta_line,
                    anchors,
                    base_dir=base_dir,
                    allow_remote_images=allow_remote_images,
                    link_ctx=link_ctx,
                )
                first = False

        elif block["type"] == "blockquote":
            # Blockquote — uses the MdQuote paragraph style, which now carries
            # both the indent/spacing AND the left bar. Split into paragraphs on
            # empty lines.
            def _emit_quote(para_lines):
                p = doc.add_paragraph(style=STYLE_DISPLAY_NAMES[STYLE_QUOTE])
                # Join soft-wrapped lines into one string before formatting so
                # inline spans (e.g. **bold**) that cross a wrap still pair up.
                # A soft wrap becomes a space; a trailing double-space is a hard
                # line break (\n), which add_formatted_text renders as a break.
                joined = ""
                prev_had_break = False
                for idx, pl in enumerate(para_lines):
                    if idx > 0 and not prev_had_break:
                        joined += " "
                    if pl.endswith("  "):
                        joined += pl.rstrip() + "\n"
                        prev_had_break = True
                    else:
                        joined += pl
                        prev_had_break = False
                add_formatted_text(
                    p,
                    joined,
                    anchors,
                    base_dir=base_dir,
                    allow_remote_images=allow_remote_images,
                    link_ctx=link_ctx,
                )

            current_para_lines = []
            for line in block["lines"]:
                if line.strip() == "":
                    # Empty line = paragraph break — emit current paragraph
                    if current_para_lines:
                        _emit_quote(current_para_lines)
                        current_para_lines = []
                else:
                    current_para_lines.append(line)
            # Emit any remaining lines
            if current_para_lines:
                _emit_quote(current_para_lines)

        elif block["type"] == "comment":
            # Comment note — one MdComment paragraph per block paragraph. Text is
            # added as plain runs (no Markdown/link processing); newlines become
            # line breaks.
            for para_text in block["paragraphs"]:
                p = doc.add_paragraph(style=STYLE_DISPLAY_NAMES[STYLE_COMMENT])
                for line_idx, comment_line in enumerate(para_text.split("\n")):
                    if line_idx > 0:
                        p.add_run().add_break()
                    p.add_run(comment_line)

        elif block["type"] == "code_block":
            # The shaded box + spacing come from the Code Block paragraph style.
            # A language caption (when present) is a separate paragraph using the
            # Code Block Title style, which is based on Code Block so it shares
            # the same box (the two paragraphs read as one continuous box).
            language = block.get("language")
            if language:
                cap = doc.add_paragraph(style=STYLE_DISPLAY_NAMES[STYLE_CODE_TITLE])
                cap.add_run(language)

            p = doc.add_paragraph(style=STYLE_DISPLAY_NAMES[STYLE_CODE])
            # Add each line with line breaks between them. Font/size/box come
            # from the Code Block paragraph style.
            for line_idx, code_line in enumerate(block["lines"]):
                if line_idx > 0:
                    p.add_run().add_break()
                p.add_run(code_line)

        elif block["type"] == "table":
            # Parse table into rows, capturing per-column alignment from the
            # separator row (:--- left, :---: center, ---: right).
            rows = []
            col_align = []
            for tl in block["lines"]:
                if re.match(r"^\|[-| :]+\|$", tl.strip()):
                    col_align = _parse_table_alignments(tl)
                    continue  # skip the separator row itself
                cells = _split_table_row(tl)
                if cells:
                    rows.append(cells)

            if rows:
                table = doc.add_table(rows=len(rows), cols=len(rows[0]))
                _apply_custom_table_style(doc, table, sc)
                for r_idx, row in enumerate(rows):
                    for c_idx, cell in enumerate(row):
                        if c_idx < len(table.columns):
                            tc = table.cell(r_idx, c_idx)
                            tc.text = ""
                            para = tc.paragraphs[0]
                            # Tight paragraph spacing inside cells so the row
                            # height is controlled by cell margins, not the
                            # body paragraph's space_before/after.
                            _apply_paragraph_format(
                                para, space_before_pt=0, space_after_pt=0
                            )
                            # Per-column alignment from the separator row.
                            align = col_align[c_idx] if c_idx < len(col_align) else None
                            if align is not None:
                                para.alignment = align
                            add_formatted_text(
                                para,
                                cell,
                                anchors,
                                base_dir=base_dir,
                                allow_remote_images=allow_remote_images,
                                link_ctx=link_ctx,
                            )
                # Emphasize the header row, then size columns to content.
                _apply_table_header(table, sc)
                # Columns must sum to the content width minus the table indent.
                try:
                    section = doc.sections[0]
                    content_twips = int(
                        (
                            section.page_width
                            - section.left_margin
                            - section.right_margin
                        )
                        / 914400.0
                        * 1440
                    )
                except Exception:
                    content_twips = 9360
                table_indent_in = _coerce_number(
                    sc.section("table").get("indent_in"), 0.0, "table.indent_in"
                )
                avail_twips = max(
                    1440, content_twips - int(round(table_indent_in * 1440))
                )
                _fix_narrow_column_widths(table, available_twips=avail_twips)
                # Add a small spacer paragraph after the table
                spacer = doc.add_paragraph()
                spacer.paragraph_format.space_before = Pt(8)
                spacer.paragraph_format.space_after = Pt(0)
                spacer_run = spacer.add_run()
                spacer_run.font.size = Pt(2)

        elif block["type"] == "paragraph":
            p = doc.add_paragraph()  # uses Normal style (body font/spacing)
            add_formatted_text(
                p,
                block["text"],
                anchors,
                base_dir=base_dir,
                allow_remote_images=allow_remote_images,
                link_ctx=link_ctx,
            )

        elif block["type"] in ("list", "numbered_list"):
            _render_list_block(
                doc,
                block["items"],
                sc,
                anchors,
                bullet_abstract,
                numbered_abstract,
                base_dir=base_dir,
                allow_remote_images=allow_remote_images,
                link_ctx=link_ctx,
            )

    # Write optional document metadata to the file's core properties.
    cp = doc.core_properties
    if title is not None:
        cp.title = title
    if author is not None:
        cp.author = author
    if date is not None:
        # core_properties.created requires a datetime; accept one directly, or
        # parse an ISO-8601 date/datetime string. Anything else is ignored so a
        # freeform label never breaks the save.
        created = None
        if isinstance(date, datetime):
            created = date
        elif isinstance(date, str):
            try:
                created = datetime.fromisoformat(date)
            except ValueError:
                created = None
        if created is not None:
            cp.created = created

    doc.save(output_path)
    if announce:
        print(f"Saved: {output_path}")


SKIPPED_DIR_NAMES = frozenset({"node_modules", "venv", "__pycache__"})


@dataclass(frozen=True)
class Plan:
    mode: str  # "single" or "tree"
    input_root: "Path | None"
    items: list  # list of (Relative_Path, output Path)
    outdir: "Path | None"
    collisions: tuple = ()  # Collision groups dropped from ``items``


@dataclass(frozen=True)
class Collision:
    dir: str  # posix directory of the group ("" for the root)
    stem: str
    files: tuple  # every Relative_Path in the group, sorted


def is_skipped_dir(name: str) -> bool:
    """True for hidden directories and node_modules/venv/__pycache__."""
    return name.startswith(".") or name in SKIPPED_DIR_NAMES


def discover_tree(root: Path, follow_links: bool = False) -> list:
    """Return sorted posix Relative_Paths of Markdown files under ``root``.

    Skipped directories are pruned in place. Symlinked directories are only
    entered when ``follow_links`` is true, and a symlink that points at its
    own directory or an ancestor of it is skipped so loops cannot occur. The
    root itself is never tested against the skip rules.
    """
    root = Path(root)
    found = []
    for dirpath, dirnames, filenames in os.walk(root, followlinks=follow_links):
        dirnames[:] = [d for d in dirnames if not is_skipped_dir(d)]
        if follow_links:
            here = os.path.realpath(dirpath)
            kept = []
            for d in dirnames:
                full = os.path.join(dirpath, d)
                if os.path.islink(full):
                    target = os.path.realpath(full)
                    if here == target or here.startswith(target + os.sep):
                        continue
                kept.append(d)
            dirnames[:] = kept
        for name in filenames + [
            d for d in dirnames if os.path.islink(os.path.join(dirpath, d))
        ]:
            if name.startswith(".") or not _MD_EXT_RE.search(name):
                continue
            full = os.path.join(dirpath, name)
            if not os.path.isfile(full):
                continue
            found.append(Path(os.path.relpath(full, root)).as_posix())
    return sorted(set(found))


def output_relpath(rel: str) -> str:
    """Replace a trailing ``.md``/``.markdown`` extension with ``.docx``."""
    return _MD_EXT_RE.sub(".docx", rel)


def plan_outputs(rels, input_root, outdir) -> tuple:
    """Map Relative_Paths to output paths and detect stem collisions.

    Returns ``(mapping, collisions)``. Files sharing a directory and stem
    (e.g. ``a.md`` and ``a.markdown``) are dropped from the mapping and
    reported as one Collision naming every file in the group.
    """
    groups: dict = {}
    for rel in rels:
        d, _, name = rel.rpartition("/")
        groups.setdefault((d, _MD_EXT_RE.sub("", name)), []).append(rel)
    base = Path(outdir) if outdir is not None else Path(input_root)
    mapping: dict = {}
    collisions = []
    for (d, stem), files in groups.items():
        if len(files) > 1:
            collisions.append(Collision(d, stem, tuple(sorted(files))))
            continue
        mapping[files[0]] = base / output_relpath(files[0])
    collisions.sort(key=lambda c: (c.dir, c.stem))
    return dict(sorted(mapping.items())), collisions


def output_lock_error(output_path) -> "str | None":
    """Return a message when the output .docx is open in Word or locked, else None.

    When Word has a document open it creates a hidden owner file named
    ``~$<filename>`` alongside it and holds a write lock on the file itself.
    Saving over it would raise a PermissionError partway through the run, so we
    detect both signals up front.
    """
    out = Path(output_path)

    # 1. Word owner/lock file: ~$<filename> in the same directory.
    lock_file = out.parent / f"~${out.name}"
    if lock_file.exists():
        return (
            f"ERROR: '{out.name}' appears to be open in Word "
            f"(found lock file '{lock_file.name}').\n"
            "       Close the document in Word and run the conversion again."
        )

    # 2. If the file exists, confirm we can actually open it for writing.
    #    On Windows an open Word doc is locked and this raises PermissionError.
    if out.exists():
        try:
            with open(out, "a"):
                pass
        except PermissionError:
            return (
                f"ERROR: cannot write to '{out.name}' — the file is locked, "
                f"likely open in Word or another program.\n"
                "       Close the document and run the conversion again."
            )
    return None


def check_output_writable(output_path: str):
    """Fail fast if the output .docx is open in Word (or otherwise locked).

    Returns None on success; prints an error and exits(1) on a detected lock.
    """
    message = output_lock_error(output_path)
    if message is not None:
        print(message)
        sys.exit(1)


def _resolve_version() -> str:
    """Best-effort package version for --version.

    Works when installed (reads distribution metadata) and degrades gracefully
    when run as a standalone PEP 723 script where no distribution is present.
    """
    from importlib.metadata import PackageNotFoundError, version

    try:
        return version("md-to-docx")
    except PackageNotFoundError:
        return "0+unknown"


def _base_url_arg(raw: str) -> str:
    """argparse ``type`` wrapper around :func:`normalize_base_url`."""
    try:
        url = _NormalizedUrl(normalize_base_url(raw))
    except ValueError as exc:
        raise argparse.ArgumentTypeError(str(exc)) from exc
    try:
        parts = urllib.parse.urlsplit(raw.strip())
        url.dropped = bool(parts.query or parts.fragment)
    except ValueError:
        pass
    return url


class _NormalizedUrl(str):
    """A normalized base URL that remembers whether a query/fragment was dropped."""

    dropped = False


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="md-to-docx",
        description="Convert a Markdown file to a styled Word .docx document.",
    )
    parser.add_argument(
        "--version",
        action="version",
        version=f"%(prog)s {_resolve_version()}",
    )
    parser.add_argument(
        "--fetch-remote-images",
        "--fetch-remote",
        dest="allow_remote_images",
        action="store_true",
        help="Download and embed remote http(s) images (off by default).",
    )
    parser.add_argument(
        "--style",
        dest="style_path",
        metavar="config.yaml",
        default=os.environ.get("MD_TO_DOCX_STYLE"),
        help="Path to a YAML style config (overrides MD_TO_DOCX_STYLE).",
    )
    parser.add_argument(
        "--dump-config",
        action="store_true",
        help="Print the default style config as YAML to stdout and exit.",
    )
    # Positional args are optional so --dump-config can run without them.
    parser.add_argument(
        "input",
        nargs="?",
        metavar="input.md",
        help="Markdown file or directory.",
    )
    parser.add_argument(
        "output",
        nargs="?",
        metavar="output.docx",
        help="Path to write the .docx output (cannot be combined with -r or --outdir).",
    )
    parser.add_argument(
        "-r",
        "--recursive",
        action="store_true",
        help="Convert Markdown files in subdirectories of a directory input too.",
    )
    parser.add_argument(
        "-L",
        "--follow-links",
        action="store_true",
        help="With -r, also descend into symlinked directories (loops are skipped).",
    )
    parser.add_argument(
        "-o",
        "--outdir",
        metavar="DIR",
        help="Write .docx outputs under DIR instead of next to the sources.",
    )
    parser.add_argument(
        "--no-sibling-links",
        action="store_true",
        help="Do not rewrite links to sibling Markdown files into .docx links.",
    )
    parser.add_argument(
        "--link-base-url",
        metavar="URL",
        help="Base http(s) URL used to resolve links to Markdown files outside the run.",
    )
    parser.add_argument(
        "--sharepoint",
        "--sp",
        dest="sharepoint",
        action="store_true",
        help=(
            "Treat --link-base-url as a SharePoint library: accept a library "
            "view URL and append ?web=1 to generated links."
        ),
    )
    parser.add_argument(
        "--comments",
        choices=COMMENT_MODES,
        default=None,
        metavar="{ignore,note}",
        help=(
            # argparse treats % as a format character: %%%% renders as %%.
            "How to handle HTML (<!-- -->) and Obsidian (%%%% %%%%) comments: "
            "omit them (ignore, default) or render them as notes (note)."
        ),
    )
    return parser


def main():
    parser = build_parser()
    args = parser.parse_args()

    if args.dump_config:
        # Write UTF-8 bytes directly so non-UTF-8 consoles (e.g. Windows cp1252)
        # don't choke on characters like the bullet glyph in the default style.
        sys.stdout.buffer.write(dump_default_style().encode("utf-8"))
        sys.exit(0)

    plan = resolve_mode(args, parser)

    try:
        style = load_style(args.style_path)
    except StyleError as exc:
        print(f"ERROR: {exc}")
        sys.exit(1)

    base_url = args.link_base_url
    if base_url is not None and getattr(base_url, "dropped", False):
        print(
            "WARNING: --link-base-url: query and fragment were dropped from the URL",
            file=sys.stderr,
        )
    if getattr(args, "sp_hint", False):
        print(
            "WARNING: --link-base-url looks like a SharePoint library view URL; "
            "use --sharepoint to convert it to the folder URL and append ?web=1 "
            "to links",
            file=sys.stderr,
        )

    if plan.mode == "tree":
        sys.exit(convert_tree(plan, args, style=style))

    input_path, output_path = plan.items[0]
    link_ctx = LinkContext(
        enabled=not args.no_sibling_links,
        base_url=str(base_url) if base_url else None,
        link_suffix=args.link_suffix,
        source_path=str(input_path),
        source_dir=Path(input_path).resolve().parent,
    )
    # Preflight: bail early with a clear message if the output is locked/open.
    check_output_writable(str(output_path))
    if plan.outdir is not None:
        Path(output_path).parent.mkdir(parents=True, exist_ok=True)
    convert_file(
        input_path, str(output_path), args, link_ctx, announce=True, style=style
    )


def _resolve_base_url(args, parser) -> None:
    """Validate/normalize ``--link-base-url`` in place; set ``link_suffix``.

    Sets ``args.link_base_url`` (normalized, or None), ``args.link_suffix`` and
    ``args.sp_hint`` (True when a SharePoint view URL was given without
    ``--sharepoint``).
    """
    raw = getattr(args, "link_base_url", None)
    sharepoint = bool(getattr(args, "sharepoint", False))
    args.link_suffix = ""
    args.sp_hint = False
    if sharepoint and raw is None:
        parser.error("--sharepoint requires --link-base-url")
    if raw is None:
        args.link_base_url = None
        return
    if isinstance(raw, _NormalizedUrl):
        return  # already resolved
    candidate = raw
    converted = False
    if sharepoint:
        folder = sharepoint_folder_url(raw)
        if folder is not None:
            candidate, converted = folder, True
        args.link_suffix = "?web=1"
    elif is_sharepoint_view_url(raw):
        args.sp_hint = True
    try:
        url = _NormalizedUrl(normalize_base_url(candidate))
    except ValueError as exc:
        parser.error(str(exc))
    if not converted:
        try:
            parts = urllib.parse.urlsplit(raw.strip())
            url.dropped = bool(parts.query or parts.fragment)
        except ValueError:
            pass
    args.link_base_url = url


def resolve_mode(args, parser) -> Plan:
    """Validate option combinations and return the conversion Plan.

    Exits non-zero before any file is created when the combination is invalid.
    """
    if not args.input:
        if args.output is None:
            parser.error("the following arguments are required: input.md, output.docx")
        parser.error("the following arguments are required: input.md")

    _resolve_base_url(args, parser)

    input_path = Path(args.input)
    if not input_path.exists():
        print(f"ERROR: {args.input} not found")
        sys.exit(1)

    is_dir = input_path.is_dir()
    if args.follow_links and not args.recursive:
        parser.error("-L/--follow-links requires -r/--recursive")
    if is_dir and not args.recursive:
        parser.error(
            f"'{args.input}' is a directory; use -r/--recursive to convert "
            "the Markdown files under it"
        )
    if is_dir and args.output:
        parser.error("the output argument cannot be combined with -r/--recursive")
    if args.outdir and args.output:
        parser.error("the output argument cannot be combined with --outdir")

    outdir = None
    if args.outdir:
        outdir = Path(args.outdir)
        problem = _outdir_problem(outdir)
        if problem:
            print(f"ERROR: --outdir {args.outdir}: {problem}")
            sys.exit(1)

    if is_dir:
        rels = discover_tree(input_path, args.follow_links)
        mapping, collisions = plan_outputs(rels, input_path, outdir)
        return Plan(
            "tree", input_path, list(mapping.items()), outdir, tuple(collisions)
        )

    if outdir is not None:
        out = outdir / (input_path.stem + ".docx")
    elif args.output:
        out = Path(args.output)
    else:
        parser.error("the following arguments are required: output.docx")
    return Plan("single", None, [(str(input_path), out)], outdir)


def _outdir_problem(outdir: Path) -> "str | None":
    """Return why ``outdir`` cannot be used (without creating it), or None."""
    if outdir.exists():
        if not outdir.is_dir():
            return "exists and is not a directory"
        if not os.access(outdir, os.W_OK):
            return "is not writable"
        return None
    ancestor = outdir.parent
    while not ancestor.exists():
        if ancestor.parent == ancestor:
            break
        ancestor = ancestor.parent
    if not ancestor.is_dir():
        return f"cannot be created ('{ancestor}' is not a directory)"
    if not os.access(ancestor, os.W_OK):
        return f"cannot be created (no write access to '{ancestor}')"
    return None


def convert_file(
    input_path, output_path, opts, link_ctx, *, announce=True, style=None
) -> None:
    """Convert one Markdown file to ``output_path``.

    ``opts`` supplies ``allow_remote_images`` and ``style_path``; ``style`` may
    be passed to avoid reloading the config for every file.
    """
    if style is None:
        style = load_style(opts.style_path)

    text = Path(input_path).read_text(encoding="utf-8")
    mode = resolve_comments_mode(getattr(opts, "comments", None), style)
    blocks = parse_markdown(text, comments=mode)

    # Derive document metadata from the content/environment rather than
    # hard-coding it: title from the first level-1 heading (else the filename),
    # author from the OS user, date as now.
    doc_title = next(
        (b["text"] for b in blocks if b.get("type") == "h1" and b.get("text")),
        Path(input_path).stem,
    )
    doc_author = os.environ.get("USER") or os.environ.get("USERNAME")

    build_docx(
        blocks,
        str(output_path),
        title=doc_title,
        author=doc_author,
        date=datetime.now(timezone.utc),
        # Resolve relative image paths against the markdown file's directory.
        base_dir=Path(input_path).resolve().parent,
        allow_remote_images=opts.allow_remote_images,
        style=style,
        link_ctx=link_ctx,
        announce=announce,
    )


def convert_tree(plan: Plan, opts, style=None) -> int:
    """Convert every file in a tree Plan; return the process exit status."""
    root = Path(plan.input_root)
    collisions = list(plan.collisions)
    if not plan.items and not collisions:
        print(f"WARNING: no Markdown files found under {root}", file=sys.stderr)
        return 0

    if style is None:
        try:
            style = load_style(opts.style_path)
        except StyleError as exc:
            print(f"ERROR: {exc}", file=sys.stderr)
            return 1

    base_url = opts.link_base_url
    tree_files = frozenset((root / rel).resolve() for rel, _ in plan.items)
    # Collided files still exist in the tree, so links to them are not "missing".
    tree_files |= frozenset(
        (root / rel).resolve() for c in collisions for rel in c.files
    )

    converted = 0
    failed = 0
    for c in collisions:
        where = f"{c.dir}/" if c.dir else ""
        print(
            f"ERROR: output name collision for '{where}{c.stem}.docx': "
            + ", ".join(c.files),
            file=sys.stderr,
        )
        failed += len(c.files)

    for rel, out in plan.items:
        out = Path(out)
        src = root / rel
        tmp = out.with_name(out.name + ".tmp")
        try:
            out.parent.mkdir(parents=True, exist_ok=True)
            message = output_lock_error(out)
            if message is not None:
                raise RuntimeError(message.splitlines()[0].removeprefix("ERROR: "))
            ctx = LinkContext(
                enabled=not opts.no_sibling_links,
                base_url=str(base_url) if base_url else None,
                link_suffix=getattr(opts, "link_suffix", ""),
                source_path=rel,
                source_dir=src.resolve().parent,
                source_rel_dir=tuple(rel.split("/")[:-1]),
                tree_files=tree_files,
            )
            convert_file(src, tmp, opts, ctx, announce=False, style=style)
            os.replace(tmp, out)
        except Exception as exc:  # noqa: BLE001 - keep going after any failure
            print(f"ERROR: {rel}: {exc}", file=sys.stderr)
            try:
                tmp.unlink()
            except OSError:
                pass
            failed += 1
            continue
        print(f"{rel} -> {out}")
        converted += 1

    print(f"Converted {converted} file(s), {failed} failed")
    return 1 if failed else 0


if __name__ == "__main__":
    main()
