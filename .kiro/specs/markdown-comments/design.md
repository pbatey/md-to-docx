# Design Document

## Overview

The Converter gains a comment pre-pass that runs on the Markdown source before `parse_markdown` builds blocks. The pre-pass finds HTML comments (`<!-- ... -->`) and Obsidian comments (`%% ... %%`) outside code, then either deletes them (`ignore`, the default) or turns them into note blocks (`note`). Note blocks render with a new named paragraph style, `MdComment`, which copies the Blockquote style (`MdQuote`) except for the bar color.

Key decisions:

- **Pre-pass on source text, not on parsed blocks.** Comments can span lines and sit inside any block. A single left-to-right scan that tracks fenced code and inline code spans handles every case in one place. Block-level and inline-level parsing code stays unchanged except for one new block type.
- **Placeholder lines for notes.** In `note` mode, the scan replaces each comment with a placeholder line (`\x02C<n>\x03`) surrounded by blank lines. `parse_markdown` turns a placeholder line into a `comment` block. This keeps comment text out of the Markdown parser, so it renders as plain text (Requirement 3.7) and links inside it are never resolved (Requirement 7.5).
- **Define `MdComment` only when needed.** `build_docx` defines the style only if the block list contains a `comment` block. Documents without notes get no new style (Requirements 4.6, 4.7, 7.1).
- **Mode precedence: CLI, then YAML, then `ignore`.** The CLI option is `--comments {ignore,note}` with no argparse default, so the Converter can tell "not given" from "ignore".
- **One small refactor.** The blockquote bar insertion in `_build_styles` moves into a helper that both `MdQuote` and `MdComment` call. Behavior of `MdQuote` is unchanged.

## Architecture

```mermaid
flowchart TD
    CLI[CLI --comments] --> R[resolve_comments_mode]
    YAML[Style_Config comments.mode] --> R
    R -->|mode| CF[convert_file]
    CF --> PM[parse_markdown text, mode]
    PM --> AC[apply_comments text, mode]
    AC --> FC[find_comments]
    FC -->|Comment list| AC
    AC -->|text with placeholders| PM
    PM -->|blocks incl. comment blocks| BD[build_docx]
    BD -->|any comment block| ST[define MdComment style]
    BD --> RN[render comment block as MdComment paragraphs]
```

Processing order inside `parse_markdown`:

1. `apply_comments(text, mode)` returns text in which every Comment is removed (`ignore`) or replaced by a placeholder (`note`).
2. The existing block parser runs on that text. A line that consists only of a placeholder becomes a `comment` block.

## Components and Interfaces

All code lives in `src/md_to_docx/md_to_docx.py`, next to the existing link layer and parser.

### Comment scanner

```python
COMMENT_MODES = ("ignore", "note")


@dataclass(frozen=True)
class Comment:
    kind: str  # "html" | "obsidian"
    body: str  # Comment_Text: delimiters removed, stripped
    start: int  # offset of the opening delimiter in the scanned text
    end: int  # offset just past the closing delimiter (or end of text if unclosed)
    block: bool  # True for a Block_Comment
    closed: bool  # False when no closing delimiter was found


def find_comments(text: str) -> list[Comment]: ...
def apply_comments(text: str, mode: str) -> str: ...
```

`find_comments` scans `text` once, left to right:

- It skips a leading YAML frontmatter block, using the same rule as `parse_markdown`.
- At the start of each line, a line that begins with three backticks opens or closes a fenced code block. The scanner copies fenced lines through untouched. This mirrors the existing fence rule in `parse_markdown`.
- Outside a fence, a run of N backticks opens an inline code span that ends at the next run of exactly N backticks on the same paragraph. If no closing run exists, the backticks are literal.
- Outside code, `<!--` opens an HTML_Comment that ends at the first `-->`. `%%` opens an Obsidian_Comment that ends at the first following `%%`. If the closer is missing, the comment ends at the end of the text and `closed` is `False`.
- `block` is `True` when only spaces and tabs precede the opening delimiter on its line and only spaces and tabs follow the closing delimiter up to the next newline (or end of text).

`apply_comments(text, mode)`:

| Mode | Block_Comment | Inline_Comment |
|---|---|---|
| `ignore` | Replaced with one blank line | Removed. If its line then contains only whitespace, the line is dropped. |
| `note` | Replaced with a blank line, a placeholder line, and a blank line. Empty bodies produce nothing. | Removed from its line, as in `ignore`. A placeholder line, preceded by a blank line, is inserted before the blank line that ends the run of non-blank lines containing the comment (or at the end of the text). Placeholders from one run keep source order. Empty bodies produce nothing. |

In `note` mode, the function first removes any `\x02` and `\x03` characters from the source so input can never forge a placeholder.

The work is done by an inner function `_replace_comments(text, mode) -> tuple[str, list[str]]`, which returns the new text and the list of comment bodies. The number `<n>` in a placeholder is an index into that list. `apply_comments` is a thin wrapper that returns only the text.

`parse_markdown(text, comments="ignore")` gains one keyword argument. It calls `_replace_comments`, keeps the body list in a local variable, and parses the resulting text. A line matching `^\x02C(\d+)\x03$` yields:

```python
{"type": "comment", "paragraphs": ["line1\nline2", "next paragraph", ...]}
```

`paragraphs` is the body split on blank lines, each paragraph's lines joined with `\n`, empty paragraphs dropped.

### Mode resolution

```python
def resolve_comments_mode(cli_value: "str | None", style: dict) -> str:
    """cli_value if given, else style['comments']['mode'], else 'ignore'."""
```

`convert_file` calls it with `getattr(opts, "comments", None)` and the loaded style, then passes the result to `parse_markdown`.

### Style config

`DEFAULT_STYLE` gains two sections:

```python
"comments": {"mode": "ignore"},
"comment": {
    "bar_color": "E36C09",   # orange; Blockquote stays 365F91 (blue)
    "bar_width_pt": 2.25,
    "bar_gap_pt": 12,
    "indent_in": 0.25,
    "space_after_pt": 4,
},
```

`load_style` validates `comments.mode` after the merge. A value outside `COMMENT_MODES`, or a `comments` value that is not a mapping, raises `StyleError("comments.mode must be one of: ignore, note (got 'x')")`. The CLI catches `StyleError` today and exits with status 1 before any conversion, which satisfies Requirement 6.5. `dump_default_style` already serializes `DEFAULT_STYLE`, so `--dump-config` shows both sections. `style.example.yaml` gets the same sections.

### CLI

`build_parser` adds:

```python
parser.add_argument(
    "--comments",
    choices=COMMENT_MODES,
    default=None,
    metavar="{ignore,note}",
    help="How to handle HTML (<!-- -->) and Obsidian (%% %%) comments: "
    "omit them (ignore, default) or render them as notes (note).",
)
```

Argparse rejects other values with exit status 2 and a message listing the choices. Because `convert_file` reads `opts.comments`, the value reaches every file in a `-r` run through `convert_tree`.

### Style and rendering

New constants: `STYLE_COMMENT = "MdComment"` and `STYLE_DISPLAY_NAMES[STYLE_COMMENT] = "Comment Note"`.

`_build_styles` defines `MdComment` only when the caller passes `with_comment_style=True`; `build_docx` computes that flag as `any(b["type"] == "comment" for b in blocks)`. The definition reuses the extracted helper:

```python
def _define_bar_paragraph_style(
    doc, style_id, display_name, sc, section, default_bar
): ...
```

`MdQuote` calls it with `section="blockquote"`, `MdComment` with `section="comment"`. The helper builds the paragraph style, inserts the left-bar `w:pBdr` in schema order, and marks the style visible in Word's gallery.

The `build_docx` block loop gains one branch:

```python
elif block["type"] == "comment":
    for para in block["paragraphs"]:
        p = doc.add_paragraph(style=STYLE_DISPLAY_NAMES[STYLE_COMMENT])
        for n, line in enumerate(para.split("\n")):
            if n:
                p.add_run().add_break()
            p.add_run(line)
```

Plain `add_run` calls bypass `add_formatted_text`, so Markdown and links inside comment text are not interpreted.

## Data Models

| Name | Shape | Notes |
|---|---|---|
| `Comment` | frozen dataclass, see above | Produced by `find_comments` only |
| Comment block | `{"type": "comment", "paragraphs": list[str]}` | Produced by `parse_markdown` in `note` mode only |
| Placeholder | `"\x02C<n>\x03"` on its own line | Internal to `parse_markdown`; never reaches the document |
| Mode | `"ignore"` or `"note"` | `COMMENT_MODES` |

## Error Handling

| Situation | Behavior |
|---|---|
| `--comments` value not in `ignore`, `note` | Argparse error listing valid values, exit status 2 |
| `comments.mode` in YAML not valid | `StyleError` naming the key and valid values, CLI prints `ERROR: ...` and exits 1 before converting |
| Opening delimiter with no closer | Comment runs to the end of the text (Requirement 1.6) |
| Comment with empty body in `note` mode | Omitted, no paragraph |
| Source contains `\x02` or `\x03` in `note` mode | Characters are removed before placeholders are inserted |
| Bad `comment.*` value (color, number) | Existing `StyleConfig` coercion warns on stderr and uses the default |

## Correctness Properties

*A property is a statement that holds for every valid input. Each property below is implemented by exactly one Hypothesis test.*

### Property 1: Scanner round trip and recognition.

For every generated text built from plain segments and comments of either syntax (bodies may span lines and contain the other syntax's delimiters but not their own closer), `find_comments` returns exactly the generated comments in order, with the generated bodies and the correct `kind`, and concatenating the plain segments and the delimited comments from the scan result reproduces the input text.
**Validates: Requirements 1.1, 1.2, 1.3, 1.7**

### Property 2: Code is never scanned.

For every generated text in which comment-like substrings appear only inside inline code spans or fenced code blocks, `find_comments` returns an empty list and `apply_comments` returns the text unchanged in both modes.
**Validates: Requirements 1.4, 1.5, 7.3, 7.6**

### Property 3: Comment-free text is unchanged.

For every generated text with no comment delimiters, `parse_markdown(text, comments=mode)` equals the block list the parser produced before this feature, for both modes.
**Validates: Requirements 7.1**

### Property 4: Ignore mode removes comments and leaves the rest.

For every generated text and every Inline_Comment inserted into one of its lines, `apply_comments(..., "ignore")` returns the original text; for every Block_Comment inserted on its own line, `parse_markdown(..., "ignore")` returns the same blocks as the text without it, and no block contains the comment body.
**Validates: Requirements 2.1, 2.2, 2.3**

### Property 5: Note mode renders bodies in order.

For every generated text containing Block_Comments and Inline_Comments with non-empty bodies, `parse_markdown(text, "note")` produces `comment` blocks whose paragraphs, concatenated in document order, equal the bodies split on blank lines and in source order, contain no delimiters, and a document built from those blocks gives each such paragraph the `MdComment` style.
**Validates: Requirements 3.1, 3.2, 3.3, 3.5, 3.9, 4.1**

### Property 6: Mode precedence.

For every combination of `cli_value` in `{None, "ignore", "note"}` and `style` mode in `{absent, "ignore", "note"}`, `resolve_comments_mode` returns `cli_value` when it is not `None`, otherwise the style mode when present, otherwise `"ignore"`.
**Validates: Requirements 6.1, 6.2**

### Property 7: Invalid mode is rejected.

For every generated string that is not `"ignore"` or `"note"`, `load_style` on a YAML file that sets `comments.mode` to that string raises `StyleError` whose message contains `comments.mode`.
**Validates: Requirements 6.5**

## Testing Strategy

Property-based tests use Hypothesis, which the repository already uses (`.hypothesis` directory, `tests/test_prop_*.py`). Each property test runs at least 100 examples (`@settings(max_examples=100)`) and carries a comment tag in the form `# Feature: markdown-comments, Property N: <text>`. Example, smoke, and integration tests use pytest like the rest of `tests/`.

### Example, edge-case, smoke, and integration tests

| Requirement | Test type | Test |
|---|---|---|
| 1.6 | Edge case | Unclosed `<!--` and unclosed `%%` consume the rest of the text and set `closed=False` |
| 2.4 | Edge case | A line holding only an inline comment disappears and yields no empty paragraph |
| 2.5 | Example | With no CLI option and no YAML, the resolved mode is `ignore` |
| 2.6 | Example | Convert a sample in `ignore` mode and check the document XML omits every comment body |
| 3.4 | Example | A two-line comment yields one paragraph with a `w:br` |
| 3.6 | Edge case | `<!-- -->` and `%%%%` produce no note in `note` mode |
| 3.7 | Example | Body `**bold**` renders literally with no bold run |
| 3.8 | Example | Inline comment in a paragraph: the paragraph text lacks it and the next paragraph is the note |
| 4.2 | Example | `MdComment` XML has a left `w:pBdr`, a `w:ind` left value, and `w:spacing` after |
| 4.3, 4.4, 4.5 | Smoke | Compare `DEFAULT_STYLE["comment"]` with `["blockquote"]` and the two display names |
| 4.6 | Edge case | A comment-free file in `note` mode converts and has no `MdComment` style |
| 5.1, 5.2, 5.3, 5.4 | Example/smoke | `build_parser` parses both values, rejects `--comments x` with a non-zero exit and the valid values, and lists the option in `--help` |
| 5.5 | Integration | `-r` over a two-file tree with `--comments note` produces notes in both outputs |
| 6.3, 6.4 | Example | A partial `comment` section overrides named keys and keeps defaults for the others |
| 6.6 | Example | `--dump-config` output contains `comments:` and `comment:` |
| 6.7, 7.2, 7.4 | Integration | Existing tests and golden fixtures pass unchanged |
| 7.5 | Example | A comment containing a link to a missing sibling file produces no warning |
| 8.1 | Smoke | `style.example.yaml` loads and contains both sections |
| 8.2, 8.3 | Not automated | Reviewed with the change |
