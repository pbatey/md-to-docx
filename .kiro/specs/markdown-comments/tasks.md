# Implementation Plan: Markdown Comments

## Overview

Add a comment pre-pass to `src/md_to_docx/md_to_docx.py`, a `comment` block type, an `MdComment` style, a `--comments` CLI option, and YAML keys. Tests go in `tests/` and use Hypothesis for the properties.

## Tasks

- [x] 1. Add the style config defaults and mode validation
  - [x] 1.1 Add `COMMENT_MODES`, and the `comments` and `comment` sections to `DEFAULT_STYLE`
    - `comments.mode` defaults to `ignore`; `comment` uses bar color `E36C09` and the Blockquote defaults for width, gap, indent, and space-after
    - _Requirements: 2.5, 4.3, 4.4, 6.4_
  - [x] 1.2 Validate `comments.mode` in `load_style`
    - Raise `StyleError` naming `comments.mode` and the valid values for any other value or a non-mapping `comments`
    - _Requirements: 6.5_
  - [x] 1.3 Add `resolve_comments_mode(cli_value, style)`
    - Return the CLI value, else the YAML value, else `ignore`
    - _Requirements: 2.5, 6.1, 6.2_
  - [x] 1.4 Write property test for mode precedence
    - **Property 6: Mode precedence**
    - **Validates: Requirements 6.1, 6.2**
  - [x] 1.5 Write property test for invalid mode rejection
    - **Property 7: Invalid mode is rejected**
    - **Validates: Requirements 6.5**
  - [x] 1.6 Write example and smoke tests for style defaults
    - Cover the default mode, the bar color difference, the equal width/gap/indent/space-after defaults, partial `comment` overrides, and `--dump-config` output
    - _Requirements: 2.5, 4.3, 4.4, 6.3, 6.4, 6.6_

- [x] 2. Implement the comment scanner
  - [x] 2.1 Add the `Comment` dataclass and `find_comments`
    - Skip frontmatter, fenced code, and inline code spans; recognize `<!-- -->` and `%% %%`; classify block versus inline; handle unclosed comments and multi-line comments without nesting
    - _Requirements: 1.1, 1.2, 1.3, 1.4, 1.5, 1.6, 1.7_
  - [x] 2.2 Add `_replace_comments` and `apply_comments`
    - `ignore`: block comments become one blank line, inline comments are removed, whitespace-only lines are dropped
    - `note`: strip `\x02`/`\x03` from the source, then emit placeholder lines for block comments and after the containing run for inline comments; skip empty bodies
    - _Requirements: 2.1, 2.2, 2.3, 2.4, 3.1, 3.6, 3.8, 3.9_
  - [x] 2.3 Write property test for scanner round trip and recognition
    - **Property 1: Scanner round trip and recognition**
    - **Validates: Requirements 1.1, 1.2, 1.3, 1.7**
  - [x] 2.4 Write property test for code protection
    - **Property 2: Code is never scanned**
    - **Validates: Requirements 1.4, 1.5, 7.3, 7.6**
  - [x] 2.5 Write edge-case tests for the scanner
    - Cover unclosed `<!--` and `%%`, a line holding only an inline comment, and empty bodies
    - _Requirements: 1.6, 2.4, 3.6_

- [x] 3. Integrate the pre-pass with the parser
  - [x] 3.1 Add the `comments` argument to `parse_markdown`
    - Call `_replace_comments`, then turn placeholder lines into `{"type": "comment", "paragraphs": [...]}` blocks, splitting bodies on blank lines
    - _Requirements: 2.1, 2.3, 3.1, 3.3, 3.5, 3.7_
  - [x] 3.2 Write property test for comment-free text
    - **Property 3: Comment-free text is unchanged**
    - **Validates: Requirements 7.1**
  - [x] 3.3 Write property test for ignore mode
    - **Property 4: Ignore mode removes comments and leaves the rest**
    - **Validates: Requirements 2.1, 2.2, 2.3**
  - [x] 3.4 Write property test for note mode block content
    - **Property 5: Note mode renders bodies in order**
    - **Validates: Requirements 3.1, 3.2, 3.3, 3.5, 3.9, 4.1**

- [x] 4. Checkpoint
  - Ensure all tests pass, ask the user if questions arise.

- [x] 5. Render notes and define the style
  - [x] 5.1 Extract the blockquote bar-style code in `_build_styles` into a helper
    - Add `_define_bar_paragraph_style`; `MdQuote` calls it and its output stays the same
    - _Requirements: 4.2, 7.2_
  - [x] 5.2 Add `STYLE_COMMENT`, its display name, and the `MdComment` definition
    - Define it only when the block list contains a `comment` block, reading the `comment` section of the style config
    - _Requirements: 4.1, 4.2, 4.5, 4.6, 4.7, 6.3, 6.4_
  - [x] 5.3 Render `comment` blocks in `build_docx`
    - Emit one `MdComment` paragraph per block paragraph using plain runs with `w:br` between lines
    - _Requirements: 3.1, 3.4, 3.7, 4.1_
  - [x] 5.4 Write example tests for rendering
    - Cover the `w:br` line break, literal `**bold**`, inline-comment note placement, the `MdComment` style XML, no `MdComment` style for comment-free files in `note` mode, no warning for links inside comments, and that ignore mode leaves comment text out of the document XML
    - _Requirements: 2.6, 3.4, 3.7, 3.8, 4.2, 4.6, 7.5_

- [x] 6. Wire up the CLI and conversion
  - [x] 6.1 Add `--comments {ignore,note}` to `build_parser`
    - Use `default=None` so the YAML value applies when the option is absent; include it in `--help`
    - _Requirements: 5.1, 5.2, 5.3, 5.4_
  - [x] 6.2 Resolve the mode in `convert_file` and pass it to `parse_markdown`
    - Use `getattr(opts, "comments", None)` so `convert_tree` and existing callers keep working
    - _Requirements: 5.5, 6.1, 6.2_
  - [x] 6.3 Write CLI example and integration tests
    - Cover both option values, rejection of an invalid value, `--help` text, and `-r` over a two-file tree in `note` mode
    - _Requirements: 5.1, 5.2, 5.3, 5.4, 5.5_

- [x] 7. Update documentation and examples
  - [x] 7.1 Add the `comments` and `comment` sections to `style.example.yaml`
    - _Requirements: 8.1_
  - [x] 7.2 Document both syntaxes, the default, `--comments`, and the YAML keys in `README.md`
    - _Requirements: 8.2_
  - [x] 7.3 Add a `CHANGELOG.md` entry
    - _Requirements: 8.3_
  - [x] 7.4 Write a smoke test that `style.example.yaml` loads and contains both sections
    - _Requirements: 8.1_

- [x] 8. Final checkpoint
  - Run the full existing suite, including golden fixtures, to confirm unchanged behavior (Requirements 6.7, 7.2, 7.4). Ensure all tests pass, ask the user if questions arise.

## Notes

- Tasks marked `*` are optional tests; skipping them does not block the feature.
- Each property test runs at least 100 Hypothesis examples and carries a `# Feature: markdown-comments, Property N` tag.
- Run `ruff` and the full pytest suite at each checkpoint.

## Task Dependency Graph

```json
{
"waves": [
  { "id": 0, "tasks": ["1.1", "2.1"] },
  { "id": 1, "tasks": ["1.2", "1.3", "2.2"] },
  { "id": 2, "tasks": ["1.4", "1.5", "1.6", "2.3", "2.4", "2.5", "3.1"] },
  { "id": 3, "tasks": ["3.2", "3.3", "3.4", "5.1"] },
  { "id": 4, "tasks": ["4", "5.2", "6.1"] },
  { "id": 5, "tasks": ["5.3", "6.2", "7.1"] },
  { "id": 6, "tasks": ["5.4", "6.3", "7.2", "7.3", "7.4"] },
  { "id": 7, "tasks": ["8"] }
]
}
```
