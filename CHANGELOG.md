# Changelog

All notable changes to this project are documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]
## [0.4.0]

### Added

- Markdown comment support for both HTML comments (`<!-- ... -->`) and
  Obsidian comments (`%% ... %%`), as block or inline comments. Comments inside
  fenced code blocks are left alone, and an unclosed comment runs to the end of
  the document.
- Comments are ignored by default: they are left out of the `.docx` file, and
  inline comments are removed from the surrounding text.
- `--comments {ignore,note}` option. With `--comments note`, each comment is
  rendered as a plain-text note paragraph with a left vertical bar, using the
  new `MdComment` paragraph style (a different color and display name from the
  blockquote style). The option applies to every file in a recursive run.
- YAML style config keys: `comments.mode` (`ignore` or `note`; `--comments`
  takes precedence) and a `comment` section with `bar_color`, `bar_width_pt`,
  `bar_gap_pt`, `indent_in`, and `space_after_pt` to adjust the `MdComment`
  style. An invalid `comments.mode` is reported as an error and no file is
  converted.

### Fixed
- A numbered or bulleted list no longer ends at an indented image or paragraph
  inside an item. The indented content stays with its item, indented to the
  item's text, and numbering continues (for example 1, 2, 3 instead of
  restarting at 1 after a screenshot).
- Task-list items (`- [ ]`, `- [x]`) show only the checkbox, not a bullet and a
  checkbox.
- A relative link target that starts with Unicode whitespace such as U+0085 is
  no longer trimmed into an absolute path. Only ASCII whitespace is trimmed, as
  in CommonMark.
## [0.3.2]

### Fixed

- Links in headings (`# [Title](page.md)`) are now rendered as hyperlinks
  instead of showing the raw Markdown.

## [0.3.1]

### Added

- `-L`/`--follow-links` option, used with `-r`, to descend into symlinked
  directories (loops are skipped). It is an error without `-r`.

## [0.3.0]

### Added

- Sibling link rewriting: links to local Markdown files (including
  `[[wiki links]]`) are rewritten to point at the corresponding `.docx` files,
  and links to headings use index-free bookmarks. The new `--link-base-url`
  option rewrites those links to absolute URLs (for example a SharePoint
  folder). Use `--no-sibling-links` to turn the rewriting off.
- `--sharepoint`/`--sp` option, used together with `--link-base-url`, for
  SharePoint document libraries. It requires `--link-base-url` (otherwise the
  command exits with status 2 and creates no file). In SharePoint, links open
  the linked document in a new tab, but Word for the web does not scroll to a
  heading in another document.
- Recursive conversion with `-r`/`--recursive`, which converts every Markdown
  file in a directory tree, and `-o`/`--outdir`, which writes the `.docx` files
  into a mirrored layout under the given output directory.
- Multi-level nested lists (up to five levels), including mixed
  ordered/unordered nesting. Nesting is normalized by indentation order, so
  irregular hand-authored indentation still nests sensibly.
- `argparse`-based command line interface with `--help` and `--version`.
- Document metadata written to the `.docx` core properties: the title is taken
  from the first level-1 heading (falling back to the input filename), the
  author from the current OS user, and the created date from the current time.
- Continuous-integration workflow renamed to `pr-validation.yml` (lint, format
  check, and tests).
- `ruff` lint configuration (`[tool.ruff.lint]`) and project-wide `ruff format`
  formatting.

### Changed

- Default page margins are now 0.5" on all sides (Microsoft "Narrow") instead of
  1"/1.25"; override via `page.margins_in` in a `--style` config.
- The CLI now returns standard exit codes (argparse errors exit `2`); all
  existing flags (`--fetch-remote-images`, `--style`, `--dump-config`) and the
  `MD_TO_DOCX_STYLE` environment variable continue to work unchanged.

### Fixed

- `--dump-config` no longer crashes on non-UTF-8 consoles (e.g. Windows
  `cp1252`); it now writes UTF-8 output directly.
- Bold/emphasis that spans a soft-wrapped line inside a blockquote now renders
  correctly (previously the markers were split across lines and left as literal
  text).

## [0.2.0]

### Added

- YAML-configurable styling: named Word styles generated from a set of built-in
  defaults, overridable via `--style` or the `MD_TO_DOCX_STYLE` environment
  variable (deep-merged over the defaults).
- `--dump-config` to print the effective default style as YAML.
- Release workflow that builds and publishes to PyPI via Trusted Publishing on a
  published GitHub Release, plus a manual TestPyPI dry-run workflow.
- MIT `LICENSE`.

### Changed

- Replaced the DOCX-template approach with direct, configurable formatting so no
  Word template file is required.

### Fixed

- Preserve bold/emphasis that spans a soft-wrapped line inside list items.

## [0.1.0]

### Added

- Initial Markdown-to-DOCX converter: headings, paragraphs with hard-wrap
  preservation, inline emphasis, lists, tables, fenced code blocks, blockquotes,
  images, links, and an optional table of contents.
- Installable package exposing the `md-to-docx` command, with tests and an
  example document.
