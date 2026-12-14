# Requirements Document

## Introduction

Markdown sources often contain author comments: HTML comments (`<!-- ... -->`) and Obsidian comments (`%% ... %%`). This feature makes the Converter recognize both comment syntaxes. By default the Converter omits comments from the generated Word document. When the user opts in, the Converter renders each comment as a note: a paragraph with a left vertical bar in a color that differs from the Blockquote bar, using a dedicated named Word style that is configurable from the YAML style config.

## Glossary

- **Converter**: The md-to-docx program that converts a Markdown file into a `.docx` document.
- **HTML_Comment**: Text that starts with `<!--` and ends with the next `-->`.
- **Obsidian_Comment**: Text that starts with `%%` and ends with the next `%%`.
- **Comment**: An HTML_Comment or an Obsidian_Comment found outside a code span or fenced code block.
- **Block_Comment**: A Comment that begins at the start of a line, is preceded only by whitespace on that line, and is followed only by whitespace after its closing delimiter.
- **Inline_Comment**: A Comment that is not a Block_Comment.
- **Comment_Text**: The text between a Comment's opening and closing delimiters, with leading and trailing whitespace removed.
- **Comments_Mode**: The setting that selects whether Comments are omitted or rendered as notes. Its values are `ignore` (default) and `note`.
- **Comment_Note**: The Word paragraph that the Converter generates from a Block_Comment when Comments_Mode is `note`.
- **Comment_Style**: The named Word paragraph style applied to every Comment_Note.
- **Blockquote_Style**: The existing named Word paragraph style applied to Markdown blockquotes.
- **Style_Config**: The YAML style configuration, including the built-in defaults.
- **CLI**: The command-line interface of the Converter.

## Requirements

### Requirement 1: Recognize comment syntaxes

**User Story:** As a document author, I want the Converter to recognize both HTML and Obsidian comments, so that I can use whichever syntax my notes tool produces.

#### Acceptance Criteria

1. THE Converter SHALL recognize an HTML_Comment as a Comment.
2. THE Converter SHALL recognize an Obsidian_Comment as a Comment.
3. THE Converter SHALL treat a Comment that spans multiple lines as a single Comment.
4. THE Converter SHALL NOT recognize a Comment inside an inline code span.
5. THE Converter SHALL NOT recognize a Comment inside a fenced code block.
6. IF a Comment has an opening delimiter and no closing delimiter, THEN THE Converter SHALL treat the unclosed text as a Comment that ends at the end of the document.
7. THE Converter SHALL NOT nest Comments, so that a Comment ends at the first closing delimiter of its own syntax.

### Requirement 2: Ignore comments by default

**User Story:** As a document author, I want comments left out of the Word document by default, so that private remarks never appear in a shared document.

#### Acceptance Criteria

1. WHILE Comments_Mode is `ignore`, THE Converter SHALL omit every Block_Comment from the generated document.
2. WHILE Comments_Mode is `ignore`, THE Converter SHALL remove every Inline_Comment from the text of the paragraph that contains it, leaving the surrounding text unchanged.
3. WHILE Comments_Mode is `ignore`, THE Converter SHALL NOT emit an empty paragraph for a Block_Comment.
4. WHILE Comments_Mode is `ignore`, IF removing an Inline_Comment leaves a paragraph with no text, THEN THE Converter SHALL omit that paragraph.
5. WHEN no Comments_Mode setting is supplied, THE Converter SHALL use the `ignore` value.
6. WHILE Comments_Mode is `ignore`, THE Converter SHALL NOT include Comment_Text in the generated `.docx` file.

### Requirement 3: Opt in to rendering comments as notes

**User Story:** As a reviewer, I want to render comments as visible notes, so that I can see author remarks in the Word document.

#### Acceptance Criteria

1. WHERE the user selects the `note` Comments_Mode, THE Converter SHALL render each Block_Comment as one Comment_Note.
2. WHERE the user selects the `note` Comments_Mode, THE Converter SHALL start the text of each Comment_Note with the Comment_Text.
3. WHERE the user selects the `note` Comments_Mode, THE Converter SHALL split a multi-line Block_Comment into one Comment_Note paragraph for each blank-line-separated block of Comment_Text.
4. WHERE the user selects the `note` Comments_Mode, THE Converter SHALL preserve the line breaks inside a Comment_Note paragraph.
5. WHERE the user selects the `note` Comments_Mode, THE Converter SHALL NOT include the Comment delimiters in the Comment_Note text.
6. WHERE the user selects the `note` Comments_Mode, IF a Block_Comment has empty Comment_Text, THEN THE Converter SHALL omit that Block_Comment.
7. WHERE the user selects the `note` Comments_Mode, THE Converter SHALL render Comment_Text as plain text and SHALL NOT interpret Markdown syntax inside it.
8. WHERE the user selects the `note` Comments_Mode, THE Converter SHALL render each Inline_Comment as a Comment_Note placed immediately after the paragraph that contains it, and SHALL remove the Inline_Comment from that paragraph's text.
9. WHERE the user selects the `note` Comments_Mode, THE Converter SHALL render the Comment_Notes from a single paragraph in their source order.

### Requirement 4: Distinct note appearance

**User Story:** As a document author, I want comment notes to look like blockquotes but with a different bar color, so that readers can tell them apart from quoted text.

#### Acceptance Criteria

1. THE Converter SHALL apply the Comment_Style to every Comment_Note.
2. THE Converter SHALL define the Comment_Style with a left vertical bar, a left indent, and paragraph spacing.
3. THE Converter SHALL define the Comment_Style with a default bar color that differs from the default Blockquote_Style bar color.
4. THE Converter SHALL define the Comment_Style with the same default bar width, bar gap, indent, and space-after values as the Blockquote_Style defaults.
5. THE Converter SHALL name the Comment_Style with a display name that differs from the Blockquote_Style display name.
6. WHERE the user selects the `note` Comments_Mode and the document contains no Comment, THE Converter SHALL still generate a valid `.docx` file.
7. WHILE Comments_Mode is `ignore`, THE Converter SHALL NOT be required to define the Comment_Style in the generated document.

### Requirement 5: Select the mode from the CLI

**User Story:** As a user running the Converter from a terminal, I want a command-line switch for comments, so that I can opt in without editing a config file.

#### Acceptance Criteria

1. WHERE the user passes the CLI option `--comments note`, THE Converter SHALL use the `note` Comments_Mode.
2. WHERE the user passes the CLI option `--comments ignore`, THE Converter SHALL use the `ignore` Comments_Mode.
3. IF the user passes a `--comments` value other than `ignore` or `note`, THEN THE CLI SHALL exit with a non-zero status and print an error that lists the valid values.
4. THE CLI SHALL list the `--comments` option and its valid values in the `--help` output.
5. WHERE the user passes `--comments`, THE Converter SHALL apply the value to every file converted in that run, including files converted with the recursive option.

### Requirement 6: Configure comments in the YAML style config

**User Story:** As a user with a shared style file, I want to set the comments mode and the note appearance in YAML, so that every conversion uses the same settings.

#### Acceptance Criteria

1. WHERE the Style_Config contains a `comments.mode` key, THE Converter SHALL use its value as the Comments_Mode.
2. WHERE the user passes `--comments` and the Style_Config contains `comments.mode`, THE Converter SHALL use the `--comments` value.
3. WHERE the Style_Config contains a `comment` section, THE Converter SHALL read `bar_color`, `bar_width_pt`, `bar_gap_pt`, `indent_in`, and `space_after_pt` from it for the Comment_Style.
4. WHERE the Style_Config omits a `comment` key, THE Converter SHALL use the default value for that key from the Comment_Style defaults.
5. IF the `comments.mode` value is not `ignore` or `note`, THEN THE Converter SHALL report an error that names the key and lists the valid values, and SHALL NOT convert the file.
6. WHEN the user runs the CLI with `--dump-config`, THE Converter SHALL include the `comments` and `comment` defaults in the printed configuration.
7. THE Converter SHALL keep every existing Style_Config key working with unchanged behavior.

### Requirement 7: Preserve existing behavior

**User Story:** As an existing user, I want documents without comments to convert exactly as before, so that upgrading does not change my output.

#### Acceptance Criteria

1. WHILE Comments_Mode is `ignore`, THE Converter SHALL produce for a Markdown file that contains no Comment the same document content as it did before this feature.
2. THE Converter SHALL NOT change the rendering of Markdown blockquotes, including blockquote text that contains comment delimiters inside a code span.
3. THE Converter SHALL NOT change the text of code spans and fenced code blocks that contain comment delimiters.
4. THE Converter SHALL leave the sibling-link rewriting behavior unchanged for text outside Comments.
5. WHILE Comments_Mode is `ignore`, THE Converter SHALL NOT rewrite or resolve links that appear inside a Comment.
6. THE Converter SHALL leave the text `%%` that is not part of a closed or unclosed Obsidian_Comment pair unchanged inside code spans and fenced code blocks.

### Requirement 8: Document the feature

**User Story:** As a user, I want the README and example style file to describe comments, so that I can discover and configure the feature.

#### Acceptance Criteria

1. THE Converter SHALL include a `comments` and a `comment` section with default values in `style.example.yaml`.
2. THE Converter SHALL describe both comment syntaxes, the default `ignore` behavior, the `--comments` option, and the YAML keys in `README.md`.
3. THE Converter SHALL add an entry for this feature to `CHANGELOG.md`.
