# Heading numbering

## Number an existing Markdown file

Use `number markdown FILE --operation add --scheme ID --output DIR` to review a copy, or
`--operation remove` to remove numbering. Get the scheme ID from `resources list numbering-schemes`.
`--output` selects a parent directory; the JSON response's `data.output` identifies the generated Markdown.

This operation transforms one Markdown text file. Image and link targets keep their original spelling;
referenced files are not copied or relocated. A copy opened elsewhere needs the same relative attachment
layout. After reviewing the text, `--in-place` updates the original Markdown in its existing directory,
where its relative links retain their original context. Attachments are not modified.

## Markdown to DOCX

### Remove existing numbering

Cleanup recognizes the formats in **every enabled numbering scheme** in `numbering/add.toml`, across all levels and languages. The selected scheme controls new numbering. When enabled formats overlap, cleanup removes the longest complete prefix. For Chinese official documents, an equally long match in the Gongwen scheme determines the heading level before a competing scheme, regardless of list order.

Fixed text such as `Notice: ` can be generated for a level. Removing it again requires a provenance marker. Other levels of the same scheme still participate in cleanup. Use a clear separator when designing a counter format for unmarked text, for example `第{1.chinese_lower}章　`, `{1.arabic_half}.{2.arabic_half}. ` or `条款{{1.arabic_half}} `. The last one generates `条款{1} `. The editor flags formats with indistinct boundaries, such as `{1.letter_upper}` or adjacent counters. Bare letter counters need punctuation or other literal context so a word such as `API` stays intact.

Unmarked four-digit years from 1000 to 2999 before whitespace, valid dates such as `2026.12.2`, and version titles such as `v1.2 功能介绍`, `1.2 Release Notes` and `1.2.3 Version History` stay intact. A bare dotted label followed by other text can still match a scheme, as in `1.2 Actions`. Titles with the same spelling as an enabled label are indistinguishable without provenance. Review an output copy when using cleanup, and enable markers for new text labels if you plan to remove them later.

**Also remove common handwritten numbering** is off by default. It adds fixed patterns such as `1)`, `一)`, paired parentheses and enclosed numbers. Ordinary text such as `U.S. Policy`, `Chapter 1 Introduction`, `卷一 总论` and `テストタイトル` stays intact under the built-in schemes. Explicitly configured formats still apply to any matching text.

The heading-numbering output mode is the single authority for newly generated
numbers. **Text** inserts a literal label; **DOCX native** uses Word multilevel
numbering. The mode description is available from the setting's information
button. Adding numbering remains a separate switch.

Review comments are off by default and can be enabled independently in either mode. Text-mode comments
anchor the generated number. Native-numbering labels are not text runs, so their
comments anchor the first visible character of the heading instead. Existing
handwritten numbers are not marked as newly generated numbers.

Literal numbers suppress inherited Word numbering to avoid duplicate labels.
When a template's numbering definition supplies heading indentation, that
indentation is copied to the output paragraph before suppressing its numbering.
The template's shared styles and numbering definitions remain unchanged.

On export back to Markdown, removing heading numbering drops the generated Word heading number. A heading that already owns a genuine ordered or bulleted list marker keeps the list marker.

### Existing configurations

The retired `template_fill.gongwen_numbering_text` switch could previously force
text output even when the saved mode was `word_native`. The first configuration
load after this change migrates that conflict to `text`, preserving the previous
actual output. It records `text.heading_numbering_migration_version = 1` alongside
the migrated renderer. Saving a new renderer choice also records this version.
Later output-mode choices are not migrated again, including after a restart.
Fresh profiles keep the default text mode without writing files on initial load. Explicit conversion
options take precedence over the migrated default. The legacy switch remains
readable for compatibility but no longer overrides the mode or disables comments.

## DOCX to Markdown

In document settings, **Mark new numbers with zero-width characters** is optional
and off by default. It is available when adding heading numbers. The persisted
setting is `document.export_numbering_markers`; the conversion option is
`export_numbering_markers`. An explicit option overrides the saved setting.

When enabled, newly generated heading numbers are wrapped in paired U+2060
WORD JOINER characters, compatible with Number Suite:

```text
# <U+2060>1.<U+2060> Heading
```

The characters are invisible in normal display. The complete number is inside
the pair, and its original separator follows the closing marker. Existing
numbering is not retroactively tagged. Cleanup recognizes complete, nonempty,
single-line leading marker pairs with meaningful heading text after them. A
single unmatched marker protects the heading from automatic cleanup or additional
numbering. Repeated add-only processing does not duplicate an existing marked
number. Removing and then adding numbering intentionally replaces it.

Authenticated resolved-v4 DOCX recovery remains on its existing recovery route.
These markers do not change its contract or recovered numbering semantics.
