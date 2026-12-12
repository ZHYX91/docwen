"""Record Mistune's consumed ranges; never locate emitted text by searching the document."""

from __future__ import annotations

import re
from array import array
from bisect import bisect_left
from string import punctuation
from typing import Any, cast

import mistune
from mistune.list_parser import LIST_PATTERN
from mistune.plugins import import_plugin
from mistune.plugins.footnotes import md_footnotes_hook, parse_footnote_item
from mistune.util import unikey

from docwen_core.links import markdown_table_cell_ranges
from docwen_core.markdown_projection import MarkdownProjection
from docwen_core.models.semantic_document import SemanticMarkdownSource

type Token = dict[str, Any]
_LIST_ITEM = re.compile(LIST_PATTERN, re.MULTILINE)
_STRIP = " \r\n\t\f"


def _lines(parent: MarkdownProjection, start: int, text: str) -> tuple[MarkdownProjection, int]:
    """A container child consumes consecutive physical lines, stripping leading columns."""
    pos = start
    edits = []
    for line in re.finditer(r"[^\n]*\n|[^\n]+$", text):
        end = parent.text.find("\n", pos)
        end = len(parent.text) if end < 0 else end + 1
        before = parent.text[pos:end]
        after = line.group()
        # Note blocks are stripped by Mistune, but a final list child can
        # still receive a generated newline. It has no authored coordinate.
        added_lf = line.end() == len(text) and after.endswith("\n") and not before.endswith("\n")
        if added_lf:
            after = after[:-1]
        # List/quote markers and partial tab columns are confined to the
        # prefix. The remaining suffix must be identical on this exact line.
        if before != after:
            tail = 0
            while tail < min(len(before), len(after)) and before[-tail - 1] == after[-tail - 1]:
                tail += 1
            replacement = after[: len(after) - tail]
            if replacement.strip():
                raise ValueError("Unexpected container projection")
            edits.append((pos - start, end - start - tail, replacement))
        if added_lf:
            edits.append((end - start, end - start, "\n"))
        pos = end
    view = parent.view(start, pos)
    for edit in edits:
        view.edit(*edit)
    view.finish(text)
    return view, pos


def _annotate(node: Token, view: MarkdownProjection, start: int, end: int) -> None:
    if end <= start:
        return
    source = view.origin(start, end, node.get("ref"))
    node.pop("_text_projection", None)
    node["_markdown_source"] = source
    if node["type"] == "text" and isinstance(source, SemanticMarkdownSource) and source.projection:
        node["_text_projection"] = view.view(start, end)


def sliced_text(node: Token, start: int = 0, end: int | None = None) -> Token:
    """Carry source through a semantic marker split or removal of a prefix."""
    key = "raw" if "raw" in node else "text"
    text = node[key]
    start, stop, _ = slice(start, end).indices(len(text))
    result = {**node, key: text[start:stop]}
    if start == 0 and stop == len(text):
        return result
    if view := node.get("_text_projection"):
        _annotate(result, view, start, stop)
    elif isinstance(
        source := node.get("_markdown_source"), SemanticMarkdownSource
    ) and source.end - source.start == len(text):
        result["_markdown_source"] = SemanticMarkdownSource(
            source.input_id, source.sha256, source.start + start, source.start + stop
        )
    return result


class _InlineParser(mistune.InlineParser):
    def parse_method(self, m, state):
        before = len(state.tokens)
        end = super().parse_method(m, state)
        if end and len(state.tokens) == before + 1:
            token = state.tokens[-1]
            if token["type"] != "text":
                token["_inline_match"] = (m.start(), m.end(), end)
        return end


def _inlines(nodes: list[Token], view: MarkdownProjection, start: int = 0) -> int:
    """Follow the consumed spans. Mistune merges text and resolves emphasis after rule dispatch."""
    cursor = start
    for node in nodes:
        kind = node["type"]
        raw = node.get("raw", "")
        hit = node.pop("_inline_match", None)
        if hit:
            a, opening, b = hit
            if node.get("children"):
                if kind in {"link", "image", "superscript", "subscript"}:
                    opening = a + (2 if kind == "image" else 1)
                _inlines(node["children"], view.view(opening, b))
            _annotate(node, view, a, b)
            cursor = b
        elif kind in {"emphasis", "strong"}:
            width = 1 if kind == "emphasis" else 2
            end = _inlines(node["children"], view, cursor + width)
            _annotate(node, view, cursor, min(len(view.text), end + width))
            cursor = end + width
        elif kind == "text" and raw:
            begin = cursor
            if view.text.startswith(raw, cursor) and "\\" not in raw:
                cursor += len(raw)
                _annotate(node, view, begin, cursor)
                continue
            escapes = []
            for c in raw:
                if view.text.startswith("\\" + c, cursor) and c in punctuation:
                    escapes.append((cursor - begin, c))
                    cursor += 1
                if not view.text.startswith(c, cursor):
                    break
                cursor += 1
            else:
                if not escapes:
                    _annotate(node, view, begin, cursor)
                else:
                    unescaped = view.view(begin, cursor)
                    for pos, c in escapes:
                        unescaped.edit(pos, pos + 2, c)
                    unescaped.finish(raw)
                    _annotate(node, unescaped, 0, len(raw))
    return cursor


def _table_cells(node: Token, view: MarkdownProjection) -> None:
    head, body = node["children"]
    headers = head["children"]
    if headers and headers[0]["type"] == "table_cell":
        headers = [head]
    lines = iter(re.finditer(r"[^\n]*\n|[^\n]+$", view.text))
    for row in [*headers, None, *body["children"]]:
        line = next(lines, None)
        if line is None or row is None:
            continue
        content = line.group().rstrip("\n")
        cells = markdown_table_cell_ranges(content, structural_tables="_structural_table" in node)
        if len(cells) != len(row["children"]):
            continue
        for cell, (a, b) in zip(row["children"], cells, strict=True):
            text = content[a:b]
            a += len(text) - len(text.lstrip())
            b = a + len(text.strip())
            if a < b:
                cell["_inline_view"] = view.view(line.start() + a, line.start() + b)
                _annotate(cell, view, line.start() + a, line.start() + b)


class _State(mistune.BlockState):
    view: MarkdownProjection
    next_line: int = 0

    def add_paragraph(self, text):
        super().add_paragraph(text)
        self.tokens[-1].setdefault("_paragraph_start", self.cursor)

    def child_state(self, src, lazy_line_starts=None):
        child = super().child_state(src, lazy_line_starts)
        assert isinstance(child, _State)
        start = self.next_line
        while start < self.cursor and self.src[start : self.find_line_end_at(start)].strip() == "":
            start = self.find_line_end_at(start)
        # Mistune omits a marker-only first line from the child parser's
        # input. The list item itself still owns that line, even if empty.
        marker = _LIST_ITEM.match(self.src, start)
        body_start = self.find_line_end_at(start) if marker and not marker["list_3"].strip() else start
        child.view, self.next_line = _lines(self.view, body_start, src)
        self.env.setdefault("docwen_list_items", {})[id(child.tokens)] = self.view.origin(start, self.next_line)
        return child


class _BlockParser(mistune.BlockParser):
    state_cls = _State

    def parse_method(self, m, state):
        if not isinstance(state, _State):
            return super().parse_method(m, state)
        before = len(state.tokens)
        prior = state.next_line
        state.next_line = m.start()
        end = super().parse_method(m, state)
        state.next_line = prior
        if not end:
            return end
        if m.lastgroup == "ref_footnote":
            # Mistune keeps the first definition and renders only used notes,
            # in reference order, in a separate after-render pass.
            key = unikey(m["footnote_key"])
            state.env.setdefault("docwen_note_views", {}).setdefault(key, state.view.view(*m.span("footnote_text")))
        if len(state.tokens) > before:
            node = state.tokens[before]
            if node["type"] != "paragraph":
                stop = min(end, len(state.src))
                if stop > m.start() and state.src[stop - 1] == "\n":
                    stop -= 1
                _annotate(node, state.view, m.start(), stop)
                if node["type"] == "heading":
                    group = "atx_2" if m.lastgroup == "atx_heading" else "extended_atx_text"
                    if group in m.re.groupindex and m.start(group) >= 0:
                        raw = m.group(group)
                        start = m.start(group) + len(raw) - len(raw.lstrip())
                        node["_inline_view"] = state.view.view(start, start + len(node["text"]))
                elif node["type"] == "list":
                    for item in node["children"]:
                        item["_markdown_source"] = state.env["docwen_list_items"][id(item["children"])]
                elif node["type"] == "table":
                    _table_cells(node, state.view.view(m.start(), stop))
        return end

    def parse(self, state, rules=None):
        super().parse(state, rules)
        if not isinstance(state, _State):
            return
        for node in state.tokens:
            start = node.pop("_paragraph_start", None)
            if start is None:
                continue
            text = node["text"]
            stop = start + len(text)
            if not state.src.startswith(text, start):
                continue
            _annotate(node, state.view, start, stop - int(text.endswith("\n")))
            node["_inline_view"] = state.view.view(start, stop)


class _NoteBlocks:
    """Adapt Mistune's isolated, already de-indented note to our block state."""

    def __init__(self, block: mistune.BlockParser, view: MarkdownProjection):
        self.block = block
        self.view = view

    def parse(self, state: mistune.BlockState) -> None:
        child = _State()
        child.process(state.src)
        child.view, _ = _lines(self.view, 0, state.src)
        self.block.parse(child)
        state.tokens = child.tokens


def _render_notes(md, result, state):
    keys = state.env.get("footnotes")
    if not keys:
        return result
    items = []
    for index, key in enumerate(keys, 1):
        raw = state.env["docwen_note_views"][key]
        start = len(raw.text) - len(raw.text.lstrip())
        view = raw.view(start, start + len(raw.text.strip()))
        # Let the plugin own indentation and the single-paragraph shortcut.
        # Its multiline path calls only block.parse on a fresh BlockState.
        block = cast(mistune.BlockParser, _NoteBlocks(md.block, view))
        item = parse_footnote_item(block, key, index, state)
        children = item["children"]
        if len(children) == 1 and children[0].get("text") == view.text:
            children[0]["_inline_view"] = view
            _annotate(children[0], view, 0, len(view.text))
        items.append(item)
    notes = mistune.BlockState(parent=state)
    notes.tokens = [{"type": "footnotes", "children": items}]
    return result + md.render_state(notes)


class _Markdown(mistune.Markdown):
    def render_state(self, state):
        inline = []

        def capture(nodes):
            for node in nodes:
                view = node.pop("_inline_view", None)
                if view is not None and "text" in node:
                    text = node["text"].strip(_STRIP)
                    start = len(view.text) - len(view.text.lstrip(_STRIP))
                    if view.text.startswith(text, start):
                        inline.append((node, view.view(start, start + len(text))))
                    elif view.text.rstrip(_STRIP).endswith(text):
                        stop = len(view.text.rstrip(_STRIP))
                        inline.append((node, view.view(stop - len(text), stop)))
                capture(node.get("children", []))

        capture(state.tokens)
        result = super().render_state(state)
        for node, view in inline:
            _inlines(node["children"], view)
        return result


class _ParserInput(MarkdownProjection):
    """Index CRLF contractions without allocating an edit per physical line.

    Only the selected block needs materialized runs. A trailing newline added
    by Mistune has no authored bytes.
    """

    def __init__(self, source: MarkdownProjection, normalized: str):
        super().__init__(normalized, source.input_id, source.sha256, check=source.check)
        self.source = source
        self.definitions = source.definitions
        self.crlf = array("I")
        for match in re.finditer(r"\r\n", source.text):
            source.poll()
            self.crlf.append(match.start() - len(self.crlf))
        self.length = len(source.text) - len(self.crlf)

    def _offset(self, pos: int) -> int:
        return min(pos, self.length) + bisect_left(self.crlf, pos)

    def origin(self, start: int, end: int, reference: str | None = None):
        return self.source.origin(self._offset(start), self._offset(end), reference)

    def view(self, start: int, end: int) -> MarkdownProjection:
        left = self._offset(start)
        view = self.source.view(left, self._offset(end))
        for n in range(bisect_left(self.crlf, start), bisect_left(self.crlf, end)):
            pos = self.crlf[n] + n - left
            view.edit(pos, pos + 2, "\n")
        if start <= self.length < end:
            view.edit(len(view.text), len(view.text), "\n")
        view.finish(self.text[start:end])
        return view


def source_parser(plugins: list[Any], projection: MarkdownProjection) -> mistune.Markdown:
    md = _Markdown(block=_BlockParser(), inline=_InlineParser(), plugins=[import_plugin(plugin) for plugin in plugins])

    def normalize(markdown, state):
        # A lone CR only changes its spelling. Only CRLF changes offsets.
        projection.text = re.sub(r"\r(?!\n)", "\n", projection.text)
        state.view = projection if projection.text == state.src else _ParserInput(projection, state.src)

    md.before_parse_hooks.append(normalize)
    if md_footnotes_hook in md.after_render_hooks:
        md.after_render_hooks[md.after_render_hooks.index(md_footnotes_hook)] = _render_notes
    return md
