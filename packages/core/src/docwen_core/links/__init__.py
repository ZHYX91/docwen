"""Core Markdown link parsing, resolution, embedding, and rendering utilities.

The package is independent of plugin and runtime composition layers.
"""

from docwen_core.links._anchor import (
    extract_block_by_id,
    extract_section_by_heading,
    parse_anchor,
    split_yaml_front_matter_source,
    strip_yaml_front_matter,
)
from docwen_core.links._block_context import markdown_table_cell_ranges, markdown_table_delimiter
from docwen_core.links._data_uri import (
    InlineImageBudget,
    decode_data_uri_image,
    is_data_uri_image,
    normalize_docx_jpeg,
    resolve_data_uri_image_to_temp_file,
)
from docwen_core.links._embed_dispatch import (
    process_single_embed,
    resolve_embedded_links,
)
from docwen_core.links._embed_image import (
    EmbeddedImageMode,
    format_image_placeholder,
    process_embedded_image,
    split_alt_text_and_size,
)
from docwen_core.links._embed_md import (
    TABLE_CELL_BR_TOKEN,
    EmbeddedMdMode,
    make_table_safe,
    process_embedded_md_file,
    restore_table_safe_breaks,
)
from docwen_core.links._error_semantics import (
    LinkErrorKind,
    NotFoundAction,
    dispatch_error_output,
    make_error_placeholder,
    make_keep_link,
)
from docwen_core.links._markdown_inline import (
    MarkdownInlineSourceOwner,
    encode_markdown_angle_destination,
    escape_markdown_source_literal,
    escape_unescaped_pipes,
)
from docwen_core.links._markdown_inline import (
    _is_backslash_escaped as is_markdown_source_escaped,
)
from docwen_core.links._markdown_orchestrator import (
    process_markdown_links,
)
from docwen_core.links._markdown_references import (
    MarkdownReferenceDefinition,
    is_standalone_markdown_image,
    markdown_reference_definitions,
)
from docwen_core.links._non_embed import (
    _process_non_embed_links,
    markdown_inline_source_owners,
    project_field_links,
    split_markdown_block_segments,
    split_markdown_inline_segments,
)
from docwen_core.links._patterns import (
    IMAGE_EXTENSIONS,
    MD_EXTENSIONS,
    RESOURCELESS_IMAGE_CARRIER,
    WIKI_EMBED_PATTERN,
    WIKI_EMBED_SIZE_PATTERN,
)
from docwen_core.links._resolver import (
    get_file_type,
    normalize_link_target,
    resolve_file_path,
)
from docwen_core.links._resource_targets import rewrite_markdown_resource_targets
from docwen_core.links._source_document import (
    MarkdownBlockLine,
    MarkdownHeadingRange,
    markdown_heading_ranges,
    markdown_source_context_lines,
    markdown_source_projection,
)
from docwen_core.links._source_ownership import markdown_source_owners
from docwen_core.links.declared_resources import (
    DeclaredResourceError,
    DeclaredResourceResolver,
    bind_declared_markdown_images,
    reject_declared_input_link_lookups,
)

__all__ = [
    "IMAGE_EXTENSIONS",
    "MD_EXTENSIONS",
    "RESOURCELESS_IMAGE_CARRIER",
    "TABLE_CELL_BR_TOKEN",
    "WIKI_EMBED_PATTERN",
    "WIKI_EMBED_SIZE_PATTERN",
    "DeclaredResourceError",
    "DeclaredResourceResolver",
    "EmbeddedImageMode",
    "EmbeddedMdMode",
    "InlineImageBudget",
    "LinkErrorKind",
    "MarkdownBlockLine",
    "MarkdownHeadingRange",
    "MarkdownInlineSourceOwner",
    "MarkdownReferenceDefinition",
    "NotFoundAction",
    "_process_non_embed_links",
    "bind_declared_markdown_images",
    "decode_data_uri_image",
    "dispatch_error_output",
    "encode_markdown_angle_destination",
    "escape_markdown_source_literal",
    "escape_unescaped_pipes",
    "extract_block_by_id",
    "extract_section_by_heading",
    "format_image_placeholder",
    "get_file_type",
    "is_data_uri_image",
    "is_markdown_source_escaped",
    "is_standalone_markdown_image",
    "make_error_placeholder",
    "make_keep_link",
    "make_table_safe",
    "markdown_heading_ranges",
    "markdown_inline_source_owners",
    "markdown_reference_definitions",
    "markdown_source_context_lines",
    "markdown_source_owners",
    "markdown_source_projection",
    "markdown_table_cell_ranges",
    "markdown_table_delimiter",
    "normalize_docx_jpeg",
    "normalize_link_target",
    "parse_anchor",
    "process_embedded_image",
    "process_embedded_md_file",
    "process_markdown_links",
    "process_single_embed",
    "project_field_links",
    "reject_declared_input_link_lookups",
    "resolve_data_uri_image_to_temp_file",
    "resolve_embedded_links",
    "resolve_file_path",
    "restore_table_safe_breaks",
    "rewrite_markdown_resource_targets",
    "split_alt_text_and_size",
    "split_markdown_block_segments",
    "split_markdown_inline_segments",
    "split_yaml_front_matter_source",
    "strip_yaml_front_matter",
]
