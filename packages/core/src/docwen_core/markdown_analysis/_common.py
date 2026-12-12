"""Wire primitives shared by Markdown analysis and occurrence binding."""

import json
import re
from hashlib import sha256

MAX_SOURCE_BYTES = 32 * 1024 * 1024
MAX_ANALYSIS_BYTES = 8 * 1024 * 1024
MAX_BINDING_BYTES = 4 * 1024 * 1024
MAX_SEGMENTS = 256
MAX_REQUESTS = 16_384
MAX_TARGET_LENGTH = 4096

REQUEST_SCHEMA = "docwen.markdown_resource_requests.v1"
BINDING_SCHEMA = "docwen.markdown_resource_bindings.v1"
GRAMMAR = "docwen.markdown_semantics.v3"


class MarkdownAnalysisError(ValueError):
    """A stable reason without the user's source, filename or navigation URI."""

    def __init__(self, code: str) -> None:
        self.code = code
        super().__init__(code)


def require(condition: bool, code: str) -> None:
    if not condition:
        raise MarkdownAnalysisError(code)


def valid_id(value: object) -> bool:
    return isinstance(value, str) and re.fullmatch(r"[a-zA-Z0-9][a-zA-Z0-9._:-]{0,127}", value) is not None


def valid_digest(value: object) -> bool:
    return isinstance(value, str) and re.fullmatch("[0-9a-f]{64}", value) is not None


def digest(data: bytes) -> str:
    return sha256(data).hexdigest()


def canonical_json_bytes(value: object) -> bytes:
    """Serialize closed, string-keyed wire objects without BOM or trailing whitespace."""
    try:
        return json.dumps(value, ensure_ascii=False, allow_nan=False, separators=(",", ":"), sort_keys=True).encode()
    except (TypeError, ValueError, RecursionError) as exc:
        raise MarkdownAnalysisError("invalid_analysis_json") from exc
