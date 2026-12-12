"""Strict Content-Length framing for DocWen Machine Protocol v2."""

from __future__ import annotations

import json
import math
import re
import threading
from decimal import Decimal, InvalidOperation
from typing import Any, BinaryIO, Never

MAX_MESSAGE_BYTES = 16 * 1024 * 1024
MAX_HEADER_BYTES = 64
_HEADER = re.compile(rb"Content-Length: ([1-9][0-9]*)\r\n\r\n")


class FramingError(ValueError):
    """The input stream did not contain one canonical complete frame."""

    def __init__(self, code: str, message: str) -> None:
        super().__init__(message)
        self.code = code


def _reject_non_json_number(literal: str) -> Never:
    raise ValueError(f"Invalid JSON number: {literal}")


def _unique_object(pairs: list[tuple[str, Any]]) -> dict[str, Any]:
    result = dict(pairs)
    if len(result) != len(pairs):
        raise ValueError("duplicate object key")
    return result


def _parse_decimal(token: str) -> float:
    value = float(token)
    if not math.isfinite(value) or (value.is_integer() and Decimal(token) != value):
        raise ValueError("unrepresentable JSON number")
    return value


def _check_wire_value(value: Any, depth: int = 0) -> None:
    if isinstance(value, (dict, list, tuple)):
        if depth >= 128:
            raise ValueError("excessive nesting")
        if isinstance(value, dict):
            for key, item in value.items():
                if not isinstance(key, str):
                    raise ValueError("invalid key")
                key.encode("utf-8")
                _check_wire_value(item, depth + 1)
        else:
            for item in value:
                _check_wire_value(item, depth + 1)
    elif isinstance(value, str):
        value.encode("utf-8")
    elif isinstance(value, float) and value.is_integer() and Decimal(repr(value)) != value:
        # The JSON encoder would emit an exponent token that _parse_decimal rejects.
        raise ValueError("unrepresentable JSON number")


def read_frame(stream: BinaryIO) -> dict[str, Any] | None:
    """Read one frame; return ``None`` only for clean EOF between frames."""

    header = bytearray()
    while not header.endswith(b"\r\n\r\n"):
        byte = stream.read(1)
        if not byte:
            if not header:
                return None
            raise FramingError("frame_header_truncated", "frame header ended before CRLF CRLF")
        header.extend(byte)
        if len(header) > MAX_HEADER_BYTES:
            raise FramingError("frame_header_too_large", "frame header exceeds the protocol limit")

    match = _HEADER.fullmatch(bytes(header))
    if match is None:
        raise FramingError("invalid_frame_header", "frame must contain one canonical Content-Length header")
    content_length = int(match.group(1))
    if content_length > MAX_MESSAGE_BYTES:
        raise FramingError("frame_too_large", f"frame exceeds {MAX_MESSAGE_BYTES} bytes")
    body = _read_exact(stream, content_length)
    try:
        payload = json.loads(
            body.decode("utf-8"),
            parse_constant=_reject_non_json_number,
            parse_float=_parse_decimal,
            object_pairs_hook=_unique_object,
        )
        _check_wire_value(payload)
    except (ValueError, RecursionError, InvalidOperation) as exc:
        raise FramingError("invalid_frame_payload", "frame body must be one UTF-8 JSON object") from exc
    if not isinstance(payload, dict):
        raise FramingError("invalid_frame_payload", "frame body must be one JSON object")
    return payload


def _read_exact(stream: BinaryIO, length: int) -> bytes:
    chunks = bytearray()
    while len(chunks) < length:
        chunk = stream.read(length - len(chunks))
        if not chunk:
            raise FramingError("frame_length_mismatch", "declared Content-Length exceeds available bytes")
        chunks.extend(chunk)
    return bytes(chunks)


def encode_frame(payload: dict[str, Any]) -> bytes:
    """Validate the exact UTF-8 byte budget without writing to the transport."""
    try:
        _check_wire_value(payload)
        body = json.dumps(payload, ensure_ascii=False, allow_nan=False, separators=(",", ":")).encode("utf-8")
    except (TypeError, ValueError) as exc:
        raise FramingError("invalid_frame_payload", "frame body must be one UTF-8 JSON object") from exc
    if len(body) > MAX_MESSAGE_BYTES:
        raise FramingError("frame_too_large", f"frame exceeds {MAX_MESSAGE_BYTES} bytes")
    return f"Content-Length: {len(body)}\r\n\r\n".encode("ascii") + body


class FrameWriter:
    """Serialize complete JSON frames atomically across task worker threads."""

    def __init__(self, stream: BinaryIO) -> None:
        self._stream = stream
        self._lock = threading.Lock()

    def write(self, payload: dict[str, Any]) -> None:
        self.write_frame(encode_frame(payload))

    def write_frame(self, frame: bytes) -> None:
        """Write a complete frame prepared by encode_frame."""
        with self._lock:
            remaining = memoryview(frame)
            while remaining:
                written = self._stream.write(remaining)
                if not written or written < 0 or written > len(remaining):
                    raise OSError("Machine transport failed to write a complete frame")
                remaining = remaining[written:]
            self._stream.flush()


__all__ = ["MAX_MESSAGE_BYTES", "FrameWriter", "FramingError", "encode_frame", "read_frame"]
