"""Shared ASCII-only OPC identity and the existing package XML read budget."""

MAX_PACKAGE_XML_BYTES = 32 * 1024 * 1024
_ASCII_LOWER = str.maketrans("ABCDEFGHIJKLMNOPQRSTUVWXYZ", "abcdefghijklmnopqrstuvwxyz")


def opc_part_key(name: str) -> str:
    """Compare OPC names without applying Unicode case folding or URI decoding."""
    return name.lower() if name.isascii() else name.translate(_ASCII_LOWER)
