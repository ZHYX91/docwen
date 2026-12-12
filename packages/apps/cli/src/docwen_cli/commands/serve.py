"""Register and execute the DocWen Machine Protocol stdio server."""

from __future__ import annotations

import argparse
from typing import Any

from docwen_cli.i18n import cli_t
from docwen_cli.parser import get_common_parser


def register_serve_parser(subparsers: Any) -> None:
    parser = subparsers.add_parser(
        "serve",
        parents=[get_common_parser()],
        help=cli_t("cli.help.serve"),
        description=cli_t("cli.help.serve"),
    )
    parser.add_argument(
        "--stdio",
        action="store_true",
        required=True,
        help=cli_t("cli.help.stdio"),
    )
    parser.add_argument("--managed", action="store_true", help=cli_t("cli.help.managed"))
    parser.add_argument("--parent-pid", type=int, help=cli_t("cli.help.parent_pid"))
    parser.set_defaults(command_path="serve")


def execute_serve(args: argparse.Namespace, server: Any) -> int:
    if getattr(args, "managed", False) or getattr(args, "parent_pid", None) is not None:
        raise ValueError("Managed stdio must use DocWenCLI serve --stdio --managed --parent-pid PID")
    if not args.stdio:
        raise ValueError("serve requires --stdio")
    if server is None:
        raise RuntimeError("Machine Protocol server is not configured")
    return int(server.run())


__all__ = ["execute_serve", "register_serve_parser"]
