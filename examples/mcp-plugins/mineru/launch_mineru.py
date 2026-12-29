#!/usr/bin/env python3
# /// script
# requires-python = ">=3.11"
# dependencies = []
# ///
"""Portable launcher for the MinerU MCP server.

Resolves `mineru-open-mcp` via PATH or `~/.local/bin/`, loads credentials from
process environment or workspace `.env` (`MINERU_MCP_API_TOKEN` or
`MINERU_API_TOKEN`), and defaults to direct connections unless
`MINERU_USE_PROXY=1`.
"""

from __future__ import annotations

import argparse
import os
from pathlib import Path
import shutil
import subprocess
import sys


def _find_workspace_root() -> Path:
    here = Path(__file__).resolve()
    for parent in here.parents:
        if (parent / ".agents").is_dir() or (parent / ".git").exists():
            return parent
    return Path.cwd()


def _load_dotenv(env_path: Path) -> dict[str, str]:
    values: dict[str, str] = {}
    if not env_path.is_file():
        return values
    for raw_line in env_path.read_text(encoding="utf-8", errors="replace").splitlines():
        line = raw_line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, val = line.split("=", 1)
        key, val = key.strip(), val.strip()
        if len(val) >= 2 and val[0] == val[-1] and val[0] in ("'", '"'):
            val = val[1:-1]
        values[key] = val
    return values


def _resolve_binary() -> str | None:
    found = shutil.which("mineru-open-mcp")
    if found:
        return found
    home_bin = Path.home() / ".local" / "bin"
    for name in ("mineru-open-mcp.exe", "mineru-open-mcp"):
        cand = home_bin / name
        if cand.is_file():
            return str(cand)
    return None


def _build_env(ws_root: Path) -> tuple[dict[str, str], str]:
    env = dict(os.environ)
    dotenv = _load_dotenv(ws_root / ".env")

    token_source = "process_env"
    if not env.get("MINERU_API_TOKEN"):
        if dotenv.get("MINERU_MCP_API_TOKEN"):
            env["MINERU_API_TOKEN"] = dotenv["MINERU_MCP_API_TOKEN"]
            token_source = ".env:MINERU_MCP_API_TOKEN"
        elif dotenv.get("MINERU_API_TOKEN"):
            env["MINERU_API_TOKEN"] = dotenv["MINERU_API_TOKEN"]
            token_source = ".env:MINERU_API_TOKEN"
        else:
            token_source = "missing"

    use_proxy = (env.get("MINERU_USE_PROXY") or dotenv.get("MINERU_USE_PROXY") or "").strip().lower()
    if use_proxy not in ("1", "true", "yes"):
        env["HTTP_PROXY"] = ""
        env["HTTPS_PROXY"] = ""
        env["NO_PROXY"] = "*"
        env["no_proxy"] = "*"

    return env, token_source


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Portable MinerU MCP launcher.")
    parser.add_argument(
        "--self-check",
        action="store_true",
        help="Verify binary and token availability without starting the MCP server or printing secrets.",
    )
    args, passthrough = parser.parse_known_args(argv)

    ws_root = _find_workspace_root()
    binary = _resolve_binary()
    env, token_source = _build_env(ws_root)

    if args.self_check:
        print(f"[INFO] workspace_root={ws_root}")
        print(f"[INFO] binary_found={bool(binary)} path={binary or 'NOT_FOUND'}")
        print(f"[INFO] token_source={token_source} token_present={bool(env.get('MINERU_API_TOKEN'))}")
        print(f"[INFO] direct_no_proxy={env.get('NO_PROXY') == '*' and env.get('HTTP_PROXY') == ''}")
        return 0 if (binary and env.get("MINERU_API_TOKEN")) else 1

    if not binary:
        print("[ERROR] mineru-open-mcp executable not found in PATH or ~/.local/bin/", file=sys.stderr)
        return 1
    if not env.get("MINERU_API_TOKEN"):
        print("[ERROR] MINERU_API_TOKEN (or MINERU_MCP_API_TOKEN) not found in environment or workspace .env", file=sys.stderr)
        return 1

    proc = subprocess.run([binary, *passthrough], env=env, check=False)
    return proc.returncode


if __name__ == "__main__":
    raise SystemExit(main())
