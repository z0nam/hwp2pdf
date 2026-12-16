"""``hwp2pdf mcp`` -- a small stdio MCP server over the same CLI.

Claude Desktop's Cowork runs its shell inside a Linux VM, so a skill there
cannot call ``hwp2pdf-cli`` on the PC. A local stdio MCP server listed in the
plugin's ``.mcp.json`` is started by Desktop on the PC itself, which is what
this module is for. The shell path (skill -> ``hwp2pdf-cli``) is unchanged.

- Standard library only: line-delimited JSON-RPC 2.0 on stdin/stdout.
  stdout carries protocol messages only (ASCII-escaped JSON, so the console
  code page never matters); diagnostics go to stderr.
- Conversion runs this same program again as a child process with ``--local``,
  so Hancom COM lives in its own process and nothing the converter prints can
  corrupt the protocol stream.
- Tools only read documents and write new output files beside them. Existing
  outputs are kept unless the caller asks for ``overwrite``; the source is
  never modified. Running Hangul is never closed (no ``--kill-hwp``) and the
  remote conversion server is never used.
"""

import contextlib
import json
import locale
import os
import platform
import re
import subprocess
import sys
from pathlib import Path

from hwp2pdf.constants import applicable_output_formats, enabled_extensions, output_path_for
from hwp2pdf.jobs import collect_files
from hwp2pdf.version import __version__

SERVER_NAME = "hwp2pdf"
SUPPORTED_PROTOCOLS = ("2024-11-05", "2025-03-26", "2025-06-18")
DEFAULT_PROTOCOL = "2025-06-18"
LIST_LIMIT = 500
OUTPUT_TAIL = 40
DEFAULT_JOB_TIMEOUT = 600

PATH_HINT = (
    "Give a path on this PC (for example C:\\Users\\...\\file.hwp). "
    "Paths inside a Cowork VM (/sessions/..., /mnt/...) are not visible here."
)

FORMATS_SCHEMA = {
    "type": "array",
    "items": {"type": "string", "enum": ["pdf", "docx", "hwpx"]},
    "description": "Output formats. Default [\"pdf\"]. hwpx applies to .hwp sources only.",
}

TOOLS = [
    {
        "name": "hwp2pdf_convert",
        "description": (
            "Convert an HWP/HWPX file, or every HWP/HWPX file in a folder, with this PC's "
            "Hancom Office. Outputs are written beside each source with the same name "
            "(report.hwp -> report.pdf); the source is never changed. Existing outputs are "
            "skipped unless overwrite is true. Fails if Hangul is already open: ask the user "
            "to save and close it. " + PATH_HINT
        ),
        "inputSchema": {
            "type": "object",
            "properties": {
                "path": {"type": "string", "description": "HWP/HWPX file or folder on this PC."},
                "formats": FORMATS_SCHEMA,
                "recursive": {"type": "boolean", "description": "Include subfolders. Default false."},
                "overwrite": {
                    "type": "boolean",
                    "description": "Replace outputs that already exist. Default false (skip them).",
                },
                "rhwp_fallback": {
                    "type": "boolean",
                    "description": "If Hancom Office cannot start, render PDF with bundled rhwp "
                                   "(approximate layout; tell the user). Default false.",
                },
            },
            "required": ["path"],
        },
    },
    {
        "name": "hwp2pdf_list_files",
        "description": (
            "List the HWP/HWPX files a conversion of this path would pick up, and which "
            "outputs already exist. Use before a folder conversion to tell the user how many "
            "files there are. " + PATH_HINT
        ),
        "inputSchema": {
            "type": "object",
            "properties": {
                "path": {"type": "string", "description": "HWP/HWPX file or folder on this PC."},
                "formats": FORMATS_SCHEMA,
                "recursive": {"type": "boolean", "description": "Include subfolders. Default false."},
            },
            "required": ["path"],
        },
    },
    {
        "name": "hwp2pdf_check",
        "description": (
            "Report the hwp2pdf version and whether this PC can convert: Hancom Office "
            "registration, Hangul windows already open, and the rhwp fallback."
        ),
        "inputSchema": {"type": "object", "properties": {}},
    },
]


class ToolError(Exception):
    """A tool failure reported to the client as ``isError`` content."""


# --- helpers ------------------------------------------------------------------------------------

def _formats(value):
    if value in (None, [], ""):
        return ("PDF",)
    if isinstance(value, str):
        value = [value]
    if not isinstance(value, list):
        raise ToolError("formats must be a list of pdf/docx/hwpx")
    out = []
    for item in value:
        name = str(item).strip().upper()
        if name not in ("PDF", "DOCX", "HWPX"):
            raise ToolError(f"unsupported format: {item!r} (use pdf, docx or hwpx)")
        if name not in out:
            out.append(name)
    return tuple(out)


def _target(args):
    raw = args.get("path")
    if not isinstance(raw, str) or not raw.strip():
        raise ToolError("path is required")
    target = Path(raw.strip()).expanduser()
    if not target.exists():
        raise ToolError(f"Target not found: {target}. {PATH_HINT}")
    if target.is_file() and target.suffix.lower() not in enabled_extensions():
        raise ToolError(f"Not an HWP/HWPX file: {target}")
    if not (target.is_file() or target.is_dir()):
        raise ToolError(f"Target must be a file or folder: {target}")
    return target


def _plan(target, formats, recursive):
    """[(source, [(format, output_path), ...]), ...] as the CLI would convert them."""
    plan = []
    for source in collect_files(str(target), bool(recursive)):
        outputs = [(fmt, output_path_for(source, fmt))
                   for fmt in applicable_output_formats(source, formats)]
        plan.append((source, outputs))
    return plan


def _mtime(path):
    try:
        return path.stat().st_mtime_ns
    except OSError:
        return None


def _self_command():
    """Run this same program as the CLI: the frozen exe, or ``python -m hwp2pdf.cli``."""
    if getattr(sys, "frozen", False):
        return [sys.executable]
    return [sys.executable, "-m", "hwp2pdf.cli"]


def _decode(data: bytes) -> str:
    try:
        return data.decode("utf-8")
    except UnicodeDecodeError:
        return data.decode(locale.getpreferredencoding(False) or "utf-8", errors="replace")


# --- tools --------------------------------------------------------------------------------------

def tool_check(_args):
    from hwp2pdf.backends.local_rhwp import find_rhwp
    from hwp2pdf.backends.windows_com import probe_hwp

    hancom = probe_hwp()
    rhwp = find_rhwp()
    return {
        "version": __version__,
        "platform": platform.platform(),
        "frozen": bool(getattr(sys, "frozen", False)),
        "hancom_installed": bool(hancom.get("installed")),
        "hancom_detail": hancom.get("detail", ""),
        "hangul_running_pids": list(hancom.get("running") or []),
        "rhwp_fallback_available": rhwp is not None,
        "can_convert": bool(hancom.get("installed")) and not hancom.get("running"),
    }


def tool_list_files(args):
    target = _target(args)
    formats = _formats(args.get("formats"))
    plan = _plan(target, formats, args.get("recursive"))
    files = [{
        "path": str(source),
        "outputs": [{"format": fmt.lower(), "path": str(out), "exists": out.exists()}
                    for fmt, out in outputs],
    } for source, outputs in plan[:LIST_LIMIT]]
    return {"count": len(plan), "truncated": len(plan) > LIST_LIMIT, "files": files}


def tool_convert(args, runner=None):
    target = _target(args)
    formats = _formats(args.get("formats"))
    recursive = bool(args.get("recursive"))
    overwrite = bool(args.get("overwrite"))
    plan = _plan(target, formats, recursive)
    if not plan:
        raise ToolError(f"No HWP/HWPX files to convert in {target}")
    before = {str(out): _mtime(out) for _s, outs in plan for _f, out in outs}

    cmd = _self_command() + [str(target), "--local", "--timeout", str(DEFAULT_JOB_TIMEOUT)]
    cmd += ["--" + fmt.lower() for fmt in formats]
    if recursive:
        cmd.append("--recursive")
    if not overwrite:
        cmd.append("--no-overwrite")
    if args.get("rhwp_fallback"):
        cmd.append("--rhwp-fallback")

    env = dict(os.environ, PYTHONIOENCODING="utf-8", PYTHONUTF8="1")
    env.pop("HWP2PDF_SERVER_URL", None)
    run = runner or subprocess.run
    proc = run(
        cmd,
        stdin=subprocess.DEVNULL,
        stdout=subprocess.PIPE,
        stderr=subprocess.STDOUT,
        env=env,
        creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
    )
    text = _decode(proc.stdout or b"")
    lines = [line for line in text.splitlines() if line.strip()]
    log_csv = next((m.group(1).strip() for m in (re.match(r"Log:\s*(.+)", ln) for ln in lines) if m), "")

    outputs, kept = [], []
    for _source, outs in plan:
        for fmt, out in outs:
            if not out.exists():
                continue
            entry = {"format": fmt.lower(), "path": str(out)}
            old = before[str(out)]
            (kept if old is not None and _mtime(out) == old else outputs).append(entry)

    result = {
        "exit_code": proc.returncode,
        "status": {0: "ok", 2: "partial"}.get(proc.returncode, "failed"),
        "sources": len(plan),
        "outputs": outputs,
        "kept_existing": kept,
        "log_csv": log_csv,
        "output_tail": lines[-OUTPUT_TAIL:],
    }
    if proc.returncode not in (0, 2):
        raise ToolError(json.dumps(result, ensure_ascii=False, indent=2))
    return result


HANDLERS = {
    "hwp2pdf_convert": tool_convert,
    "hwp2pdf_list_files": tool_list_files,
    "hwp2pdf_check": tool_check,
}


# --- protocol -----------------------------------------------------------------------------------

def _result(msg_id, result):
    return {"jsonrpc": "2.0", "id": msg_id, "result": result}


def _error(msg_id, code, message):
    return {"jsonrpc": "2.0", "id": msg_id, "error": {"code": code, "message": message}}


def _text(payload, is_error=False):
    text = payload if isinstance(payload, str) else json.dumps(payload, ensure_ascii=False, indent=2)
    out = {"content": [{"type": "text", "text": text}]}
    if is_error:
        out["isError"] = True
    return out


def call_tool(name, arguments):
    handler = HANDLERS.get(name)
    if handler is None:
        return _text(f"unknown tool: {name}", is_error=True)
    try:
        # Anything a helper prints must not reach the protocol stream.
        with contextlib.redirect_stdout(sys.stderr):
            return _text(handler(arguments or {}))
    except ToolError as e:
        return _text(str(e), is_error=True)
    except Exception as e:  # noqa: BLE001 -- reported to the client, server keeps running
        return _text(f"{type(e).__name__}: {e}", is_error=True)


def handle(msg):
    """One JSON-RPC message -> response dict, or None for notifications."""
    if not isinstance(msg, dict) or msg.get("jsonrpc") != "2.0" or "method" not in msg:
        if isinstance(msg, dict) and "id" in msg and ("result" in msg or "error" in msg):
            return None  # a response to something we never asked; ignore
        return _error(msg.get("id") if isinstance(msg, dict) else None, -32600, "Invalid Request")
    method, msg_id = msg["method"], msg.get("id")
    params = msg.get("params") or {}
    if msg_id is None:
        return None  # notifications (initialized, cancelled, ...) need no answer
    if method == "initialize":
        requested = params.get("protocolVersion")
        return _result(msg_id, {
            "protocolVersion": requested if requested in SUPPORTED_PROTOCOLS else DEFAULT_PROTOCOL,
            "capabilities": {"tools": {}},
            "serverInfo": {"name": SERVER_NAME, "version": __version__},
            "instructions": "Convert HWP/HWPX on this PC with Hancom Office. Paths are PC paths.",
        })
    if method == "ping":
        return _result(msg_id, {})
    if method == "tools/list":
        return _result(msg_id, {"tools": TOOLS})
    if method == "tools/call":
        return _result(msg_id, call_tool(params.get("name"), params.get("arguments")))
    return _error(msg_id, -32601, f"Method not found: {method}")


def serve(stdin=None, stdout=None):
    stdin = stdin or sys.stdin.buffer
    stdout = stdout or sys.stdout.buffer
    for raw in stdin:
        if not raw.strip():
            continue
        try:
            msg = json.loads(raw.decode("utf-8", errors="replace"))
        except ValueError:
            reply = _error(None, -32700, "Parse error")
        else:
            if isinstance(msg, list):
                replies = [r for r in (handle(m) for m in msg) if r is not None]
                reply = replies or None
            else:
                reply = handle(msg)
        if reply is not None:
            stdout.write((json.dumps(reply, ensure_ascii=True) + "\n").encode("ascii"))
            stdout.flush()
    return 0


def main(argv=None):
    argv = list(sys.argv[1:] if argv is None else argv)
    if argv and argv[0] in ("-h", "--help"):
        print("usage: hwp2pdf mcp\n\nRun a stdio MCP server (for Claude Desktop / Cowork).",
              file=sys.stderr)
        return 0
    try:
        return serve()
    except KeyboardInterrupt:
        return 0


if __name__ == "__main__":
    raise SystemExit(main())
