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

import json
import locale
import os
import platform
import re
import subprocess
import sys
import threading
from pathlib import Path

from hwp2pdf.constants import (
    applicable_output_formats,
    enabled_extensions,
    output_path_for,
)
from hwp2pdf.jobs import collect_files
from hwp2pdf.version import __version__

SERVER_NAME = "hwp2pdf"
SUPPORTED_PROTOCOLS = ("2024-11-05", "2025-03-26", "2025-06-18")
DEFAULT_PROTOCOL = "2025-06-18"
LIST_LIMIT = 500
OUTPUT_TAIL = 40
DEFAULT_JOB_TIMEOUT = 600

# One conversion at a time: concurrent batches would race on the shared staging
# folder (deterministic temp names) and on the Hangul running-check. Other
# requests (ping, list, check) are not held up by this.
CONVERT_LOCK = threading.Lock()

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


def _run_streaming(cmd, on_line, **kwargs):
    """Run ``cmd``, calling ``on_line`` for each output line as it arrives."""
    lines = []
    proc = subprocess.Popen(cmd, **kwargs)
    for raw in proc.stdout:
        line = _decode(raw).rstrip("\r\n")
        if line.strip():
            lines.append(line)
            on_line(line)
    proc.stdout.close()
    return proc.wait(), lines


def tool_convert(args, runner=None, progress=None):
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
    run = runner or _run_streaming
    with CONVERT_LOCK:
        returncode, lines = run(
            cmd,
            progress or (lambda _line: None),
            stdin=subprocess.DEVNULL,
            stdout=subprocess.PIPE,
            stderr=subprocess.STDOUT,
            env=env,
            creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0),
        )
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
        "exit_code": returncode,
        "status": {0: "ok", 2: "partial"}.get(returncode, "failed"),
        "sources": len(plan),
        "outputs": outputs,
        "kept_existing": kept,
        "log_csv": log_csv,
        "output_tail": lines[-OUTPUT_TAIL:],
    }
    if returncode not in (0, 2):
        raise ToolError(json.dumps(result, ensure_ascii=False, indent=2))
    return result


STREAMING = {"hwp2pdf_convert"}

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


def call_tool(name, arguments, progress=None):
    handler = HANDLERS.get(name)
    if handler is None:
        return _text(f"unknown tool: {name}", is_error=True)
    try:
        if progress is not None and name in STREAMING:
            return _text(handler(arguments or {}, progress=progress))
        return _text(handler(arguments or {}))
    except ToolError as e:
        return _text(str(e), is_error=True)
    except Exception as e:  # noqa: BLE001 -- reported to the client, server keeps running
        return _text(f"{type(e).__name__}: {e}", is_error=True)


def _progress_sender(msg, emit):
    """Line callback that forwards converter output as notifications/progress.

    Sent only when the client asked for progress with ``_meta.progressToken``;
    each notification also tells such clients the call is still alive.
    """
    params = msg.get("params") or {}
    token = (params.get("_meta") or {}).get("progressToken") if isinstance(params, dict) else None
    if token is None or emit is None:
        return None
    count = [0]

    def send(line):
        count[0] += 1
        emit({"jsonrpc": "2.0", "method": "notifications/progress",
              "params": {"progressToken": token, "progress": count[0], "message": line[:300]}})
    return send


def handle(msg, emit=None):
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
        return _result(msg_id, call_tool(params.get("name"), params.get("arguments"),
                                         progress=_progress_sender(msg, emit)))
    return _error(msg_id, -32601, f"Method not found: {method}")


def serve(stdin=None, stdout=None):
    """Read requests line by line. ``tools/call`` runs on its own thread, so a long
    conversion does not hold up ``ping`` or other requests, and its progress
    notifications go out while it runs."""
    stdin = stdin or sys.stdin.buffer
    stdout = stdout or sys.stdout.buffer
    # From here on anything printed (by us or a library) goes to stderr; the
    # protocol stream is written only through ``emit``.
    sys.stdout = sys.stderr
    lock = threading.Lock()
    workers = []

    def emit(reply):
        line = (json.dumps(reply, ensure_ascii=True) + "\n").encode("ascii")
        with lock:
            stdout.write(line)
            stdout.flush()

    def answer(msg):
        reply = handle(msg, emit)
        if reply is not None:
            emit(reply)

    for raw in stdin:
        if not raw.strip():
            continue
        try:
            msg = json.loads(raw.decode("utf-8", errors="replace"))
        except ValueError:
            emit(_error(None, -32700, "Parse error"))
            continue
        if isinstance(msg, list):
            replies = [r for r in (handle(m, emit) for m in msg) if r is not None]
            if replies:
                emit(replies)
        elif isinstance(msg, dict) and msg.get("method") == "tools/call" and msg.get("id") is not None:
            worker = threading.Thread(target=answer, args=(msg,), daemon=True)
            worker.start()
            workers.append(worker)
        else:
            answer(msg)
    for worker in workers:  # stdin closed: let running calls finish and answer
        worker.join()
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
