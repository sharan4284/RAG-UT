"""
ExcelFlow Windows Desktop Excel Agent (Outbound WebSocket Client + GUI & CLI).

Runs in the Windows interactive desktop session on each user's computer:
1. Pairs cleanly with the user's cloud or local ExcelFlow account via a short-lived pairing code.
2. Persists device credentials under %LOCALAPPDATA%\\ExcelFlowAgent\\config.json.
3. Maintains a persistent outbound WebSocket (/api/agent/ws) to the ExcelFlow backend
   (supports ws:// for local dev and wss:// over TLS for cloud production).
4. Executes real Microsoft Excel Desktop automation locally (xlwings COM + pywin32 + openpyxl),
   verifies written cell values, and monitors open workbook changes back to the cloud.
"""

from __future__ import annotations

import argparse
import asyncio
import base64
import hashlib
import json
import os
import queue
import socket
import sys
import threading
import time
import urllib.error
import urllib.request
from pathlib import Path
from typing import Any, Dict, Optional

# Ensure ExcelFlow core services import both inside repo root and inside unpacked agent zip
HERE = Path(__file__).resolve().parent
BACKEND_CANDIDATE = HERE.parent / "backend"
for cand in (HERE, BACKEND_CANDIDATE):
    if (cand / "app" / "services" / "excel_automation.py").exists() and str(cand) not in sys.path:
        sys.path.insert(0, str(cand))

from app.core.config import resolve_local_workbook_path  # noqa: E402
from app.services.excel_automation import ExcelAutomationEngine  # noqa: E402


def _config_path() -> Path:
    base = Path(os.environ.get("LOCALAPPDATA") or (Path.home() / ".excelflow"))
    cfg_dir = base / "ExcelFlowAgent"
    cfg_dir.mkdir(parents=True, exist_ok=True)
    return cfg_dir / "config.json"


def load_agent_config() -> Dict[str, Any]:
    p = _config_path()
    if p.exists():
        try:
            return json.loads(p.read_text(encoding="utf-8"))
        except Exception:
            pass
    return {}


def save_agent_config(data: Dict[str, Any]) -> Path:
    p = _config_path()
    p.write_text(json.dumps(data, indent=2), encoding="utf-8")
    return p


def _machine_fingerprint() -> str:
    raw = f"{socket.gethostname()}|{os.environ.get('USERNAME', 'user')}|{os.environ.get('PROCESSOR_ARCHITECTURE', 'x64')}"
    return hashlib.sha256(raw.encode("utf-8")).hexdigest()[:24]


def _normalize_http_base(url: str) -> str:
    u = (url or "").strip().rstrip("/")
    if not u:
        raise ValueError("Server URL is required.")
    if u.startswith("ws://"):
        u = "http://" + u[5:]
    elif u.startswith("wss://"):
        u = "https://" + u[6:]
    elif not u.startswith(("http://", "https://")):
        u = "https://" + u
    return u


def _to_ws_url(http_base: str, device_token: str) -> str:
    if http_base.startswith("https://"):
        ws_base = "wss://" + http_base[len("https://"):]
    else:
        ws_base = "ws://" + http_base[len("http://"):]
    return f"{ws_base}/api/agent/ws?token={device_token}"


def pair_with_server(server_url: str, pairing_code: str, device_name: Optional[str] = None) -> Dict[str, Any]:
    base = _normalize_http_base(server_url)
    payload = json.dumps({
        "pairing_code": pairing_code.strip().upper(),
        "device_name": (device_name or socket.gethostname()).strip(),
        "machine_id": _machine_fingerprint(),
    }).encode("utf-8")
    req = urllib.request.Request(
        f"{base}/api/agent/pair",
        data=payload,
        headers={"Content-Type": "application/json"},
        method="POST",
    )
    try:
        with urllib.request.urlopen(req, timeout=20) as resp:
            res = json.loads(resp.read().decode("utf-8"))
    except urllib.error.HTTPError as he:
        err_txt = he.read().decode("utf-8", errors="replace")
        try:
            detail = json.loads(err_txt).get("detail", err_txt)
        except Exception:
            detail = err_txt
        raise RuntimeError(f"Pairing failed ({he.code}): {detail}") from he

    cfg = {
        "server_url": base,
        "agent_id": res["agent_id"],
        "device_token": res["device_token"],
        "session_id": res["session_id"],
        "device_name": res.get("device_name") or socket.gethostname(),
    }
    save_agent_config(cfg)
    return cfg


def execute_local_action(action: str, payload: Dict[str, Any]) -> Dict[str, Any]:
    """Executes an authorized Excel/Filesystem RPC locally inside this Windows interactive session."""
    if action == "detect_excel":
        return ExcelAutomationEngine.detect_excel_installation(force_refresh=bool(payload.get("refresh", True)))

    if action == "browse_fs":
        return ExcelAutomationEngine.browse_filesystem(payload.get("dir_path"))

    if action == "browse_dialog":
        chosen = ExcelAutomationEngine.open_native_file_dialog(payload.get("initial_dir"))
        return {"cancelled": not bool(chosen), "chosen": chosen}

    if action == "inspect":
        return ExcelAutomationEngine.inspect_workbook(payload["file_path"], approved_paths=payload.get("approved_paths"))

    if action == "create_workbook":
        return ExcelAutomationEngine.create_new_workbook(
            payload["file_path"],
            payload.get("worksheet_name", "Extracted_Data"),
            payload.get("headers"),
            approved_paths=payload.get("approved_paths"),
        )

    if action == "create_worksheet":
        return ExcelAutomationEngine.create_worksheet(
            payload["file_path"],
            payload["worksheet_name"],
            payload.get("headers"),
            approved_paths=payload.get("approved_paths"),
        )

    if action == "open_desktop":
        return ExcelAutomationEngine.open_workbook_in_desktop_excel(
            payload["file_path"],
            approved_paths=payload.get("approved_paths"),
        )

    if action == "update_workbook":
        return ExcelAutomationEngine.update_workbook_records(
            file_path_str=payload["file_path"],
            worksheet_name=payload.get("worksheet_name"),
            records_to_insert=payload.get("records") or [],
            column_mapping=payload.get("column_mapping"),
            duplicate_handling=payload.get("duplicate_handling", "update_existing"),
            create_missing_columns=bool(payload.get("create_missing_columns", True)),
            force_incompatible_columns=bool(payload.get("force_incompatible_columns", False)),
            approved_paths=payload.get("approved_paths"),
        )

    if action == "read_snapshot":
        return ExcelAutomationEngine.read_worksheet_snapshot(
            payload["file_path"],
            worksheet_name=payload.get("worksheet_name"),
            approved_paths=payload.get("approved_paths"),
        )

    if action == "read_grid":
        return ExcelAutomationEngine.read_worksheet_grid(
            payload["file_path"],
            worksheet_name=payload.get("worksheet_name"),
            limit=payload.get("limit", 500),
            approved_paths=payload.get("approved_paths"),
        )

    if action == "download_bytes":
        p = resolve_local_workbook_path(payload["file_path"], explicitly_approved_paths=payload.get("approved_paths"))
        if not p.exists():
            raise FileNotFoundError(f"Workbook not found: {p}")
        return {
            "filename": p.name,
            "content_b64": base64.b64encode(p.read_bytes()).decode("ascii"),
        }

    raise ValueError(f"Unsupported Excel agent action: {action}")


async def run_agent_ws_loop(
    cfg: Dict[str, Any],
    log_cb=None,
    status_cb=None,
    stop_event: Optional[threading.Event] = None,
) -> None:
    import websockets

    def _log(msg: str):
        if log_cb:
            log_cb(msg)
        else:
            print(f"[{time.strftime('%H:%M:%S')}] {msg}", flush=True)

    def _status(state: str, detail: str = ""):
        if status_cb:
            status_cb(state, detail)

    http_base = _normalize_http_base(cfg["server_url"])
    ws_url = _to_ws_url(http_base, cfg["device_token"])
    backoff = 2.0
    last_open_hashes: Dict[str, float] = {}

    while stop_event is None or not stop_event.is_set():
        try:
            _status("CONNECTING", f"Connecting to {http_base}...")
            async with websockets.connect(ws_url, ping_interval=20, ping_timeout=15, max_size=32 * 1024 * 1024) as ws:
                backoff = 2.0
                init_env = await asyncio.to_thread(ExcelAutomationEngine.detect_excel_installation, True)
                await ws.send(json.dumps({"type": "telemetry", **init_env}))
                _status("CONNECTED", f"Paired to {http_base} ({init_env.get('status')})")
                _log(f"Connected to {http_base} | Excel={init_env.get('status')} | Open workbooks={init_env.get('open_workbooks_count', 0)}")

                async def _heartbeat_loop():
                    while True:
                        await asyncio.sleep(8.0)
                        env = await asyncio.to_thread(ExcelAutomationEngine.detect_excel_installation, True)
                        await ws.send(json.dumps({"type": "heartbeat", **env}))
                        for ob in env.get("open_workbooks", []):
                            fp = ob.get("file_path")
                            if not fp or not Path(fp).exists():
                                continue
                            mtime = Path(fp).stat().st_mtime
                            prev_m = last_open_hashes.get(fp)
                            last_open_hashes[fp] = mtime
                            if prev_m is not None and mtime > prev_m:
                                await ws.send(json.dumps({
                                    "type": "workbook_changed",
                                    "file_path": fp,
                                    "workbook_name": ob.get("name"),
                                }))
                                _log(f"Detected local save in '{ob.get('name')}' -> notified cloud")

                hb_task = asyncio.create_task(_heartbeat_loop())
                try:
                    async for raw_msg in ws:
                        if stop_event is not None and stop_event.is_set():
                            break
                        msg = json.loads(raw_msg)
                        if msg.get("type") == "rpc_request":
                            req_id = msg["request_id"]
                            action = msg["action"]
                            payload = msg.get("payload") or {}
                            _log(f"Executing remote request: {action}")
                            try:
                                result = await asyncio.to_thread(execute_local_action, action, payload)
                                await ws.send(json.dumps({
                                    "type": "rpc_response",
                                    "request_id": req_id,
                                    "ok": True,
                                    "result": result,
                                }, default=str))
                            except FileNotFoundError as exc:
                                await ws.send(json.dumps({
                                    "type": "rpc_response", "request_id": req_id, "ok": False, "status_code": 404, "error": str(exc)
                                }))
                            except PermissionError as exc:
                                await ws.send(json.dumps({
                                    "type": "rpc_response", "request_id": req_id, "ok": False, "status_code": 403, "error": str(exc)
                                }))
                            except Exception as exc:
                                _log(f"Action {action} error: {exc}")
                                await ws.send(json.dumps({
                                    "type": "rpc_response", "request_id": req_id, "ok": False, "status_code": 400, "error": str(exc)
                                }))
                finally:
                    hb_task.cancel()
        except Exception as exc:
            _status("RECONNECTING", str(exc))
            _log(f"WebSocket reconnecting in {int(backoff)}s ({exc})")
            if stop_event is not None and stop_event.wait(backoff):
                break
            if stop_event is None:
                await asyncio.sleep(backoff)
            backoff = min(backoff * 1.6, 20.0)


def launch_desktop_gui(initial_server: Optional[str] = None, initial_code: Optional[str] = None):
    import tkinter as tk
    from tkinter import messagebox, scrolledtext, ttk

    cfg = load_agent_config()
    root = tk.Tk()
    root.title("ExcelFlow — Windows Local Excel Agent")
    root.geometry("680x500")
    root.configure(bg="#F1F5F9")

    log_q: "queue.Queue[tuple[str, Any]]" = queue.Queue()
    worker_stop: Optional[threading.Event] = None

    def enqueue_log(msg: str):
        log_q.put(("log", f"[{time.strftime('%H:%M:%S')}] {msg}"))

    def enqueue_status(state: str, detail: str):
        log_q.put(("status", (state, detail)))

    server_var = tk.StringVar(value=initial_server or cfg.get("server_url") or "http://127.0.0.1:8000")
    code_var = tk.StringVar(value=initial_code or "")
    device_var = tk.StringVar(value=cfg.get("device_name") or socket.gethostname())
    status_var = tk.StringVar(value="Ready — Enter Pairing Code from ExcelFlow Web App" if not cfg.get("device_token") else f"Saved Pairing ({cfg.get('device_name')})")

    header = tk.Frame(root, bg="#FFFFFF", padx=16, pady=12, relief="flat", bd=1)
    header.pack(fill="x", padx=12, pady=(12, 8))
    tk.Label(header, text="ExcelFlow Windows Excel Agent", font=("Segoe UI", 13, "bold"), bg="#FFFFFF", fg="#0F172A").pack(anchor="w")
    tk.Label(header, textvariable=status_var, font=("Segoe UI", 9), bg="#FFFFFF", fg="#1D4ED8").pack(anchor="w", pady=(2, 0))

    form = tk.Frame(root, bg="#FFFFFF", padx=16, pady=12)
    form.pack(fill="x", padx=12, pady=(0, 8))

    tk.Label(form, text="Cloud / Backend Server URL:", bg="#FFFFFF", fg="#334155").grid(row=0, column=0, sticky="w", pady=4)
    ttk.Entry(form, textvariable=server_var, width=48).grid(row=0, column=1, sticky="ew", padx=8, pady=4)

    tk.Label(form, text="Pairing Code (from Excel page):", bg="#FFFFFF", fg="#334155").grid(row=1, column=0, sticky="w", pady=4)
    ttk.Entry(form, textvariable=code_var, width=28).grid(row=1, column=1, sticky="w", padx=8, pady=4)

    tk.Label(form, text="Device Name:", bg="#FFFFFF", fg="#334155").grid(row=2, column=0, sticky="w", pady=4)
    ttk.Entry(form, textvariable=device_var, width=28).grid(row=2, column=1, sticky="w", padx=8, pady=4)
    form.columnconfigure(1, weight=1)

    btns = tk.Frame(root, bg="#F1F5F9")
    btns.pack(fill="x", padx=12, pady=(0, 8))

    def start_ws_worker(active_cfg: Dict[str, Any]):
        nonlocal worker_stop
        if worker_stop is not None:
            worker_stop.set()
        worker_stop = threading.Event()
        stop_ev = worker_stop

        def _runner():
            asyncio.run(run_agent_ws_loop(active_cfg, log_cb=enqueue_log, status_cb=enqueue_status, stop_event=stop_ev))

        threading.Thread(target=_runner, daemon=True).start()

    def on_pair_and_connect():
        code = code_var.get().strip()
        srv = server_var.get().strip()
        dev = device_var.get().strip()
        try:
            new_cfg = pair_with_server(srv, code, dev)
            enqueue_log(f"Paired cleanly as Agent #{new_cfg['agent_id']} ({new_cfg['device_name']})")
            start_ws_worker(new_cfg)
        except Exception as exc:
            messagebox.showerror("Pairing Error", str(exc))

    def on_test_excel():
        env = ExcelAutomationEngine.detect_excel_installation(force_refresh=True)
        enqueue_log(f"Local Excel check: {env.get('status')} | Open workbooks={env.get('open_workbooks_count', 0)}")

    ttk.Button(btns, text="Pair & Connect to Cloud", command=on_pair_and_connect).pack(side="left", padx=(0, 8))
    ttk.Button(btns, text="Detect Local Excel", command=on_test_excel).pack(side="left")

    log_box = scrolledtext.ScrolledText(root, height=13, font=("Consolas", 9), bg="#0F172A", fg="#E2E8F0")
    log_box.pack(fill="both", expand=True, padx=12, pady=(0, 12))

    def pump_logs():
        while not log_q.empty():
            kind, val = log_q.get_nowait()
            if kind == "log":
                log_box.insert("end", val + "\n")
                log_box.see("end")
            elif kind == "status":
                status_var.set(f"{val[0]} — {val[1]}")
        root.after(200, pump_logs)

    root.after(200, pump_logs)
    if cfg.get("device_token") and cfg.get("server_url"):
        start_ws_worker(cfg)

    def on_close():
        if worker_stop is not None:
            worker_stop.set()
        root.destroy()

    root.protocol("WM_DELETE_WINDOW", on_close)
    root.mainloop()


def main():
    parser = argparse.ArgumentParser(description="ExcelFlow Windows Desktop Excel Agent")
    parser.add_argument("--server", help="ExcelFlow backend URL (e.g. https://api.example.com or http://127.0.0.1:8000)")
    parser.add_argument("--pair", help="One-time pairing code generated in ExcelFlow web UI")
    parser.add_argument("--device", help="Friendly Windows computer name")
    parser.add_argument("--headless", action="store_true", help="Run without desktop GUI window")
    args = parser.parse_args()

    if args.pair and args.server:
        cfg = pair_with_server(args.server, args.pair, args.device)
        print(f"Paired cleanly as Agent #{cfg['agent_id']} ({cfg['device_name']}) -> {cfg['server_url']}")
        if args.headless:
            asyncio.run(run_agent_ws_loop(cfg))
            return

    if args.headless:
        cfg = load_agent_config()
        if args.server:
            cfg["server_url"] = _normalize_http_base(args.server)
        if not cfg.get("device_token") or not cfg.get("server_url"):
            print("Agent not paired yet. Run with --server URL --pair CODE", file=sys.stderr)
            sys.exit(1)
        asyncio.run(run_agent_ws_loop(cfg))
        return

    launch_desktop_gui(args.server, args.pair)


if __name__ == "__main__":
    main()
