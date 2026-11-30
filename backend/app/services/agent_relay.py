"""
Persistent Outbound WebSocket Relay for Paired User Windows Excel Agents.

When ExcelFlow runs in the cloud (or any remote server), each user's Windows
Desktop PC maintains a persistent authenticated outbound WebSocket connection
to `/api/agent/ws`. Document-to-Excel operations for that user session are
dispatched securely over the WebSocket to their local Windows Excel Agent, which
drives xlwings/COM against their locally installed Microsoft Excel Desktop and
returns cell-verified results.
"""

from __future__ import annotations

import asyncio
import logging
import time
import uuid
from dataclasses import dataclass, field
from typing import Any, Dict, List, Optional

from fastapi import WebSocket

logger = logging.getLogger(__name__)


@dataclass
class ConnectedAgent:
    agent_id: int
    session_id: str
    device_name: str
    websocket: WebSocket
    connected_at: float = field(default_factory=time.time)
    last_seen_at: float = field(default_factory=time.time)
    excel_installed: bool = False
    excel_status: str = "CONNECTED"
    open_workbooks: List[Dict[str, Any]] = field(default_factory=list)


class AgentRelayManager:
    """Tracks live paired Windows Excel Agents and orchestrates JSON-RPC calls over WS."""

    def __init__(self) -> None:
        self._agents_by_id: Dict[int, ConnectedAgent] = {}
        self._session_agents: Dict[str, List[int]] = {}
        self._pending: Dict[str, asyncio.Future] = {}
        self._lock = asyncio.Lock()

    async def register(
        self,
        agent_id: int,
        session_id: str,
        device_name: str,
        websocket: WebSocket,
        telemetry: Optional[Dict[str, Any]] = None,
    ) -> ConnectedAgent:
        async with self._lock:
            existing = self._agents_by_id.pop(agent_id, None)
            if existing is not None:
                try:
                    await existing.websocket.close(code=1000)
                except Exception:
                    pass

            meta = telemetry or {}
            conn = ConnectedAgent(
                agent_id=agent_id,
                session_id=session_id,
                device_name=device_name,
                websocket=websocket,
                excel_installed=bool(meta.get("excel_installed", False)),
                excel_status=str(meta.get("status", "CONNECTED")),
                open_workbooks=list(meta.get("open_workbooks") or []),
            )
            self._agents_by_id[agent_id] = conn
            bucket = self._session_agents.setdefault(session_id, [])
            if agent_id not in bucket:
                bucket.append(agent_id)
            logger.info(f"Paired Excel Agent #{agent_id} ({device_name}) connected for session {session_id}")
            return conn

    async def unregister(self, agent_id: int) -> None:
        async with self._lock:
            conn = self._agents_by_id.pop(agent_id, None)
            if conn:
                bucket = self._session_agents.get(conn.session_id, [])
                if agent_id in bucket:
                    bucket.remove(agent_id)
                if not bucket:
                    self._session_agents.pop(conn.session_id, None)
                logger.info(f"Excel Agent #{agent_id} disconnected for session {conn.session_id}")

    async def update_telemetry(self, agent_id: int, telemetry: Dict[str, Any]) -> None:
        conn = self._agents_by_id.get(agent_id)
        if not conn:
            return
        conn.last_seen_at = time.time()
        if "excel_installed" in telemetry:
            conn.excel_installed = bool(telemetry["excel_installed"])
        if "status" in telemetry:
            conn.excel_status = str(telemetry["status"])
        if "open_workbooks" in telemetry:
            conn.open_workbooks = list(telemetry.get("open_workbooks") or [])

    def get_online_agent(self, session_id: str) -> Optional[ConnectedAgent]:
        ids = self._session_agents.get(session_id) or []
        for aid in reversed(ids):
            conn = self._agents_by_id.get(aid)
            if conn is not None:
                return conn
        return None

    def has_online_agent(self, session_id: str) -> bool:
        return self.get_online_agent(session_id) is not None

    def get_session_status(self, session_id: str) -> Optional[Dict[str, Any]]:
        conn = self.get_online_agent(session_id)
        if not conn:
            return None
        return {
            "agent_id": conn.agent_id,
            "device_name": conn.device_name,
            "online": True,
            "excel_installed": conn.excel_installed,
            "open_workbooks": conn.open_workbooks,
            "open_workbooks_count": len(conn.open_workbooks),
            "execution_mode": "paired_windows_agent_ws",
            "status": conn.excel_status,
        }

    def resolve_rpc_response(self, request_id: str, payload: Dict[str, Any]) -> None:
        fut = self._pending.pop(request_id, None)
        if fut and not fut.done():
            fut.set_result(payload)

    async def call_agent(
        self,
        session_id: str,
        action: str,
        payload: Optional[Dict[str, Any]] = None,
        timeout: float = 45.0,
    ) -> Optional[Dict[str, Any]]:
        conn = self.get_online_agent(session_id)
        if not conn:
            return None

        req_id = f"rpc_{uuid.uuid4().hex[:12]}"
        loop = asyncio.get_running_loop()
        fut: asyncio.Future = loop.create_future()
        self._pending[req_id] = fut

        msg = {
            "type": "rpc_request",
            "request_id": req_id,
            "action": action,
            "payload": payload or {},
        }
        try:
            await conn.websocket.send_json(msg)
            resp = await asyncio.wait_for(fut, timeout=timeout)
        except asyncio.TimeoutError as exc:
            self._pending.pop(req_id, None)
            raise RuntimeError(f"Windows Excel Agent timed out waiting on action '{action}'.") from exc
        except Exception:
            self._pending.pop(req_id, None)
            await self.unregister(conn.agent_id)
            raise

        if not isinstance(resp, dict):
            raise RuntimeError(f"Malformed response from Windows Excel Agent for '{action}'.")
        if not resp.get("ok", True):
            err_code = int(resp.get("status_code", 400))
            err_msg = str(resp.get("error") or "Agent command failed")
            if err_code == 404:
                raise FileNotFoundError(err_msg)
            if err_code in (403, 423):
                raise PermissionError(err_msg)
            raise RuntimeError(err_msg)
        return resp.get("result")


agent_relay = AgentRelayManager()
