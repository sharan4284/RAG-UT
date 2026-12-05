"""
Real-time WebSocket Connection Manager for Processing Pipeline & Global Event Streaming.
Broadcasts stage events with job_id, document_id, stage, status, message, and ISO timestamp.
"""

import json
import logging
from datetime import datetime
from typing import Dict, List, Any
from fastapi import WebSocket

logger = logging.getLogger(__name__)


class ConnectionManager:
    """Manages per-document and global WebSocket subscribers."""

    def __init__(self):
        self.active_connections: Dict[int, List[WebSocket]] = {}
        self.global_connections: List[WebSocket] = []

    async def connect(self, websocket: WebSocket, document_id: int):
        await websocket.accept()
        self.active_connections.setdefault(document_id, []).append(websocket)
        logger.info(f"WebSocket client connected for document #{document_id}")

    def disconnect(self, websocket: WebSocket, document_id: int):
        if document_id in self.active_connections:
            if websocket in self.active_connections[document_id]:
                self.active_connections[document_id].remove(websocket)
            if not self.active_connections[document_id]:
                del self.active_connections[document_id]

    async def connect_global(self, websocket: WebSocket):
        await websocket.accept()
        self.global_connections.append(websocket)

    def disconnect_global(self, websocket: WebSocket):
        if websocket in self.global_connections:
            self.global_connections.remove(websocket)

    async def broadcast_stage_event(
        self,
        document_id: int,
        stage: str,
        status: str,
        message: str = "",
        data: Dict[str, Any] = None,
    ):
        payload_data = data or {}
        payload = {
            "job_id": payload_data.get("job_id"),
            "document_id": document_id,
            "stage": stage,
            "status": status,
            "message": message,
            "timestamp": payload_data.get("timestamp") or datetime.now().isoformat(),
            "data": payload_data,
        }
        json_msg = json.dumps(payload)

        # Document-specific sockets
        if document_id in self.active_connections:
            stale = []
            for ws in self.active_connections[document_id]:
                try:
                    await ws.send_text(json_msg)
                except Exception:
                    stale.append(ws)
            for s in stale:
                self.disconnect(s, document_id)

        # Global monitor sockets
        if self.global_connections:
            stale_g = []
            for ws in self.global_connections:
                try:
                    await ws.send_text(json_msg)
                except Exception:
                    stale_g.append(ws)
            for s in stale_g:
                self.disconnect_global(s)


ws_manager = ConnectionManager()
