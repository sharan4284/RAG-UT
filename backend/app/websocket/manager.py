"""
Real-time WebSocket Connection Manager for Processing Pipeline Streaming.
Broadcasts stage events, telemetry logs, extraction counts, and Excel update notifications.
"""

import json
import logging
from typing import Dict, List, Any
from fastapi import WebSocket

logger = logging.getLogger(__name__)


class ConnectionManager:
    """
    Manages active WebSocket connections subscribed to document processing events.
    """

    def __init__(self):
        # document_id -> List[WebSocket]
        self.active_connections: Dict[int, List[WebSocket]] = {}

    async def connect(self, websocket: WebSocket, document_id: int):
        """Accepts and registers client WebSocket connection for a specific document."""
        await websocket.accept()
        self.active_connections.setdefault(document_id, []).append(websocket)
        logger.info(f"WebSocket client connected for document #{document_id}")

    def disconnect(self, websocket: WebSocket, document_id: int):
        """Removes a closed WebSocket connection."""
        if document_id in self.active_connections:
            if websocket in self.active_connections[document_id]:
                self.active_connections[document_id].remove(websocket)
            if not self.active_connections[document_id]:
                del self.active_connections[document_id]
        logger.info(f"WebSocket client disconnected for document #{document_id}")

    async def broadcast_stage_event(
        self,
        document_id: int,
        stage: str,
        status: str,  # started | running | completed | failed
        message: str = "",
        data: Dict[str, Any] = None
    ):
        """
        Sends real-time stage execution payload to all connected clients.
        """
        if document_id not in self.active_connections:
            return

        payload = {
            "document_id": document_id,
            "stage": stage,
            "status": status,
            "message": message,
            "data": data or {}
        }
        json_msg = json.dumps(payload)

        stale_sockets = []
        for ws in self.active_connections[document_id]:
            try:
                await ws.send_text(json_msg)
            except Exception as e:
                logger.debug(f"Failed to send WS message: {e}")
                stale_sockets.append(ws)

        for s in stale_sockets:
            self.disconnect(s, document_id)


# Global singleton instance
ws_manager = ConnectionManager()
