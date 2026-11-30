"""
Multimodal Vision AI Service (Gemini & OpenAI Vision).
Focuses strictly on extracting structured tables, technical signals, symbols,
measurements, and relationships from complex documents, scanned pages, photographs,
and engineering/signalling diagrams. Reports NOT_CONFIGURED cleanly when no API key is set.
"""

import base64
import json
import os
import logging
from pathlib import Path
from typing import Dict, Any, Optional

from PIL import Image

try:
    from google import genai
    HAS_GOOGLE_GENAI = True
except Exception:
    genai = None
    HAS_GOOGLE_GENAI = False

try:
    import openai
    HAS_OPENAI = True
except Exception:
    openai = None
    HAS_OPENAI = False

logger = logging.getLogger(__name__)


class VisionService:
    """Configurable Multimodal Vision AI service for document understanding & signal extraction."""

    def __init__(
        self,
        gemini_api_key: Optional[str] = None,
        openai_api_key: Optional[str] = None,
        preferred_provider: str = "auto",
    ):
        self.gemini_key = ""
        self.openai_key = ""
        self.preferred_provider = preferred_provider
        self._gemini_client = None
        self._openai_client = None
        self.last_error: Optional[str] = None
        self.configure(gemini_api_key=gemini_api_key, openai_api_key=openai_api_key, preferred_provider=preferred_provider)

    def configure(
        self,
        gemini_api_key: Optional[str] = None,
        openai_api_key: Optional[str] = None,
        preferred_provider: str = "auto",
    ):
        self.gemini_key = (gemini_api_key if gemini_api_key is not None else os.getenv("GEMINI_API_KEY", "")).strip()
        self.openai_key = (openai_api_key if openai_api_key is not None else os.getenv("OPENAI_API_KEY", "")).strip()
        if self.openai_key in ("your-key-here",):
            self.openai_key = ""
        self.preferred_provider = preferred_provider or "auto"
        self.last_error = None

        self._gemini_client = None
        if self.gemini_key and HAS_GOOGLE_GENAI:
            try:
                self._gemini_client = genai.Client(api_key=self.gemini_key)
            except Exception as e:
                self.last_error = f"Gemini init error: {e}"
                logger.warning(self.last_error)

        self._openai_client = None
        if self.openai_key and HAS_OPENAI:
            try:
                self._openai_client = openai.OpenAI(api_key=self.openai_key)
            except Exception as e:
                self.last_error = f"OpenAI init error: {e}"
                logger.warning(self.last_error)

    def is_configured(self) -> bool:
        return bool(self._gemini_client or self._openai_client)

    def get_health(self) -> Dict[str, Any]:
        """Returns genuine Vision AI provider readiness."""
        if self._gemini_client and self.preferred_provider in ("auto", "gemini"):
            return {
                "status": "CONNECTED",
                "provider": "Google Gemini Vision (google-genai)",
                "gemini_configured": True,
                "openai_configured": bool(self._openai_client),
                "last_error": self.last_error,
            }
        if self._openai_client and self.preferred_provider in ("auto", "openai"):
            return {
                "status": "CONNECTED",
                "provider": "OpenAI Vision (gpt-4o-mini)",
                "gemini_configured": bool(self._gemini_client),
                "openai_configured": True,
                "last_error": self.last_error,
            }
        if self.last_error:
            return {
                "status": "ERROR",
                "provider": "Local OpenCV + RapidOCR (Fallback)",
                "gemini_configured": bool(self.gemini_key),
                "openai_configured": bool(self.openai_key),
                "last_error": self.last_error,
            }
        return {
            "status": "NOT_CONFIGURED",
            "provider": "Local OpenCV + RapidOCR (No Vision API key set)",
            "gemini_configured": False,
            "openai_configured": False,
            "last_error": None,
        }

    async def analyze_page_or_diagram(
        self,
        image_path: Path,
        ocr_context: str = "",
        page_number: int = 1,
    ) -> Dict[str, Any]:
        """
        Extracts tables, technical signals, symbols, components, connections, and measurements
        from an uploaded image or rendered PDF page using configured Vision AI.
        Never fabricates data when Vision AI is not configured.
        """
        if not image_path.exists():
            return {"provider": "local_cv_ocr", "raw_vision_output": None, "structured": None}

        if not self.is_configured():
            return {
                "provider": "local_cv_ocr",
                "description": None,
                "confidence": 0.0,
                "raw_vision_output": None,
                "structured": None,
            }

        prompt = (
            f"You are analyzing page {page_number} of an uploaded PDF or image to populate a structured Microsoft Excel workbook.\n"
            "Inspect ONLY what is actually visible in the image (and cross-check OCR hint if helpful). "
            "NEVER invent missing rows, signal names, numbers, or connections. Mark illegible or uncertain values.\n"
            "Return STRICT valid JSON with these keys:\n"
            "- \"diagram_type\": string (e.g. \"technical_diagram\", \"table_document\", \"signalling_schematic\", \"circuit_diagram\", \"mixed_layout\")\n"
            "- \"summary\": concise description of visible tables, signals, or schematics\n"
            "- \"tables\": list of {\"title\": str, \"headers\": [str], \"rows\": [[str]]}\n"
            "- \"signals\": list of {\"signal_id\": str, \"signal_type\": str, \"location\": str, \"indication\": str, \"value\": str, \"unit\": str, \"confidence\": float}\n"
            "- \"components\": list of {\"id\": str, \"label\": str, \"type\": str}\n"
            "- \"connections\": list of {\"from\": str, \"to\": str, \"label\": str}\n"
            "- \"measurements\": list of {\"parameter\": str, \"value\": str, \"unit\": str}\n"
            "- \"uncertain_fields\": list of strings describing anything hard to read\n"
            "- \"confidence\": float between 0 and 1\n"
        )
        if ocr_context.strip():
            prompt += f"\nOCR Text Reference (verify visually):\n{ocr_context[:2000]}"

        if self._gemini_client and self.preferred_provider in ("auto", "gemini"):
            try:
                pil_img = Image.open(str(image_path))
                response = self._gemini_client.models.generate_content(
                    model="gemini-2.0-flash",
                    contents=[prompt, pil_img],
                )
                txt = (response.text or "").strip()
                if txt:
                    parsed = self._try_parse_json(txt)
                    return {
                        "provider": "gemini_vision",
                        "description": parsed.get("summary", txt) if parsed else txt,
                        "confidence": float(parsed.get("confidence", 0.93)) if parsed else 0.88,
                        "raw_vision_output": txt,
                        "structured": parsed,
                    }
            except Exception as e:
                self.last_error = f"Gemini Vision call failed: {e}"
                logger.warning(self.last_error)

        if self._openai_client and self.preferred_provider in ("auto", "openai"):
            try:
                b64 = base64.b64encode(image_path.read_bytes()).decode("utf-8")
                ext = image_path.suffix.lower().lstrip(".") or "png"
                if ext == "jpg":
                    ext = "jpeg"
                resp = self._openai_client.chat.completions.create(
                    model="gpt-4o-mini",
                    messages=[
                        {
                            "role": "user",
                            "content": [
                                {"type": "text", "text": prompt},
                                {"type": "image_url", "image_url": {"url": f"data:image/{ext};base64,{b64}"}},
                            ],
                        }
                    ],
                    max_tokens=1800,
                )
                txt = (resp.choices[0].message.content or "").strip()
                if txt:
                    parsed = self._try_parse_json(txt)
                    return {
                        "provider": "openai_vision",
                        "description": parsed.get("summary", txt) if parsed else txt,
                        "confidence": float(parsed.get("confidence", 0.92)) if parsed else 0.88,
                        "raw_vision_output": txt,
                        "structured": parsed,
                    }
            except Exception as e:
                self.last_error = f"OpenAI Vision call failed: {e}"
                logger.warning(self.last_error)

        return {
            "provider": "local_cv_ocr",
            "description": None,
            "confidence": 0.0,
            "raw_vision_output": None,
            "structured": None,
        }

    # Backward-compatible alias
    async def analyze_diagram_multimodal(self, image_path: Path, domain_hint: str = "general") -> Dict[str, Any]:
        return await self.analyze_page_or_diagram(image_path=image_path)

    @staticmethod
    def _try_parse_json(raw: str) -> Optional[Dict[str, Any]]:
        cleaned = raw.strip()
        if cleaned.startswith("```"):
            lines = cleaned.splitlines()
            if lines and lines[0].startswith("```"):
                lines = lines[1:]
            if lines and lines[-1].startswith("```"):
                lines = lines[:-1]
            cleaned = "\n".join(lines).strip()
        try:
            data = json.loads(cleaned)
            return data if isinstance(data, dict) else None
        except Exception:
            return None
