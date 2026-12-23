"""
Typed Pydantic v2 schemas for Real-Time Railway Track Graph Extraction, Visualization,
11-Category Structured Tables, Cross-Document Comparison, and 10-Sheet Excel Export.

SAFETY CONTRACT:
Engineering analysis & visualization tool ONLY. Must never be used to authorize train movements,
set signalling routes, control interlocking hardware, or replace approved railway engineering verification.
"""

from __future__ import annotations

from typing import Any, Dict, List, Optional
from pydantic import BaseModel, Field


NEEDS_VERIFICATION = "NEEDS VERIFICATION"
SAFETY_DISCLAIMER = (
    "Engineering drawing analysis & visualization only — must NOT independently determine train "
    "movements, authorize routes, control railway signalling equipment, or replace human engineering verification."
)


class RailwayGraphNode(BaseModel):
    id: str
    component_type: str  # station | track_junction | turnout | signal | point | track_circuit | chainage | curve | platform | level_crossing | block_section
    label: str
    normalized_value: str
    page: int = 1
    x: float = 0.0
    y: float = 0.0
    width: float = 0.0
    height: float = 0.0
    x_pct: float = 0.0
    y_pct: float = 0.0
    direction: str = "COMMON"  # UP | DN | COMMON
    track_ref: str = ""
    chainage: str = ""
    confidence: float = 0.0
    source_ref: str = ""
    verification_status: str = "VERIFIED"  # VERIFIED | NEEDS VERIFICATION
    attributes: Dict[str, Any] = Field(default_factory=dict)


class RailwayGraphEdge(BaseModel):
    id: str
    source: str
    target: str
    edge_type: str  # main_track | loop_line | turnout_branch | crossover | route_link | non_connected_crossing | uncertain_connection
    label: str = ""
    direction: str = "COMMON"
    line_color: str = "black"  # red | black | green | dashed
    track_ref: str = ""
    chainage: str = ""
    crossing_only: bool = False
    uncertain: bool = False
    confidence: float = 0.0
    source_ref: str = ""
    verification_status: str = "VERIFIED"


class RailwayCategorizedRow(BaseModel):
    document_id: int
    page_number: int = 1
    component_id: str
    original_text: str
    normalized_value: str
    confidence: float = 0.0
    verification_status: str = "VERIFIED"
    extra: Dict[str, Any] = Field(default_factory=dict)


class RailwayGraphExtractionResult(BaseModel):
    document_id: int
    filename: str
    drawing_category: str = "railway_signalling"
    drawing_title: str = ""
    drawing_number: str = ""
    station_name: str = ""
    station_code: str = ""
    page_count: int = 1
    page_width_pt: float = 0.0
    page_height_pt: float = 0.0
    safety_notice: str = SAFETY_DISCLAIMER
    nodes: List[RailwayGraphNode] = Field(default_factory=list)
    edges: List[RailwayGraphEdge] = Field(default_factory=list)
    categorized_tables: Dict[str, List[Dict[str, Any]]] = Field(default_factory=dict)
    aspect_charts: List[Dict[str, Any]] = Field(default_factory=list)
    validation_summary: Dict[str, Any] = Field(default_factory=dict)
    overall_confidence: float = 0.0
    uncertain_count: int = 0
