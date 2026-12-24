"""
Typed Pydantic schemas for coordinate-aware engineering drawing & railway signalling extraction.
Used to exchange strongly-typed structured payloads between:
  DocumentClassification -> PDFAnalysis -> SpatialOCRExtraction ->
  EngineeringDrawingAgent -> DataValidation -> RAG & 10-Sheet ExcelGeneration.
"""

from __future__ import annotations

from typing import Any, Dict, List, Optional
from pydantic import BaseModel, Field


MANUAL_VERIFICATION_FLAG = "UNREADABLE – MANUAL VERIFICATION REQUIRED"
NOT_FOUND_VALUE = "NOT FOUND"


class SpatialBBox(BaseModel):
    page: int = 1
    x: float = 0.0
    y: float = 0.0
    width: float = 0.0
    height: float = 0.0
    confidence: float = 0.0
    source: str = "digital_text"  # digital_text | tiled_ocr | vector_table | vector_geometry


class EngineeringDocumentOverview(BaseModel):
    project_name: str = NOT_FOUND_VALUE
    railway_zone: str = NOT_FOUND_VALUE
    division: str = NOT_FOUND_VALUE
    railway_station_name: str = NOT_FOUND_VALUE
    station_code: str = NOT_FOUND_VALUE
    drawing_title: str = NOT_FOUND_VALUE
    drawing_number: str = NOT_FOUND_VALUE
    revision_number: str = NOT_FOUND_VALUE
    approval_status: str = NOT_FOUND_VALUE
    date: str = NOT_FOUND_VALUE
    department: str = NOT_FOUND_VALUE
    location_info: str = NOT_FOUND_VALUE
    page_dimensions: str = NOT_FOUND_VALUE
    page_count: int = 1
    overall_confidence: float = 0.0
    verification_status: str = "REVIEW_REQUIRED"


class EngineeringSignalRecord(BaseModel):
    signal_id: str
    signal_category: str = NOT_FOUND_VALUE
    signal_direction: str = NOT_FOUND_VALUE
    associated_line: str = NOT_FOUND_VALUE
    associated_chainage: str = NOT_FOUND_VALUE
    position_bbox: Optional[SpatialBBox] = None
    associated_annotations: str = NOT_FOUND_VALUE
    page_number: int = 1
    confidence: float = 0.0
    verification_status: str = "valid"


class EngineeringTrackRecord(BaseModel):
    track_id: str
    direction: str = NOT_FOUND_VALUE  # UP | DN | LOOP | COMMON | NOT FOUND
    track_layout: str = NOT_FOUND_VALUE
    track_relationships: str = NOT_FOUND_VALUE
    measurements: str = NOT_FOUND_VALUE
    route_references: str = NOT_FOUND_VALUE
    page_number: int = 1
    position_bbox: Optional[SpatialBBox] = None
    confidence: float = 0.0
    verification_status: str = "valid"


class EngineeringLevelCrossingRecord(BaseModel):
    lc_number: str
    classification: str = NOT_FOUND_VALUE
    manning_status: str = NOT_FOUND_VALUE
    chainage: str = NOT_FOUND_VALUE
    km_reference: str = NOT_FOUND_VALUE
    ohe_mast_ref: str = NOT_FOUND_VALUE
    tvu_details: str = NOT_FOUND_VALUE
    associated_annotations: str = NOT_FOUND_VALUE
    page_number: int = 1
    position_bbox: Optional[SpatialBBox] = None
    confidence: float = 0.0
    verification_status: str = "valid"


class SignalAspectChartEntry(BaseModel):
    chart_name: str
    direction: str = NOT_FOUND_VALUE  # UP | DN
    line_no: str = NOT_FOUND_VALUE
    signal_columns: Dict[str, str] = Field(default_factory=dict)
    raw_row_text: str = ""
    page_number: int = 1
    position_bbox: Optional[SpatialBBox] = None
    confidence: float = 0.0
    verification_status: str = "valid"


class EngineeringRouteRecord(BaseModel):
    route_id: str
    source_signal: str = NOT_FOUND_VALUE
    exit_signal: str = NOT_FOUND_VALUE
    destination_or_overlap: str = NOT_FOUND_VALUE
    points_and_conditions: str = NOT_FOUND_VALUE
    track_circuits: str = NOT_FOUND_VALUE
    overlap: str = NOT_FOUND_VALUE
    related_chart_ref: str = NOT_FOUND_VALUE
    section_mapping: str = NOT_FOUND_VALUE
    page_number: int = 1
    position_bbox: Optional[SpatialBBox] = None
    confidence: float = 0.0
    verification_status: str = "valid"


class EngineeringMeasurementRecord(BaseModel):
    measurement_type: str  # Chainage | Gradient | Ramp | Distance | Platform Dimension | Clear Standing Length
    raw_value: str
    numeric_value: str = NOT_FOUND_VALUE
    unit: str = NOT_FOUND_VALUE
    context_label: str = NOT_FOUND_VALUE
    page_number: int = 1
    position_bbox: Optional[SpatialBBox] = None
    confidence: float = 0.0
    verification_status: str = "valid"


class EngineeringApprovalRecord(BaseModel):
    designation: str = NOT_FOUND_VALUE
    name: str
    digital_signature_text: str = NOT_FOUND_VALUE
    signature_date: str = NOT_FOUND_VALUE
    approval_annotation: str = NOT_FOUND_VALUE
    page_number: int = 1
    position_bbox: Optional[SpatialBBox] = None
    confidence: float = 0.0
    verification_status: str = "valid"


class EngineeringAnnotationRecord(BaseModel):
    annotation_type: str  # Operating Note | LC Instruction | Hindi Technical Label | Legend | Spatial Block
    original_text: str
    normalized_text: str = NOT_FOUND_VALUE
    language: str = "en"
    page_number: int = 1
    position_bbox: Optional[SpatialBBox] = None
    confidence: float = 0.0
    verification_status: str = "valid"


class EngineeringVerificationItem(BaseModel):
    section: str
    item_key: str
    status: str  # VERIFIED | REVIEW_REQUIRED | UNREADABLE
    confidence: float = 0.0
    evidence_source: str = "digital_text"
    page_number: int = 1
    bbox_summary: str = NOT_FOUND_VALUE
    reason: str = ""


class EngineeringDrawingReport(BaseModel):
    document_type: str = "railway_signalling"
    overview: EngineeringDocumentOverview = Field(default_factory=EngineeringDocumentOverview)
    signals: List[EngineeringSignalRecord] = Field(default_factory=list)
    tracks: List[EngineeringTrackRecord] = Field(default_factory=list)
    level_crossings: List[EngineeringLevelCrossingRecord] = Field(default_factory=list)
    aspect_charts: List[SignalAspectChartEntry] = Field(default_factory=list)
    routes: List[EngineeringRouteRecord] = Field(default_factory=list)
    measurements: List[EngineeringMeasurementRecord] = Field(default_factory=list)
    approvals: List[EngineeringApprovalRecord] = Field(default_factory=list)
    annotations: List[EngineeringAnnotationRecord] = Field(default_factory=list)
    verification_items: List[EngineeringVerificationItem] = Field(default_factory=list)
    geometry_summary: Dict[str, Any] = Field(default_factory=dict)
    overall_confidence: float = 0.0
    manual_verification_required_count: int = 0
