from dataclasses import dataclass, field
from enum import Enum
from pathlib import Path
from typing import Dict, List, Optional


class Severity(str, Enum):
    INFO = "info"
    WARNING = "warning"
    ERROR = "error"


class DocumentType(str, Enum):
    NOTICE = "通知"
    REQUEST = "请示"
    REPORT = "报告"
    LETTER = "函"
    MINUTES = "纪要"
    GENERIC = "通用材料"


class ParagraphRole(str, Enum):
    TITLE = "title"
    SUBTITLE = "subtitle"
    RECIPIENT = "recipient"
    BODY = "body"
    HEADING_1 = "heading_1"
    HEADING_2 = "heading_2"
    HEADING_3 = "heading_3"
    HEADING_4 = "heading_4"
    ATTACHMENT = "attachment"
    SIGNATURE = "signature"
    DATE = "date"
    OTHER = "other"


@dataclass
class Finding:
    severity: Severity
    code: str
    message: str
    paragraph_index: Optional[int] = None
    excerpt: str = ""
    old_value: str = ""
    new_value: str = ""
    applied: bool = False
    confidence: Optional[float] = None

    def to_dict(self):
        return {
            "severity": self.severity.value,
            "code": self.code,
            "message": self.message,
            "paragraph_index": self.paragraph_index,
            "excerpt": self.excerpt,
            "old_value": self.old_value,
            "new_value": self.new_value,
            "applied": self.applied,
            "confidence": self.confidence,
        }


@dataclass
class ParagraphAnalysis:
    paragraph_index: int
    role: ParagraphRole
    confidence: float
    text: str
    protected: bool = False
    reasons: List[str] = field(default_factory=list)


@dataclass
class DocumentAnalysis:
    source_path: Path
    document_type: DocumentType
    document_type_confidence: float
    paragraphs: List[ParagraphAnalysis] = field(default_factory=list)
    protected_features: List[str] = field(default_factory=list)
    findings: List[Finding] = field(default_factory=list)

    def paragraph_map(self):
        return {item.paragraph_index: item for item in self.paragraphs}


@dataclass
class ProcessingResult:
    success: bool
    source_path: Path
    source_sha256: str
    output_path: Optional[Path] = None
    report_path: Optional[Path] = None
    document_type: DocumentType = DocumentType.GENERIC
    document_type_confidence: float = 0.0
    findings: List[Finding] = field(default_factory=list)
    error_code: str = ""
    error_message: str = ""

    @property
    def changed_count(self):
        return sum(1 for finding in self.findings if finding.applied)

    @property
    def warning_count(self):
        return sum(1 for finding in self.findings if finding.severity == Severity.WARNING)


@dataclass
class SecurityInspection:
    source_path: Path
    source_sha256: str
    size_bytes: int
    expanded_bytes: int
    entry_count: int
    has_revisions: bool = False
    has_comments: bool = False
    has_external_relationships: bool = False
    has_embedded_objects: bool = False
    has_anchored_drawings: bool = False
    feature_counts: Dict[str, int] = field(default_factory=dict)
