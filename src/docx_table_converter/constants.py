"""Namespaces and conventional OPC part names for DOCX files."""

DOCUMENT_PART = "word/document.xml"
NUMBERING_PART = "word/numbering.xml"
CONTENT_TYPES_PART = "[Content_Types].xml"

NS = {
    "w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
    "wp": "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "v": "urn:schemas-microsoft-com:vml",
}


def w_tag(name: str) -> str:
    return f"{{{NS['w']}}}{name}"