"""Convert Strict OOXML xlsx to Transitional so openpyxl can read it."""
import shutil
import zipfile
from pathlib import Path
import re

SRC = Path(r"C:\Users\bguu1\OneDrive\문서\22.진천산업단지\진천_기업연락처_통합마스터.xlsx")
DST = Path(r"C:\Users\bguu1\OneDrive\문서\22.진천산업단지\ir_pipeline_2026_05\통합마스터_transitional.xlsx")

NAMESPACE_MAP = {
    "http://purl.oclc.org/ooxml/spreadsheetml/main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "http://purl.oclc.org/ooxml/officeDocument/relationships": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "http://purl.oclc.org/ooxml/drawingml/main": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing": "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
    "http://purl.oclc.org/ooxml/package/2006/relationships": "http://schemas.openxmlformats.org/package/2006/relationships",
    "http://purl.oclc.org/ooxml/officeDocument/extendedProperties": "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties",
    "http://purl.oclc.org/ooxml/officeDocument/coreProperties": "http://schemas.openxmlformats.org/package/2006/metadata/core-properties",
    "http://purl.oclc.org/ooxml/officeDocument/sharedTypes": "http://schemas.openxmlformats.org/officeDocument/2006/sharedTypes",
    "http://purl.oclc.org/ooxml/officeDocument/customXmlSchemaReferences": "http://schemas.openxmlformats.org/officeDocument/2006/customXmlSchemaReferences",
}

def transform(content: bytes) -> bytes:
    try:
        text = content.decode("utf-8")
    except UnicodeDecodeError:
        return content
    for s, t in NAMESPACE_MAP.items():
        text = text.replace(s, t)
    # Remove conformance="strict"
    text = re.sub(r'\s*conformance="strict"', "", text)
    return text.encode("utf-8")

with zipfile.ZipFile(SRC, "r") as src_zip:
    with zipfile.ZipFile(DST, "w", zipfile.ZIP_DEFLATED) as dst_zip:
        for item in src_zip.infolist():
            data = src_zip.read(item.filename)
            if item.filename.endswith((".xml", ".rels")):
                data = transform(data)
            dst_zip.writestr(item, data)

print(f"Converted: {DST}")

# Test reading
from openpyxl import load_workbook
wb = load_workbook(DST, data_only=True)
print(f"Sheets ({len(wb.sheetnames)}):")
for s in wb.sheetnames:
    ws = wb[s]
    print(f"  '{s}' — {ws.max_row} x {ws.max_column}")
