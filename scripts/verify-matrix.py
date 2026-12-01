"""Check editable matrix exports. Usage: python scripts/verify-matrix.py matriks.docx"""
import sys
from zipfile import ZipFile
from xml.etree import ElementTree as ET
W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
NS = {"w": W}
def text(node):
    return "".join(t.text or "" for t in node.findall(".//w:t", NS))
with ZipFile(sys.argv[1]) as archive:
    doc = ET.fromstring(archive.read("word/document.xml"))
    table = doc.find("w:body/w:tbl", NS)
    assert table is not None
    rows = table.findall("w:tr", NS)
    assert text(rows[0]) == "NoMateriRancangan AwalHasil PenyempurnaanKeterangan"
    assert rows[0].find("w:trPr/w:tblHeader", NS) is not None
    for row in rows:
        cells = row.findall("w:tc", NS)
        assert len(cells) == 5
        assert all(cell.find("w:tcPr/w:tcBorders", NS) is not None for cell in cells)
    # A fresh export contains independent copies of the same source text.
    for row in rows[1:]:
        cells = row.findall("w:tc", NS)
        assert text(cells[2]) == text(cells[3])
        assert not text(cells[4]).strip()
    size = doc.find("w:body/w:sectPr/w:pgSz", NS)
    assert size.get("{"+W+"}orient") == "landscape"
    assert size.get("{"+W+"}w") == "18720"
    assert size.get("{"+W+"}h") == "12240"
    assert not doc.findall(".//w:lock", NS)
    assert not doc.findall(".//w:trHeight", NS)
    settings = ET.fromstring(archive.read("word/settings.xml")) if "word/settings.xml" in archive.namelist() else None
    if settings is not None:
        assert not settings.findall(".//w:documentProtection", NS)
        assert not settings.findall(".//w:writeProtection", NS)
print("PASS: five editable columns, independent identical wording, empty notes, repeated header, visible cell borders, landscape and no inherited editing restriction;",len(rows)-1,"data rows.")
