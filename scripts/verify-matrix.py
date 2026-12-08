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
    assert text(rows[0]) in ["NoMateri"+label+"Hasil PenyempurnaanKeterangan" for label in ["Rancangan Awal", "Ranperda Awal", "Ranpergub Awal"]]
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
    opening = True
    number = 0
    for row in rows[1:]:
        cells = row.findall('w:tc', NS)
        value = text(cells[0]).strip()
        if not value:
            opening = False
        if opening:
            number += 1
            assert value == str(number)
        else:
            assert not value, 'Numbering must stop after the opening rows'
    size = doc.find("w:body/w:sectPr/w:pgSz", NS)
    assert size.get("{"+W+"}orient") == "landscape"
    assert size.get("{"+W+"}w") == "18720"
    assert size.get("{"+W+"}h") == "12240"
    assert not doc.findall(".//w:lock", NS)
    assert not doc.findall(".//w:trHeight", NS)
    assert not doc.findall('.//w:lastRenderedPageBreak', NS)
    assert all(br.get('{'+W+'}type') not in ['page', 'column'] for br in doc.findall('.//w:br', NS))
    assert all(size.get('{'+W+'}val') == '24' for size in doc.findall('.//w:rPr/w:sz', NS)), 'Matrix uses Bookman Old Style 12 pt'
    for i,row in enumerate(rows):
        lead=[b for b in row.findall('.//w:bookmarkStart',NS) if b.get('{'+W+'}name','').startswith('komad_lead_')]
        if lead:
            assert row.find('w:trPr/w:cantSplit',NS) is not None
            assert i+1<len(rows) and rows[i+1].find('w:trPr/w:cantSplit',NS) is None
            for j in [0,1,4]:
                assert rows[i+1].findall('w:tc',NS)[j].find('w:tcPr/w:vMerge',NS) is not None
    for row in rows:
        for cell in row.findall('w:tc',NS):
            borders=cell.find('w:tcPr/w:tcBorders',NS)
            assert all(borders.find('w:'+side,NS).get('{'+W+'}val')=='single' for side in ['top','bottom'])
    settings = ET.fromstring(archive.read("word/settings.xml")) if "word/settings.xml" in archive.namelist() else None
    if settings is not None:
        assert not settings.findall(".//w:documentProtection", NS)
        assert not settings.findall(".//w:writeProtection", NS)
logical=sum(1 for row in rows[1:] if row.findall('w:tc',NS)[0].find('w:tcPr/w:vMerge',NS) is None or row.findall('w:tc',NS)[0].find('w:tcPr/w:vMerge',NS).get('{'+W+'}val')=='restart')
print("PASS: five editable columns, opening-only numbering, independent wording, empty notes, repeated header, 12 pt font, protected article opening with flowing continuation, landscape and no editing restriction;",logical,"logical data rows.")
