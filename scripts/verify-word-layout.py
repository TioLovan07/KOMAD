"""Verify exported KOMAD DOCX layout, without printing document contents.
Usage: python scripts/verify-word-layout.py path/to/Draft.docx
"""
import sys
import re
from zipfile import ZipFile
from xml.etree import ElementTree as ET

W="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
ns={"w":W}
with ZipFile(sys.argv[1]) as archive:
    doc=ET.fromstring(archive.read("word/document.xml"))
    sections=doc.findall(".//w:sectPr",ns)
    assert sections, "No Word sections"
    for section in sections:
        margins=section.find("w:pgMar",ns)
        for side in ["top","left","right","bottom"]:
            assert abs(int(margins.get("{"+W+"}"+side))-1417)<=1, "Unexpected margin"
        size=section.find("w:pgSz",ns)
        assert abs(int(size.get("{"+W+"}w"))-12191)<=1
        assert abs(int(size.get("{"+W+"}h"))-18711)<=1
    assert "word/komad-first-page.xml" not in archive.namelist(), "Obsolete empty header is still present"
    spacer = next((p for p in doc.findall(".//w:body/w:p",ns)
                   if any(b.get("{"+W+"}name")=="komad_first_page_spacer" for b in p.findall("w:bookmarkStart",ns))),None)
    assert spacer is not None, "Missing first-page body spacer"
    spacing=spacer.find("w:pPr/w:spacing",ns)
    assert int(spacing.get("{"+W+"}line"))+int(spacing.get("{"+W+"}after","0"))==3118, "Unexpected first-page reserved height"
    assert spacing.get("{"+W+"}lineRule")=="exact"
    assert not "".join(t.text or "" for t in spacer.findall(".//w:t",ns)).strip(), "Spacer must not add document text"
    first_text=next(p for p in doc.findall(".//w:body//w:p",ns)
                    if p is not spacer and "".join(t.text or "" for t in p.findall(".//w:t",ns)).strip())
    assert first_text.find("w:pPr/w:spacing",ns).get("{"+W+"}before")=="0", "First text has additional spacing"
    paragraphs=doc.findall(".//w:body//w:p",ns)
    article_count=0
    explanation=False
    annex=False
    heading_group=False
    for index,p in enumerate(paragraphs):
        text="".join(t.text or "" for t in p.findall(".//w:t",ns)).strip()
        if text.upper() == 'PENJELASAN':
            explanation=True
        if re.fullmatch(r'LAMPIRAN(?:\s+(?:[IVXLCDM]+|\d+))?',text,re.I):
            annex=True
        if explanation:
            if re.fullmatch(r'Pasal\s+\d+[A-Za-z]?',text,re.I):
                assert p.find('w:pPr/w:jc',ns).get('{'+W+'}val') == 'left', 'Explanation article is not left aligned'
                assert p.find('w:pPr/w:ind',ns).get('{'+W+'}left') == '460', 'Explanation article inherited main-body indent'
            continue
        if not annex:
            if re.fullmatch(r'(?:BAB\s+(?:[IVXLCDM]+[A-Z]?|\d+)|Bagian\s+\S+|Paragraf\s+\d+[A-Za-z]?)',text,re.I):
                heading_group=True
            elif re.match(r'Pasal\s',text,re.I):
                heading_group=False
            if heading_group:
                ind=p.find('w:pPr/w:ind',ns)
                assert p.find('w:pPr/w:jc',ns).get('{'+W+'}val') == 'center', 'Structural title is not centred'
                assert ind is not None and ind.get('{'+W+'}left') == '2552', 'Structural title does not share the article text area'
                assert ind.get('{'+W+'}right','0') == '0' and ind.get('{'+W+'}firstLine','0') == '0'
        spacing=p.find('w:pPr/w:spacing',ns)
        if spacing is not None and spacing.get('{'+W+'}lineRule') == 'auto':
            assert spacing.get('{'+W+'}line') == '240', 'Main body must remain single-spaced'
        if re.fullmatch(r"Pasal\s+(?:\d+[A-Za-z]?|[IVXLCDM]+)",text,re.I):
            spacing=p.find("w:pPr/w:spacing",ns)
            assert spacing is not None and spacing.get("{"+W+"}after")=="0", "Article heading has extra after-space"
            assert spacing.get("{"+W+"}before")=="300", "Article heading lacks 15 pt before-space"
            if index+1<len(paragraphs):
                following=paragraphs[index+1].find("w:pPr/w:spacing",ns)
                assert following is not None and following.get("{"+W+"}before")=="0", "Article body doubles heading gap"
            article_count+=1
print("PASS: F4 portrait, 2.5 cm margins, first-page-only title space, single-spaced body; 15 pt before / 0 pt after on",article_count,"headings.")
