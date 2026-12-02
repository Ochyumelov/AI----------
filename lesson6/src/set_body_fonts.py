from docx import Document
from docx.oxml.ns import qn


SOURCE = "multiple-test-student-worksheet-revised.docx"
OUTPUT = "multiple-test-student-worksheet-revised-fonts.docx"

# Verified body-text paragraphs. Titles, headings, table/figure captions, and notes are excluded.
BODY_PARAGRAPH_INDEXES = {
    5, 9, 10, 14, 15, 20, 21, 23, 29, 30, 34, 37, 38, 41, 42, 43, 44,
}


def apply_bilingual_font(run):
    run.font.name = "Times New Roman"
    rpr = run._element.get_or_add_rPr()
    rfonts = rpr.rFonts
    if rfonts is None:
        from docx.oxml import OxmlElement
        rfonts = OxmlElement("w:rFonts")
        rpr.append(rfonts)
    rfonts.set(qn("w:ascii"), "Times New Roman")
    rfonts.set(qn("w:hAnsi"), "Times New Roman")
    rfonts.set(qn("w:cs"), "Times New Roman")
    rfonts.set(qn("w:eastAsia"), "宋体")


doc = Document(SOURCE)
changed_runs = 0

for index in BODY_PARAGRAPH_INDEXES:
    paragraph = doc.paragraphs[index]
    if paragraph.style.name != "Normal":
        raise ValueError(f"Paragraph {index} is not ordinary body text: {paragraph.style.name}")
    for run in paragraph.runs:
        if run.text:
            apply_bilingual_font(run)
            changed_runs += 1

doc.save(OUTPUT)
print(f"Updated {len(BODY_PARAGRAPH_INDEXES)} body paragraphs and {changed_runs} text runs.")
