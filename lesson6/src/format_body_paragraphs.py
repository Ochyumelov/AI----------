from docx import Document
from docx.shared import Pt


SOURCE = "multiple-test-student-worksheet-revised-fonts.docx"
OUTPUT = "multiple-test-student-worksheet-revised-formatted.docx"

# Verified narrative paragraphs only. Captions, notes, headings, and title matter are excluded.
BODY_PARAGRAPH_INDEXES = {
    5, 9, 10, 14, 15, 20, 21, 23, 29, 30, 34, 37, 38, 41, 42, 43, 44,
}

doc = Document(SOURCE)
minimum_space_after = Pt(6)

for index in BODY_PARAGRAPH_INDEXES:
    paragraph = doc.paragraphs[index]
    if paragraph.style.name != "Normal":
        raise ValueError(f"Paragraph {index} is not ordinary body text: {paragraph.style.name}")
    fmt = paragraph.paragraph_format
    fmt.line_spacing = 1.3
    fmt.first_line_indent = Pt(24)
    if fmt.space_after is None or fmt.space_after < minimum_space_after:
        fmt.space_after = minimum_space_after

doc.save(OUTPUT)
print(f"Formatted {len(BODY_PARAGRAPH_INDEXES)} body paragraphs.")
