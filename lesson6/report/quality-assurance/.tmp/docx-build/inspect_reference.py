from __future__ import annotations

import json
from pathlib import Path

from docx import Document


path = Path(r"C:\Users\wrz\Desktop\AI人工智能应用\4. Dimension-reduction\student-package\pbl-high-dimension-reduction-student-worksheet.docx")
doc = Document(path)

styles = {}
for style in doc.styles:
    if style.type != 1:
        continue
    font = style.font
    styles[style.name] = {
        "font": font.name,
        "size_pt": font.size.pt if font.size else None,
        "bold": font.bold,
        "italic": font.italic,
        "color": str(font.color.rgb) if font.color and font.color.rgb else None,
    }

paragraphs = []
for index, p in enumerate(doc.paragraphs):
    if p.text.strip():
        paragraphs.append({
            "index": index,
            "style": p.style.name,
            "text": p.text[:160],
            "alignment": str(p.alignment),
            "space_before": p.paragraph_format.space_before.pt if p.paragraph_format.space_before else None,
            "space_after": p.paragraph_format.space_after.pt if p.paragraph_format.space_after else None,
        })

tables = []
for index, table in enumerate(doc.tables):
    rows = []
    for row in table.rows[:3]:
        rows.append([cell.text[:80] for cell in row.cells])
    tables.append({"index": index, "rows": len(table.rows), "cols": len(table.columns), "sample": rows})

section = doc.sections[0]
print(json.dumps({
    "paragraph_count": len(doc.paragraphs),
    "nonempty_paragraphs": paragraphs[:60],
    "table_count": len(doc.tables),
    "tables": tables,
    "styles": {key: styles.get(key) for key in ["Normal", "Title", "Subtitle", "Heading 1", "Heading 2", "Heading 3"]},
    "header": [p.text for p in section.header.paragraphs if p.text.strip()],
    "footer": [p.text for p in section.footer.paragraphs if p.text.strip()],
}, ensure_ascii=False, indent=2))
