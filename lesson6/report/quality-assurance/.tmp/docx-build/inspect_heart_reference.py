from __future__ import annotations

import json
from pathlib import Path

from docx import Document


path = Path(r"C:\Users\wrz\Desktop\AI人工智能应用\5\心脏病证据与最大运动心率的关联 紧凑投稿版校样3.docx")
doc = Document(path)
section = doc.sections[0]

styles = {}
for style in doc.styles:
    if style.type != 1:
        continue
    f = style.font
    styles[style.name] = {
        "font": f.name,
        "size": f.size.pt if f.size else None,
        "bold": f.bold,
        "italic": f.italic,
        "color": str(f.color.rgb) if f.color and f.color.rgb else None,
    }

paragraphs = [{"i": i, "style": p.style.name, "text": p.text[:200], "align": str(p.alignment)}
              for i, p in enumerate(doc.paragraphs) if p.text.strip()]
tables = []
for i, table in enumerate(doc.tables):
    tables.append({"i": i, "rows": len(table.rows), "cols": len(table.columns),
                   "sample": [[c.text[:70] for c in row.cells] for row in table.rows[:4]]})
print(json.dumps({
    "paragraphs": paragraphs[:100],
    "tables": tables,
    "inline_shapes": len(doc.inline_shapes),
    "sections": len(doc.sections),
    "page_size_in": [section.page_width.inches, section.page_height.inches],
    "margins_in": [section.left_margin.inches, section.right_margin.inches, section.top_margin.inches, section.bottom_margin.inches],
    "header": [p.text for p in section.header.paragraphs if p.text.strip()],
    "footer": [p.text for p in section.footer.paragraphs if p.text.strip()],
    "styles": {k: styles.get(k) for k in ["Normal", "Title", "Subtitle", "Heading 1", "Heading 2", "Heading 3", "Caption"]}
}, ensure_ascii=False, indent=2))
