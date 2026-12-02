import hashlib
import zipfile

from docx import Document


SOURCE = "5-多重检验.docx"
OUTPUT = "5-多重检验-图表扩展.docx"
BODY_TEXT = {
    "本工作单整理自",
    "在全零效应情境中",
    "相较之下",
    "含100个真实信号后",
    "当信号减弱至",
    "训练集的原始 p 值分布",
    "与第2部分的模拟一致",
    "图1C进一步说明",
    "表4将完整的7,129项",
    "这一比较不否定表4中探针的排序价值",
    "为避免将发现集中的排序优势",
    "留出集验证为候选提供了",
    "“7/10通过”",
    "从结果看，未校正 p 值",
    "综合第2部分的模拟",
    "报告时应明确检验家族",
    "因此，完整报告",
}


def image_hashes(path):
    with zipfile.ZipFile(path) as archive:
        return {
            hashlib.sha256(archive.read(name)).hexdigest()
            for name in archive.namelist()
            if name.startswith("word/media/")
        }


source = Document(SOURCE)
output = Document(OUTPUT)
print("source tables/images:", len(source.tables), len(source.inline_shapes))
print("output tables/images:", len(output.tables), len(output.inline_shapes))
print("original inline image preserved:", bool(image_hashes(SOURCE) & image_hashes(OUTPUT)))

for i, paragraph in enumerate(output.paragraphs):
    if paragraph._p.xpath(".//a:blip") or paragraph.text.startswith(("图 2 ", "图 3 ", "图 4 ")):
        kind = "image" if paragraph._p.xpath(".//a:blip") else "caption"
        print(i, kind, paragraph.text[:130])

body_ok = True
for paragraph in output.paragraphs:
    if any(paragraph.text.startswith(prefix) for prefix in BODY_TEXT):
        body_ok = body_ok and paragraph.paragraph_format.line_spacing == 1.3
        body_ok = body_ok and paragraph.paragraph_format.first_line_indent.pt == 24
print("existing body paragraph format preserved:", body_ok)
