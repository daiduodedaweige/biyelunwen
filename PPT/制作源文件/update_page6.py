"""Update page 6 only, preserving every other slide and PDF page."""
from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED
import json
import shutil
import tempfile

import fitz
from pptx import Presentation

import build_defense as layout


class PageEditor(layout.Deck):
    def pdf_text(self, text, x, y, w, h, size, font, color, align, leading=1.25):
        for n, line in enumerate(text.split('\n')):
            length = layout.FONTS[font].text_length(line, fontsize=size)
            xx = x * 72
            if align == 'center':
                xx += (w * 72 - length) / 2
            if align == 'right':
                xx += w * 72 - length
            self.page.insert_text(
                (xx, y * 72 + size * .91 + n * size * leading), line,
                fontsize=size, fontname='page6_' + font,
                color=layout.rgb(color), overlay=True)


def main():
    root = Path(__file__).resolve().parents[1]
    ppt_path = next(root.glob('*.pptx'))
    pdf_path = next(root.glob('*.pdf'))
    manifest_path = root / '制作源文件/slide_manifest.json'
    manifest = json.loads(manifest_path.read_text())
    work = Path(tempfile.mkdtemp(prefix='thesis-page6-binding-'))
    shutil.copy2(ppt_path, work / 'before.pptx')
    shutil.copy2(pdf_path, work / 'before.pdf')
    editor = object.__new__(PageEditor)
    editor.ppt = Presentation(ppt_path)
    editor.pdf = fitz.open(pdf_path)
    editor.slide = editor.ppt.slides[5]
    editor.page = editor.pdf[5]
    editor.meta = manifest[:6]
    editor.record = manifest[5]
    editor.record['visible_text'] = []
    editor.overflows = []
    for shape in list(editor.slide.shapes):
        x, y = shape.left / 914400, shape.top / 914400
        in_body = 1 <= x < 14.3 and 3.3 <= y < 12.9
        in_figure = 14.3 <= x < 25.6 and 2.3 <= y < 13.1
        if shape.shape_type != 13 and (in_body or in_figure):
            shape._element.getparent().remove(shape._element)
    for box in ((1.05, 3.35, 14.2, 12.85), (14.3, 2.35, 25.6, 13.15)):
        editor.page.add_redact_annot(fitz.Rect(*(v * 72 for v in box)), fill=(1, 1, 1))
    editor.page.apply_redactions(images=0, graphics=2)
    for role, path in layout.FONT_FILES.items():
        editor.page.insert_font(fontname='page6_' + role, fontfile=path)
    layout.page6_content(editor)
    if editor.overflows:
        raise ValueError(editor.overflows)
    editor.record['visible_text'] = []
    for shape in editor.slide.shapes:
        if shape.has_text_frame and shape.text.strip() and shape.name != '页码':
            editor.record['visible_text'].append(shape.text)
        if shape.has_table:
            editor.record['visible_text'].extend(
                ' | '.join(c.text for c in row.cells) for row in shape.table.rows)
    editor.record['diagram_style'] = '圆角浅色方法对比卡片、正交分支线；图 2 与下方可编辑示例表各有独立标题'
    editor.record['talking_points'] = editor.record['talking_points'].split(' 图 2 使用')[0] + (
        ' 图 2 使用两条路径比较名称匹配与规格加驱动链，不包含示例表。'
        '下方示例表使用自行构造的事务编号流水信号，非所引论文的实验结果；'
        '目标为 1 号通道三周期前的事务编号，txn_id_d3[1] 与目标匹配。')
    editor.finish_slide()
    editor.ppt.save(work / 'generated.pptx')
    replaced = {'ppt/slides/slide6.xml', 'ppt/notesSlides/notesSlide6.xml'}
    with ZipFile(ppt_path) as current, ZipFile(work / 'generated.pptx') as new, \
            ZipFile(work / 'final.pptx', 'w', ZIP_DEFLATED) as output:
        for item in current.infolist():
            output.writestr(item, new.read(item.filename) if item.filename in replaced
                            else current.read(item.filename))
    editor.pdf.save(work / 'final.pdf', garbage=4, deflate=True)
    editor.pdf.close()
    shutil.copy2(work / 'final.pptx', ppt_path)
    shutil.copy2(work / 'final.pdf', pdf_path)
    manifest_path.write_text(json.dumps(manifest, ensure_ascii=False, indent=2))
    print(json.dumps({'changed_slides': [6], 'backup': str(work)}, ensure_ascii=False))


if __name__ == '__main__':
    main()
