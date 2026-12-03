"""Update page 8 prose, concrete example and notes, preserving other pages."""
from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED
import json
import shutil
import tempfile

import fitz
from pptx import Presentation

import build_defense as layout
from update_page7 import PageEditor


def main():
    root = Path(__file__).resolve().parents[1]
    ppt_path = root / (layout.STEM + '.pptx')
    pdf_path = root / (layout.STEM + '.pdf')
    manifest_path = root / '制作源文件/slide_manifest.json'
    manifest = json.loads(manifest_path.read_text())
    work = Path(tempfile.mkdtemp(prefix='thesis-page8-text-update-'))
    for path in (ppt_path, pdf_path, manifest_path):
        shutil.copy2(path, work / path.name)

    editor = object.__new__(PageEditor)
    editor.ppt = Presentation(ppt_path)
    editor.pdf = fitz.open(pdf_path)
    editor.slide = editor.ppt.slides[7]
    editor.page = editor.pdf[7]
    editor.meta = manifest[:8]
    editor.record = manifest[7]
    editor.record['source'] = layout.PAGE8_SOURCE
    editor.record['talking_points'] = layout.PAGE8_TALKING_POINTS
    editor.record['visible_text'] = []
    editor.overflows = []
    editor.pdf_font_prefix = 'page8_' + layout.font_key + '_'

    for shape in list(editor.slide.shapes):
        x, y = shape.left / 914400, shape.top / 914400
        left_text = shape.has_text_frame and 1 <= x < 14.3 and 2.2 <= y < 12.5
        bottom_summary = shape.has_text_frame and shape.text.startswith('原断言保持不变，不代表证明前提没有改变')
        old_diagram = shape.shape_type != 13 and 14.3 <= x < 25.6 and 2.3 <= y < 13.4
        if left_text or bottom_summary or old_diagram:
            shape._element.getparent().remove(shape._element)
    for box in ((1.05, 2.2, 14.35, 12.55), (1.05, 12.6, 25.0, 13.38),
                (14.3, 2.3, 25.6, 13.4)):
        editor.page.add_redact_annot(
            fitz.Rect(*(v * 72 for v in box)), fill=(1, 1, 1))
    editor.page.apply_redactions(images=0, graphics=2)
    for role, path in layout.FONT_FILES.items():
        editor.page.insert_font(fontname=editor.pdf_font_prefix + role, fontfile=path)

    end_y = layout.page8_text(editor)
    layout.page8_diagrams(editor)
    if editor.overflows or end_y > 12.55:
        raise ValueError({'overflows': editor.overflows, 'end_y': end_y})
    editor.record['visible_text'] = [
        shape.text for shape in editor.slide.shapes
        if shape.has_text_frame and shape.text.strip() and shape.name != '页码'
    ]
    editor.record['diagram_style'] = 'PosEntry a_hic_03854真实案例：RTL与原目标摘录，原环境反例与新增age约束下的条件证明对照，代码均可编辑'
    editor.finish_slide()
    editor.ppt.save(work / 'generated.pptx')
    replaced = {'ppt/slides/slide8.xml', 'ppt/notesSlides/notesSlide8.xml'}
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
    print(json.dumps({'changed_slides': [8], 'backup': str(work),
                      'body_end_y': end_y}, ensure_ascii=False))


if __name__ == '__main__':
    main()
