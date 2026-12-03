"""Restore page 5 from the reference, editing only assessments and summary."""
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
    work = Path(tempfile.mkdtemp(prefix='thesis-page5-reference-update-'))
    for path in (ppt_path, pdf_path, manifest_path):
        shutil.copy2(path, work / path.name)

    editor = object.__new__(PageEditor)
    editor.ppt = Presentation(ppt_path)
    editor.pdf = fitz.open(pdf_path)
    editor.slide = editor.ppt.slides[4]
    editor.page = editor.pdf[4]
    editor.meta = manifest[:5]
    editor.record = manifest[4]
    editor.record['source'] = layout.PAGE5_SOURCE
    editor.record['talking_points'] = layout.PAGE5_TALKING_POINTS
    editor.record['visible_text'] = ['1.2 研究现状']
    editor.overflows = []
    editor.pdf_font_prefix = 'page5_' + layout.font_key + '_'

    for shape in list(editor.slide.shapes):
        if shape.shape_type != 13 and shape.name not in (
                '参考母版页码边框', '页码', '页面标题'):
            shape._element.getparent().remove(shape._element)
    # Repaint this page once so transparent decoration is neither covered by
    # a white redaction nor darkened by repeated alpha compositing.
    blank = editor.pdf.get_new_xref()
    editor.pdf.update_object(blank, '<<>>')
    editor.pdf.update_stream(blank, b'')
    editor.page.set_contents(blank)
    for role, path in layout.FONT_FILES.items():
        editor.page.insert_font(fontname=editor.pdf_font_prefix + role, fontfile=path)
    for shape in editor.slide.shapes:
        if shape.shape_type == 13:
            editor.render_picture(shape)
    x, y, w, h = 25.468, 13.822, .838, .722
    points = [(x+w*.25, y), (x+w*.75, y), (x+w, y+h/2),
              (x+w*.75, y+h), (x+w*.25, y+h), (x, y+h/2)]
    border = editor.page.new_shape()
    for a, b in zip(points, points[1:] + points[:1]):
        border.draw_line((a[0]*72, a[1]*72), (b[0]*72, b[1]*72))
    border.finish(color=(0, 0, 0), width=1.5)
    border.commit()
    editor.pdf_text('5', x, y+.13, w, .45, 21, 'body', layout.INK, 'center', 1)
    editor.pdf_text('1.2 研究现状', 6.6, .52, 18.7, 1.07, 49.7,
                    'title', layout.WINE, 'center', 1.32)
    bottom = layout.page5_content(editor)
    if editor.overflows:
        raise ValueError(editor.overflows)
    editor.finish_slide()
    editor.ppt.save(work / 'generated.pptx')
    replaced = {'ppt/slides/slide5.xml', 'ppt/notesSlides/notesSlide5.xml'}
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
    print(json.dumps({'changed_slides': [5], 'backup': str(work),
                      'columns_bottom': bottom}, ensure_ascii=False))


if __name__ == '__main__':
    main()
