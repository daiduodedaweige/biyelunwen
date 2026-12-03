"""Update page 7 text, examples and notes, preserving all other pages."""
import argparse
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
                fontsize=size, fontname=self.pdf_font_prefix + font,
                color=layout.rgb(color), overlay=True)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--diagram-only', action='store_true',
                        help='Preserve the current left-hand text and replace only the examples.')
    args = parser.parse_args()
    root = Path(__file__).resolve().parents[1]
    ppt_path = root / (layout.STEM + '.pptx')
    pdf_path = root / (layout.STEM + '.pdf')
    manifest_path = root / '制作源文件/slide_manifest.json'
    manifest = json.loads(manifest_path.read_text())
    work = Path(tempfile.mkdtemp(prefix='thesis-page7-update-'))
    for path in (ppt_path, pdf_path, manifest_path):
        shutil.copy2(path, work / path.name)

    editor = object.__new__(PageEditor)
    editor.ppt = Presentation(ppt_path)
    editor.pdf = fitz.open(pdf_path)
    editor.slide = editor.ppt.slides[6]
    editor.page = editor.pdf[6]
    editor.meta = manifest[:7]
    editor.record = manifest[6]
    editor.record['source'] = layout.PAGE7_SOURCE
    editor.record['talking_points'] = layout.PAGE7_TALKING_POINTS
    editor.record['visible_text'] = []
    editor.overflows = []
    # A revised source may introduce glyphs absent from a previous font subset.
    # Give each subset its own PDF resource name so repeated edits use it.
    editor.pdf_font_prefix = 'page7_' + layout.font_key + '_'

    for shape in list(editor.slide.shapes):
        x, y = shape.left / 914400, shape.top / 914400
        left_text = not args.diagram_only and shape.has_text_frame and 1 <= x < 14.3 and 2.2 <= y < 12.9
        old_figure = shape.shape_type != 13 and 14.65 <= x < 25.5 and 2.3 <= y < 13.15
        if left_text or old_figure:
            shape._element.getparent().remove(shape._element)
    boxes = [(14.65, 2.3, 25.5, 13.15)]
    if not args.diagram_only:
        boxes.extend(((1.05, 2.2, 14.65, 3.2), (1.05, 3.3, 14.2, 12.85)))
    for box in boxes:
        editor.page.add_redact_annot(
            fitz.Rect(*(v * 72 for v in box)), fill=(1, 1, 1))
    editor.page.apply_redactions(images=0, graphics=2)
    for role, path in layout.FONT_FILES.items():
        editor.page.insert_font(fontname=editor.pdf_font_prefix + role, fontfile=path)

    end_y = None if args.diagram_only else layout.page7_text(editor)
    layout.page7_diagrams(editor)
    if editor.overflows or (end_y is not None and end_y > 12.85):
        raise ValueError({'overflows': editor.overflows, 'end_y': end_y})
    editor.record['visible_text'] = []
    for shape in editor.slide.shapes:
        if shape.has_text_frame and shape.text.strip() and shape.name != '页码':
            editor.record['visible_text'].append(shape.text)
        if shape.has_table:
            editor.record['visible_text'].extend(
                ' | '.join(cell.text for cell in row.cells) for row in shape.table.rows)
    editor.record['diagram_style'] = '上下两个可编辑RTL/SVA案例；完整断言用灰色背景，错误RTL与逐位对照均用原浅米色背景；逐位对照位于(b)标题与代码之间，左侧说明4位检查收窄为1位、错误被掩盖'
    editor.finish_slide()
    editor.ppt.save(work / 'generated.pptx')
    replaced = {'ppt/slides/slide7.xml', 'ppt/notesSlides/notesSlide7.xml'}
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
    print(json.dumps({'changed_slides': [7], 'backup': str(work),
                      'body_end_y': end_y}, ensure_ascii=False))


if __name__ == '__main__':
    main()
