"""Update page 9 summary from the current problems on pages 6–8."""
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
    root=Path(__file__).resolve().parents[1]
    ppt_path=root/(layout.STEM+'.pptx')
    pdf_path=root/(layout.STEM+'.pdf')
    manifest_path=root/'制作源文件/slide_manifest.json'
    manifest=json.loads(manifest_path.read_text())
    work=Path(tempfile.mkdtemp(prefix='thesis-page9-summary-update-'))
    for path in (ppt_path,pdf_path,manifest_path):
        shutil.copy2(path,work/path.name)

    editor=object.__new__(PageEditor)
    editor.ppt=Presentation(ppt_path)
    editor.pdf=fitz.open(pdf_path)
    editor.slide=editor.ppt.slides[8]
    editor.page=editor.pdf[8]
    editor.meta=manifest[:9]
    editor.record=manifest[8]
    editor.record['source']=layout.PAGE9_SOURCE
    editor.record['talking_points']=layout.PAGE9_TALKING_POINTS
    editor.record['visible_text']=[]
    editor.overflows=[]
    editor.pdf_font_prefix='page9_'+layout.font_key+'_'

    for shape in list(editor.slide.shapes):
        x,y=shape.left/914400,shape.top/914400
        if shape.shape_type!=13 and 1<=x<25.3 and 2.1<=y<14.45:
            shape._element.getparent().remove(shape._element)
    editor.page.add_redact_annot(fitz.Rect(1.05*72,2.15*72,25.3*72,14.45*72),fill=(1,1,1))
    editor.page.apply_redactions(images=0,graphics=2)
    # MuPDF can remove the neighbouring footer path during a broad redaction.
    # Restore the reference's page-number border if it was removed.
    if not any(d['rect'].x0>25.4*72 and d['rect'].y0>13.7*72
               for d in editor.page.get_drawings()):
        x,y,w,h=25.468,13.822,.838,.722
        points=[(x+w*.25,y),(x+w*.75,y),(x+w,y+h/2),
                (x+w*.75,y+h),(x+w*.25,y+h),(x,y+h/2)]
        border=editor.page.new_shape()
        for a,b in zip(points,points[1:]+points[:1]):
            border.draw_line((a[0]*72,a[1]*72),(b[0]*72,b[1]*72))
        border.finish(color=(0,0,0),width=1.5)
        border.commit()
    for role,path in layout.FONT_FILES.items():
        editor.page.insert_font(fontname=editor.pdf_font_prefix+role,fontfile=path)
    end_y=layout.page9_text(editor)
    if editor.overflows or end_y>13.3:
        raise ValueError({'overflows':editor.overflows,'end_y':end_y})
    editor.record['visible_text']=[
        shape.text for shape in editor.slide.shapes
        if shape.has_text_frame and shape.text.strip() and shape.name!='页码'
    ]
    editor.finish_slide()
    editor.ppt.save(work/'generated.pptx')
    replaced={'ppt/slides/slide9.xml','ppt/notesSlides/notesSlide9.xml'}
    with ZipFile(ppt_path) as current,ZipFile(work/'generated.pptx') as new, \
            ZipFile(work/'final.pptx','w',ZIP_DEFLATED) as output:
        for item in current.infolist():
            output.writestr(item,new.read(item.filename) if item.filename in replaced
                            else current.read(item.filename))
    editor.pdf.save(work/'final.pdf',garbage=4,deflate=True)
    editor.pdf.close()
    shutil.copy2(work/'final.pptx',ppt_path)
    shutil.copy2(work/'final.pdf',pdf_path)
    manifest_path.write_text(json.dumps(manifest,ensure_ascii=False,indent=2))
    print(json.dumps({'changed_slides':[9],'backup':str(work),'body_end_y':end_y},ensure_ascii=False))


if __name__=='__main__':
    main()
