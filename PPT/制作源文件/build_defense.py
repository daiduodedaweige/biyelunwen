#!/usr/bin/env python3
"""Build the defense deck and its vector PDF from one layout specification.

The supplied reference owns the theme, masters, decorative images and page size.
All new text, diagrams, charts and tables remain editable in PowerPoint.
"""
from __future__ import annotations

import copy
import io
import hashlib
import json
import math
import re
from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED

import fitz
from docx import Document
from fontTools import subset
from fontTools.fontBuilder import FontBuilder
from fontTools.pens.cu2quPen import Cu2QuPen
from fontTools.pens.ttGlyphPen import TTGlyphPen
from fontTools.ttLib import TTFont
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt

ROOT = Path(__file__).resolve().parents[2]
OUT = ROOT / 'PPT'
REF = next((ROOT / 'PPT_REF').glob('*.pptx'))
THESIS = next((ROOT / '论文').glob('*.docx'))
REFERENCE_ORDER = (12, 41, 48, 30, 8, 7, 9, 13, 51)
thesis_references = {}
for paragraph in Document(THESIS).paragraphs:
    match = re.match(r'^\[(\d+)\]\s*(.+)', paragraph.text)
    if match:
        thesis_references[int(match.group(1))] = match.group(2).replace('\u00a0', ' ')
REFERENCES = [{'number': i, 'thesis_number': original,
               'entry': f'[{i}] {thesis_references[original]}'}
              for i, original in enumerate(REFERENCE_ORDER, 1)]
STEM = '韦境_毕业答辩_大语言模型辅助的形式化验证恢复与证明增强方法研究'
W, H = 26.66, 15.0
WINE = 'A01652'
RED = 'D22931'
INK = '222222'
GRAY = '667078'
RULE = '9A9A9A'
TEAL = '7EA9B0'
PINK = 'D2898C'
GOLD = 'CEB47D'
GREEN = '7BAA91'
PALE = 'F7F2E8'
BLUE_PALE = 'EDF2F5'
GREEN_PALE = 'EDF4F0'
PINK_PALE = 'FAEEF1'
BODY_FONT = '微软雅黑'
TITLE_FONT = 'Source Han Serif SC Heavy'
CAPTION_FONT = '华文中宋'
FONT_ORIGINALS = {
    'body': '/usr/share/fonts/opentype/noto/NotoSansCJK-Regular.ttc',
    'bold': '/usr/share/fonts/opentype/noto/NotoSansCJK-Bold.ttc',
    'title': '/usr/share/fonts/opentype/noto/NotoSerifCJK-Bold.ttc',
    'caption': '/usr/share/fonts/opentype/noto/NotoSerifCJK-Regular.ttc',
}
FONT_FILES = {}
# Use Unicode TrueType outlines for the PDF.  This MuPDF build does not map
# subset CID-keyed CFF outlines consistently, even when text extraction works.
source_text = (Path(__file__).read_text() + '\n'.join(r['entry'] for r in REFERENCES)
               + '\n'.join(sh.text for sh in Presentation(REF).slides[4].shapes
                           if sh.has_text_frame))
font_key = hashlib.sha256(source_text.encode()).hexdigest()[:12]
font_cache = Path('/tmp/thesis-ppt-build/fontcache')
font_cache.mkdir(parents=True, exist_ok=True)
for role, original in FONT_ORIGINALS.items():
    target = font_cache / f'{role}-{font_key}.ttf'
    if not target.exists():
        ff = TTFont(original, fontNumber=2)
        options = subset.Options()
        options.desubroutinize = True
        worker = subset.Subsetter(options=options)
        worker.populate(text=source_text)
        worker.subset(ff)
        glyphset=ff.getGlyphSet();order=ff.getGlyphOrder();glyphs={}
        for glyph_name in order:
            pen=TTGlyphPen(glyphset)
            glyphset[glyph_name].draw(Cu2QuPen(pen,1.0,reverse_direction=True))
            glyphs[glyph_name]=pen.glyph()
        fb=FontBuilder(ff['head'].unitsPerEm,isTTF=True)
        fb.setupGlyphOrder(order)
        fb.setupCharacterMap(ff.getBestCmap())
        fb.setupGlyf(glyphs)
        fb.setupHorizontalMetrics(ff['hmtx'].metrics)
        fb.setupHorizontalHeader(ascent=ff['hhea'].ascent,descent=ff['hhea'].descent,lineGap=ff['hhea'].lineGap)
        family=ff['name'].getDebugName(1) or 'Noto CJK'
        style=ff['name'].getDebugName(2) or 'Regular'
        fb.setupNameTable({'familyName':family,'styleName':style,
                          'uniqueFontIdentifier':family+' Defense Preview '+role,
                          'fullName':family+' '+style,'psName':'NotoDefensePreview-'+role,
                          'version':'Version 1.0'})
        os2=ff['OS/2']
        fb.setupOS2(sTypoAscender=os2.sTypoAscender,sTypoDescender=os2.sTypoDescender,
                    usWinAscent=os2.usWinAscent,usWinDescent=os2.usWinDescent,
                    usWeightClass=os2.usWeightClass)
        fb.setupPost(keepGlyphNames=False)
        fb.save(target)
    FONT_FILES[role] = str(target)
FONTS = {k: fitz.Font(fontfile=v) for k, v in FONT_FILES.items()}


def rgb(s):
    return tuple(int(s[i:i+2], 16) / 255 for i in (0, 2, 4))


def emu(v):
    return Inches(v)


def wrap(text, width, size, font='body'):
    """Explicit line breaks keep PowerPoint and the PDF layout in agreement."""
    limit = width * 72
    result = []
    for para in str(text).split('\n'):
        if not para:
            result.append('')
            continue
        line = ''
        for token in re.findall(r'[A-Za-z0-9_./<>=+%-]+|\s|.', para):
            if line and FONTS[font].text_length(line + token, fontsize=size) > limit:
                result.append(line.rstrip())
                line = token.lstrip()
            else:
                line += token
        result.append(line.rstrip())
    return result


def wrap_reference(text, width, size):
    """Preserve words, type markers and URLs in bibliographic entries."""
    lines=[]
    line=''
    for token in text.split():
        candidate=(line+' '+token).strip()
        if line and FONTS['body'].text_length(candidate,fontsize=size)>width*72:
            lines.append(line)
            line=token
        else:
            line=candidate
    if line:lines.append(line)
    return lines


class Deck:
    def __init__(self):
        self.ppt = Presentation(REF)
        self.templates = list(self.ppt.slides)
        for sid in list(self.ppt.slides._sldIdLst):
            self.ppt.part.drop_rel(sid.rId)
            self.ppt.slides._sldIdLst.remove(sid)
        self.pdf = fitz.open()
        self.meta = []
        self.overflows = []
        self.slide = None
        self.page = None
        self.record = None

    def start(self, template=4, title=None, source='', talking=''):
        src = self.templates[template-1]
        self.slide = self.ppt.slides.add_slide(src.slide_layout)
        self.slide._element.set('showMasterSp', '0')
        for s in list(self.slide.shapes):
            s._element.getparent().remove(s._element)
        relmap = {}
        for rid, rel in src.part.rels.items():
            if rel.reltype.endswith(('/notesSlide', '/slideLayout')):
                continue
            relmap[rid] = self.slide.part.relate_to(
                rel.target_ref if rel.is_external else rel.target_part,
                rel.reltype, rel.is_external)
        keep_full = template in (1, 2, 3, 10, 22, 29, 31)
        for shape in src.shapes:
            if not keep_full and not (shape.shape_type == 13 and shape.shape_id in (4, 5, 7, 8, 9, 39)):
                continue
            el = copy.deepcopy(shape._element)
            for node in el.iter():
                for attr, val in list(node.attrib.items()):
                    if attr.startswith('{http://schemas.openxmlformats.org/officeDocument/2006/relationships}') and val in relmap:
                        node.set(attr, relmap[val])
            self.slide.shapes._spTree.insert_element_before(el, 'p:extLst')
        self.page = self.pdf.new_page(width=W*72, height=H*72)
        for name, path in FONT_FILES.items():
            self.page.insert_font(fontname=name, fontfile=path)
        self.record = {'page': len(self.meta)+1, 'reference_page': template,
                       'title': title or '', 'source': source, 'talking_points': talking,
                       'visible_text': [],
                       'section': '参考文献' if title and title.startswith('参考文献') else
                                  '备用' if title and title.startswith('备用') else '正文'}
        self.meta.append(self.record)
        for sh in self.slide.shapes:
            if sh.shape_type == 13:
                self.render_picture(sh)
        # The reference's master footer is reproduced in the PDF preview.
        hx, hy, hw, hh = 25.468, 13.822, .838, .722
        points = [(hx+hw*.25,hy),(hx+hw*.75,hy),(hx+hw,hy+hh/2),
                  (hx+hw*.75,hy+hh),(hx+hw*.25,hy+hh),(hx,hy+hh/2)]
        path = self.page.new_shape()
        for a,b in zip(points, points[1:]+points[:1]):
            path.draw_line((a[0]*72,a[1]*72),(b[0]*72,b[1]*72))
        path.finish(color=(0,0,0), width=1.5)
        path.commit()
        self.pdf_text(str(len(self.meta)), hx, hy+.13, hw, .45, 21, 'body', INK, 'center', 1)
        footer=self.slide.shapes.add_shape(MSO_SHAPE.HEXAGON,emu(hx),emu(hy),emu(hw),emu(hh))
        footer.name='参考母版页码边框';footer.fill.background();footer.line.color.rgb=RGBColor(0,0,0);footer.line.width=Pt(1.5)
        self.text(str(len(self.meta)), 25.48, 13.95, .80, .40, 21,
                  align='center', margin=0, record=False, pdf=False, name='页码')
        if title:
            self.text(title, 6.6, .52, 18.7, 1.07, 49.7, font='title',
                      color=WINE, align='center', margin=0, name='页面标题')
        return self

    def render_picture(self, sh):
        im = Image.open(io.BytesIO(sh.image.blob)).convert('RGBA')
        iw, ih = im.size
        crop = (round(sh.crop_left*iw),round(sh.crop_top*ih),
                round((1-sh.crop_right)*iw),round((1-sh.crop_bottom)*ih))
        im = im.crop(crop)
        x,y,w,h = [v/914400 for v in (sh.left,sh.top,sh.width,sh.height)]
        if sh.rotation:
            im = im.resize((max(1,round(w*100)),max(1,round(h*100))))
            im = im.rotate(-sh.rotation, expand=True)
            nw,nh = im.width/100,im.height/100
            x -= (nw-w)/2; y -= (nh-h)/2; w,h=nw,nh
        buf=io.BytesIO(); im.save(buf,format='PNG')
        self.page.insert_image(fitz.Rect(x*72,y*72,(x+w)*72,(y+h)*72),stream=buf.getvalue(),keep_proportion=False)

    def remove_text(self):
        for s in list(self.slide.shapes):
            if s.has_text_frame and s.name not in ('参考母版页码边框','页码'):
                s._element.getparent().remove(s._element)

    def pdf_text(self, text, x,y,w,h,size,font,color,align,leading=1.25):
        lines = text.split('\n')
        for n,line in enumerate(lines):
            length=FONTS[font].text_length(line,fontsize=size)
            xx=x*72
            if align=='center':xx+=(w*72-length)/2
            if align=='right':xx+=w*72-length
            self.page.insert_text((xx,y*72+size*.91+n*size*leading),line,
                                  fontsize=size,fontname=font,color=rgb(color),overlay=True)

    def text(self,text,x,y,w,h,size=32,font='body',color=INK,align='left',
             bold=False,margin=.04,leading=1.32,record=True,pdf=True,name='正文',nowrap=False):
        if bold and font=='body':font='bold'
        lines=str(text).split('\n') if nowrap else wrap(text,w-2*margin,size,font)
        lh=size*leading/72
        used=max(1,len(lines))*lh
        if used>h-2*margin+.08:
            self.overflows.append({'page':len(self.meta),'text':str(text)[:80],
                                   'height':h,'required':round(used+2*margin,3)})
        shape=self.slide.shapes.add_textbox(emu(x),emu(y),emu(w),emu(h));shape.name=name
        tf=shape.text_frame;tf.clear();tf.word_wrap=False
        tf.margin_left=tf.margin_right=emu(margin)
        tf.margin_top=tf.margin_bottom=emu(margin)
        tf.vertical_anchor=MSO_ANCHOR.TOP
        family={'body':BODY_FONT,'bold':BODY_FONT,'title':TITLE_FONT,'caption':CAPTION_FONT}[font]
        for i,line in enumerate(lines):
            p=tf.paragraphs[0] if i==0 else tf.add_paragraph()
            p.alignment={'left':PP_ALIGN.LEFT,'center':PP_ALIGN.CENTER,'right':PP_ALIGN.RIGHT}[align]
            p.line_spacing=Pt(size*leading);p.space_before=p.space_after=Pt(0)
            r=p.add_run();r.text=line;r.font.name=family;r.font.size=Pt(size)
            r.font.bold=bold or font=='bold';r.font.color.rgb=RGBColor.from_string(color)
            rpr=r._r.get_or_add_rPr()
            ea=OxmlElement('a:ea');ea.set('typeface',family);rpr.append(ea)
        if pdf:self.pdf_text('\n'.join(lines),x+margin,y+margin,w-2*margin,h-2*margin,size,font,color,align,leading)
        if record:self.record['visible_text'].append(str(text))
        return shape

    def paragraphs(self,items,x=1.05,y=2.18,w=24.15,size=32,gap=.23,leading=1.4):
        for item in items:
            if isinstance(item,tuple):tx,col=item
            else:tx,col=item,INK
            is_term=tx.startswith('· ')
            indent=.48 if is_term else 0
            body=tx[2:] if is_term else tx
            n=len(wrap(body,w-indent-.08,size));h=n*size*leading/72+.09
            if is_term:
                lines=wrap(body,w-indent-.08,size)
                shape=self.text('\n'.join(lines),x,y,w,h,size,color=col,leading=leading,
                                nowrap=True,pdf=False,name='带居中点号的名词解释')
                for index,paragraph in enumerate(shape.text_frame.paragraphs):
                    props=paragraph._p.get_or_add_pPr()
                    props.set('marL',str(emu(indent)))
                    props.set('indent',str(-emu(.44) if index==0 else 0))
                    if index==0:
                        bullet_font=OxmlElement('a:buFont');bullet_font.set('typeface','Arial')
                        bullet_size=OxmlElement('a:buSzPts');bullet_size.set('val','4200')
                        bullet_char=OxmlElement('a:buChar');bullet_char.set('char','·')
                        props.append(bullet_size);props.append(bullet_font);props.append(bullet_char)
                    else:
                        props.append(OxmlElement('a:buNone'))
                self.pdf_text('\n'.join(lines),x+indent+.04,y+.04,w-indent-.08,h-.08,
                              size,'body',col,'left',leading)
                # Helvetica has a distinct U+00B7 glyph. The CJK fallback maps
                # U+00B7 and U+2022 to one tiny glyph in the PDF export.
                self.page.insert_text(((x+.08)*72,(y+.04)*72+size*.91),'·',
                                      fontsize=42,fontname='helv',color=rgb(col),overlay=True)
                self.record['visible_text'].append('·')
            else:
                self.text(body,x,y,w,h,size,color=col,leading=leading)
            y+=h+gap
        return y

    def rect(self,x,y,w,h,fill=None,line=RULE,width=.9,rounded=False,name='图形'):
        kind=MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
        s=self.slide.shapes.add_shape(kind,emu(x),emu(y),emu(w),emu(h));s.name=name
        if fill:s.fill.solid();s.fill.fore_color.rgb=RGBColor.from_string(fill)
        else:s.fill.background()
        if line:s.line.color.rgb=RGBColor.from_string(line);s.line.width=Pt(width)
        else:s.line.fill.background()
        r=fitz.Rect(x*72,y*72,(x+w)*72,(y+h)*72)
        self.page.draw_rect(r,color=rgb(line) if line else None,fill=rgb(fill) if fill else None,width=width,overlay=True)
        return s

    def line(self,x1,y1,x2,y2,color=RULE,width=1.2,arrow=False,dashed=False):
        s=self.slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,emu(x1),emu(y1),emu(x2),emu(y2))
        s.line.color.rgb=RGBColor.from_string(color);s.line.width=Pt(width)
        ln=s._element.spPr.get_or_add_ln()
        if arrow:
            end=OxmlElement('a:tailEnd');end.set('type','triangle');end.set('w','sm');end.set('len','sm');ln.append(end)
        if dashed:
            dash=OxmlElement('a:prstDash');dash.set('val','dash');ln.append(dash)
        self.page.draw_line((x1*72,y1*72),(x2*72,y2*72),color=rgb(color),width=width,dashes='[5 4]' if dashed else None)
        if arrow:
            dx,dy=x2-x1,y2-y1;le=math.hypot(dx,dy)
            if le:
                ux,uy=dx/le,dy/le;a=.16;b=.07
                pts=[(x2,y2),(x2-a*ux+b*uy,y2-a*uy-b*ux),(x2-a*ux-b*uy,y2-a*uy+b*ux)]
                path=self.page.new_shape();path.draw_polyline([(x*72,y*72) for x,y in pts]+[(x2*72,y2*72)])
                path.finish(color=rgb(color),fill=rgb(color));path.commit()
        return s

    def node(self,label,x,y,w,h=1.1,fill=BLUE_PALE,size=28):
        self.rect(x,y,w,h,fill=fill,line=GRAY,rounded=False,name='流程节点')
        lines=wrap(label,w-.30,size,'body');th=len(lines)*size*1.22/72
        self.text('\n'.join(lines),x+.12,y+(h-th)/2,w-.24,th+.10,size,
                  align='center',leading=1.22,margin=0,nowrap=True)

    def caption(self,text,x,y,w):
        self.text(text,x,y,w,.65,24,font='caption',align='center',leading=1.15,name='图表标题')

    def note(self,text,y=13.72,x=2.2,w=22.25,size=20):
        self.text(text,x,y,w,.65,size,color=GRAY,leading=1.12,name='来源与统计说明')

    def table(self,headers,rows,x,y,widths,row_h=.85,size=27,aligns=None,emph=None):
        nr,nc=len(rows)+1,len(headers);height=nr*row_h
        shape=self.slide.shapes.add_table(nr,nc,emu(x),emu(y),emu(sum(widths)),emu(height))
        shape.name='可编辑数据表';tab=shape.table
        for j,w in enumerate(widths):tab.columns[j].width=emu(w)
        for i,data in enumerate([headers]+rows):
            tab.rows[i].height=emu(row_h)
            xx=x
            for j,tx in enumerate(data):
                c=tab.cell(i,j);c.text='';c.margin_left=c.margin_right=emu(.13);c.margin_top=c.margin_bottom=emu(.04)
                c.vertical_anchor=MSO_ANCHOR.MIDDLE;c.fill.solid();c.fill.fore_color.rgb=RGBColor(255,255,255)
                pr=c._tc.get_or_add_tcPr()
                for side in ('L','R','T','B'):
                    ln=OxmlElement('a:ln'+side);nf=OxmlElement('a:noFill');ln.append(nf);pr.append(ln)
                col=WINE if emph is not None and i>0 and emph(i-1,j) else INK
                al=(aligns or ['left']*nc)[j]
                ft='bold' if i==0 else 'body';ls=wrap(str(tx),widths[j]-.26,size,ft)
                th=len(ls)*size*1.18/72
                if th>row_h-.04:self.overflows.append({'page':len(self.meta),'table_cell':str(tx),'required':th,'height':row_h})
                for k,li in enumerate(ls):
                    p=c.text_frame.paragraphs[0] if k==0 else c.text_frame.add_paragraph()
                    p.alignment={'left':PP_ALIGN.LEFT,'center':PP_ALIGN.CENTER,'right':PP_ALIGN.RIGHT}[al]
                    p.line_spacing=Pt(size*1.18);p.space_before=p.space_after=Pt(0)
                    r=p.add_run();r.text=li;r.font.name=BODY_FONT;r.font.size=Pt(size);r.font.bold=(i==0);r.font.color.rgb=RGBColor.from_string(col)
                    ea=OxmlElement('a:ea');ea.set('typeface',BODY_FONT);r._r.get_or_add_rPr().append(ea)
                self.pdf_text('\n'.join(ls),xx+.13,y+i*row_h+(row_h-th)/2,widths[j]-.26,row_h,size,ft,col,al,1.18)
                xx+=widths[j]
        for yy,lw in [(y,1.3),(y+row_h,.8),(y+height,1.3)]:
            self.line(x,yy,x+sum(widths),yy,color=GRAY,width=lw)
        self.record['visible_text'].append(' | '.join(headers))
        self.record['visible_text'].extend(' | '.join(map(str,r)) for r in rows)
        return shape

    def bar_chart(self,labels,values,x,y,w,h,colors=None,maxval=None,suffix='',size=25,value_labels=None,ylabel='',grid_step=None):
        maxval=maxval or max(values)*1.20
        left=x+.95;right=x+w-.20;top=y+.45;bottom=y+h-1.05
        ph=bottom-top;pw=right-left
        ticks=5
        for i in range(ticks+1):
            val=maxval*i/ticks;yy=bottom-ph*i/ticks
            self.line(left,yy,right,yy,color='DDDDDD',width=.5)
            self.text(f'{val:g}',x,yy-.17,.77,.38,20,color=GRAY,align='right',margin=0,leading=1)
        self.line(left,top,left,bottom,color=GRAY,width=1)
        self.line(left,bottom,right,bottom,color=GRAY,width=1)
        bw=min(2.8,pw/len(values)*.55);step=pw/len(values)
        for i,(lab,val) in enumerate(zip(labels,values)):
            xx=left+step*i+(step-bw)/2;bh=ph*val/maxval
            self.rect(xx,bottom-bh,bw,bh,fill=(colors or [TEAL]*len(values))[i],line=None,name='可编辑柱形')
            vl=value_labels[i] if value_labels else f'{val:g}{suffix}'
            self.text(vl,xx-.5,bottom-bh-.57,bw+1,.55,size,bold=True,align='center',margin=0,leading=1)
            self.text(lab,left+step*i-.10,bottom+.18,step+.2,.80,size,align='center',margin=0,leading=1.15)
        if ylabel:self.text(ylabel,x+.1,y-.25,w,.50,22,color=GRAY,margin=0)

    def finish_slide(self):
        note='讲述提示：'+self.record['talking_points']+'\n\n论文依据：'+self.record['source']
        self.slide.notes_slide.notes_text_frame.text=note

    def save(self):
        from restyle_flowcharts import restyle_diagrams
        restyle_diagrams(self.ppt,self.pdf,self.meta)
        cp=self.ppt.core_properties
        cp.title='大语言模型辅助的形式化验证恢复与证明增强方法研究'
        cp.subject='硕士学位论文答辩';cp.author='韦境';cp.keywords='硬件形式验证,断言恢复,证明增强,环境契约'
        cp.comments='依据论文定稿制作；版式继承用户提供的参考 PPT。'
        cp.last_modified_by='韦境';cp.revision=1
        temporary=OUT/'制作源文件'/'deck.working.pptx'
        self.ppt.save(temporary)
        # Retain the embedded CJK fonts: this MuPDF build emits damaged CFF
        # charstrings when subsetting the installed Noto collection fonts.
        self.pdf.set_metadata({'title':cp.title,'author':'韦境',
                               'subject':'硕士学位论文答辩：34 页正文、5 页备用材料及 2 页参考文献',
                               'keywords':cp.keywords,'creator':'HiC-Verify thesis defense layout'})
        toc=[]
        for i,m in enumerate(self.meta):
            if i in (0,2,9,21,31,33,34,39):
                toc.append([1,'备用材料' if i==34 else m['title'],i+1])
            elif i!=1:
                toc.append([2,m['title'],i+1])
        self.pdf.set_toc(toc)
        self.pdf.save(OUT/(STEM+'.pdf'),garbage=4,deflate=True)
        thumbnail=self.pdf[0].get_pixmap(matrix=fitz.Matrix(.6,.6),alpha=False)
        thumb_im=Image.frombytes('RGB',(thumbnail.width,thumbnail.height),thumbnail.samples)
        thumb_io=io.BytesIO();thumb_im.save(thumb_io,format='JPEG',quality=90)
        # Refresh Office preview and extended properties left by the reference.
        from lxml import etree
        with ZipFile(temporary) as zin, ZipFile(OUT/(STEM+'.pptx'),'w',ZIP_DEFLATED) as zout:
            for info in zin.infolist():
                raw=zin.read(info.filename)
                if info.filename=='docProps/thumbnail.jpeg':
                    raw=thumb_io.getvalue()
                elif info.filename=='docProps/app.xml':
                    root=etree.fromstring(raw);ns={'a':root.nsmap[None]}
                    for tag,value in [('Slides',len(self.meta)),('Notes',len(self.meta)),('HiddenSlides',0)]:
                        node=root.find('a:'+tag,ns)
                        if node is not None:node.text=str(value)
                    # TitleOfParts/HeadingPairs are presentation metadata only.
                    # Clear old titles so preview/search never expose old claims.
                    for tag in ('HeadingPairs','TitlesOfParts'):
                        node=root.find('a:'+tag,ns)
                        if node is not None:root.remove(node)
                    raw=etree.tostring(root,xml_declaration=True,encoding='UTF-8',standalone=True)
                zout.writestr(info,raw)
        temporary.unlink()
        (OUT/'制作源文件'/'slide_manifest.json').write_text(json.dumps(self.meta,ensure_ascii=False,indent=2))
        (OUT/'制作源文件'/'references.json').write_text(json.dumps(REFERENCES,ensure_ascii=False,indent=2))
        (OUT/'制作源文件'/'layout_check.json').write_text(json.dumps({'slide_count':len(self.meta),'overflows':self.overflows},ensure_ascii=False,indent=2))
        print(json.dumps({'slides':len(self.meta),'main_slides':34,'backup_slides':5,'reference_slides':2,
                          'overflow_count':len(self.overflows),'overflows':self.overflows},ensure_ascii=False,indent=2))


PAGE5_SOURCE = '参考 PPT 第 5 页；两栏标题与 11 项代表工作原样保留；优缺点及总结结合论文 §1.1、§2.5 和本稿第 6–8 页调整。'
PAGE5_TALKING_POINTS = (
    '按参考稿介绍传统形式化验证方法与大语言模型驱动的形式化验证方法。'
    '两栏代表工作的年份、会议、作者和题名均沿用参考稿。'
    '优缺点及总结引出三个问题：规格与信号稳定对应、失败根因区分与修复语义保持、'
    '证明成立条件及适用范围明确。'
)
PAGE5_ASSESSMENTS = {
    '传统形式化验证方法': (
        '理论基础成熟，判定严格，证明与反例的逻辑含义明确',
        '规格建模、信号绑定、失败定位与证明策略仍依赖人工经验',
    ),
    '大语言模型驱动的形式化验证方法': (
        '辅助理解规格与代码，提高断言生成和证明辅助效率',
        '信号对应不稳，修复语义与证明成立条件缺乏充分保障',
    ),
}
PAGE5_SUMMARY = (
    '总结：现有方法提高了性质生成、失败处理和证明辅助的自动化程度；\n'
    '仍需解决规格与信号稳定对应、失败根因区分与修复语义保持、'
    '证明成立条件及适用范围明确这三个问题。'
)


def page5_content(d):
    """Copy the reference columns verbatim; edit only the assessments and summary."""
    from pptx.oxml.ns import qn

    bottom = 0
    for original in Presentation(REF).slides[4].shapes:
        if not original.has_text_frame:
            continue
        heading = original.text_frame.paragraphs[0].text
        if heading not in PAGE5_ASSESSMENTS:
            continue
        element = copy.deepcopy(original._element)
        element.find(qn('p:nvSpPr')).find(qn('p:cNvPr')).set(
            'id', str(d.slide.shapes._next_shape_id))
        d.slide.shapes._spTree.insert_element_before(element, 'p:extLst')
        shape = d.slide.shapes[-1]
        for paragraph, body in zip(shape.text_frame.paragraphs[1:3],
                                   PAGE5_ASSESSMENTS[heading]):
            # Keep the original bold label and paragraph formatting.
            body_run = copy.deepcopy(paragraph.runs[1]._r)
            body_run.find(qn('a:t')).text = body
            for run in list(paragraph.runs)[1:]:
                paragraph._p.remove(run._r)
            paragraph._p.insert(2, body_run)

        # Render the copied rich text with the preview's embedded CJK fonts.
        # The PPTX retains the original editable runs, including bold years.
        x = shape.left / 914400
        y = (shape.top + shape.text_frame.margin_top) / 914400
        for paragraph in shape.text_frame.paragraphs:
            props = paragraph._p.find(qn('a:pPr'))
            indent = int(props.get('marL', '0')) / 914400
            width = shape.width / 914400 - indent
            y += (paragraph.space_before or 0) / 914400
            lines, line, used = [], [], 0
            size = 24
            for run in paragraph.runs:
                role = 'bold' if run.font.bold else 'body'
                for token in re.findall(r'[A-Za-z0-9_./–-]+|\s+|.', run.text):
                    length = FONTS[role].text_length(token, fontsize=size)
                    if line and used + length > width * 72:
                        lines.append(line)
                        line, used = [], 0
                        token = token.lstrip()
                        length = FONTS[role].text_length(token, fontsize=size)
                    if token:
                        line.append((token, role))
                        used += length
            if line:
                lines.append(line)
            if props.find(qn('a:buChar')) is not None:
                d.page.draw_circle(((x + .10) * 72, y * 72 + size * .53),
                                   3, color=rgb(INK), fill=rgb(INK))
            leading = paragraph.line_spacing or 1
            for line in lines:
                xx = (x + indent) * 72
                for token, role in line:
                    fontname = getattr(d, 'pdf_font_prefix', '') + role
                    d.page.insert_text((xx, y * 72 + size * .91), token,
                                       fontsize=size, fontname=fontname,
                                       color=rgb(INK), overlay=True)
                    xx += FONTS[role].text_length(token, fontsize=size)
                y += size * leading / 72
            y += (paragraph.space_after or 0) / 914400
        bottom = max(bottom, y)
        d.record['visible_text'].append(shape.text)
    if bottom > 12.1:
        d.overflows.append({'page': len(d.meta), 'column_bottom': bottom,
                            'summary_top': 12.15})
    d.text(PAGE5_SUMMARY, 1.95, 12.15, 23.1, 1.35, 30, color=RED,
           leading=1.3, name='研究现状总结')
    return bottom


PAGE7_SOURCE = (
    '论文 §1.1、§3.1、§3.3；PPT 参考文献 [2]（对应论文参考文献 [41]），'
    '§II-A、§II-C、§III-D、§IV：https://arxiv.org/html/2606.21451v1'
)
PAGE7_TALKING_POINTS = (
    'Krishnamurthy 等通过变异检测反馈修订验证环境中的断言、假设和辅助逻辑，'
    '并将失败反例生成为因果解释。该文主动检查弱断言，不能表述为它仅凭 PASS 验收。'
    '§III-D 报告初始提示下的故障机制误判，改进提示后仍有两个困难案例需要额外提示；'
    '因此反例归因依赖提示信息，不能仅凭自然语言解释确认失败根因。'
    '§II-A 的变异检测评估对选定变异、当前环境与证明深度下的缺陷检出能力；'
    '它并不等同于恢复后断言与独立规格之间的双向语义等价证明。'
    '这一语义保障缺口是基于该方法验收机制的分析，并非原文报告了语义弱化实验。'
    '随后解释这两项不足的后果：如果没有办法正确区分 RTL 错误与断言错误，'
    '就会误改正确断言、掩盖 RTL 缺陷；'
    '而恢复结果缺少语义等价保障，可能弱化或改变检查义务，'
    '使验证通过但偏离原验证义务。最后引出形式通过、规格语义等价、验证边界保持三个属性。'
    '图 3 使用自行构造的四位数据示例，不代表所引论文的实验结果。'
    '两个子图的共同规格为输出数据等于上一拍的输入数据。'
    '上图上一拍输入为 5，应输出 5，但 RTL 错写成始终输出 2；原断言正确且失败。'
    '若将其误判为断言错误并改成输出等于 2，验证虽通过，错误输出仍在。'
    '下图 RTL 正确，但原断言误用了上两拍的输入；上一拍输入 0101，上两拍输入 1001。'
    '若恢复候选将延迟改回上一拍、却仅比较编号最低位，候选可在正确 RTL 上证明通过，'
    '却不等价于完整编号比较。'
    '图中使用四位信号 din、dout 的 RTL/SVA 片段，错误 RTL 为每拍 dout <= 4\'d2。'
    '完整性质比较 dout == $past(din)，误改后只检查 dout == 4\'d2。'
    '下图对照 dout == $past(din) 与 dout[0] == $past(din[0]) 两个检查条件。'
    'SVA 显式采用 @(posedge clk)，共同使用 1\'b1 |=> 延后到有上一拍采样后检查；'
    '示例省略复位，只展示进入正常检查阶段后的核心 RTL 与性质。'
    '原断言的周期错误留在讲述说明中，不与检查位数变化混为一项。'
    '用两行可编辑位图突出高三位被删除、最低位仍被检查。输入 0101、输出 1101 时，'
    '完整比较应失败，但只比较最低位会通过。'
    '该对照说明性质弱化可能遗漏高位错误，并不声称变异检测完全无效。'
)


def page7_text(d):
    d.text('失败根因难以准确区分，恢复结果缺少语义保障',
           1.1,2.23,13.5,.9,34,color='0070C0',bold=True)
    body_start = len(d.slide.shapes)
    items = [
        '已有研究通过形式反馈改进断言。例如，Krishnamurthy 等 [2] 利用变异检测反馈修订验证环境，并解释失败反例；但仍难准确区分 RTL 错误与断言错误，且变异检测不能保证恢复后的断言与原规格语义等价。',
        ('如图3所示，如果没有办法正确区分 RTL 错误与断言错误，就会误改正确断言、掩盖 RTL 缺陷；而恢复结果缺少语义等价保障，可能弱化或改变检查义务，使验证通过但偏离原验证义务。',RED),
        '为了正确区分失败根因和保证恢复后的语义等价，需要保证验证恢复满足以下三个属性：',
        '· 形式通过：候选断言在当前 RTL、原有时钟、复位和基础环境下通过形式证明。',
        '· 规格语义等价：在原检查路径中，候选与独立规格双向等价，不弱化也不强化原义务。',
        '· 验证边界保持：仅修改错误表达式，保留目标身份、模块绑定、触发条件、时钟、复位、基础环境及其他性质。'
    ]
    body_y = d.paragraphs(items[:1],x=1.1,y=3.42,w=13.0,size=30,gap=.20,leading=1.23)
    body_y = d.paragraphs(items[1:2],x=1.1,y=body_y,w=13.2,size=30,gap=.20,leading=1.23)
    end_y = d.paragraphs(items[2:],x=1.1,y=body_y,w=12.8,size=30,gap=.20,leading=1.23)
    # Keep the introduction and consequences as single PowerPoint paragraphs,
    # using soft line breaks for the same wrapping as the PDF preview.
    for index in (body_start, body_start + 1):
        frame = d.slide.shapes[index].text_frame
        first = frame.paragraphs[0]
        for paragraph in list(frame.paragraphs)[1:]:
            first.add_line_break()
            for run in paragraph.runs:
                first._p.append(copy.deepcopy(run._r))
            frame._txBody.remove(paragraph._p)
    return end_y


def page7_diagrams(d):
    """Editable RTL/SVA snippets and a bit-level weakening example."""
    first_shape = len(d.slide.shapes)
    code_file = '/usr/share/fonts/truetype/liberation2/LiberationMono-Regular.ttf'
    FONTS['code'] = fitz.Font(fontfile=code_file)
    d.page.insert_font(fontname=getattr(d,'pdf_font_prefix','')+'code',fontfile=code_file)

    def box(text, x, y, w, h, fill, size=22, color=INK, bold=False):
        d.rect(x, y, w, h, fill=fill, line='BAC3CB', width=.8)
        lines = wrap(text, w-.28, size, 'bold' if bold else 'body')
        text_h = len(lines)*size*1.18/72
        d.text('\n'.join(lines), x+.12, y+(h-text_h)/2, w-.24,
               text_h+.06, size, color=color, bold=bold, align='center',
               leading=1.18, margin=0, nowrap=True)

    def code(text,x,y,w,h,fill,size=20,color=INK):
        """No automatic code wrapping; identical monospaced metrics in PDF."""
        if fill:
            d.rect(x,y,w,h,fill=fill,line='BAC3CB',width=.8)
        lines=text.split('\n');leading=1.14
        required=len(lines)*size*leading/72
        if required>h or any(FONTS['code'].text_length(line,fontsize=size)>(w-.24)*72 for line in lines):
            d.overflows.append({'page':7,'code':text,'height':h,'required':required})
        top=y+(h-required)/2
        shape=d.slide.shapes.add_textbox(emu(x+.12),emu(top),emu(w-.24),emu(required+.04))
        shape.name='RTL_SVA代码'
        tf=shape.text_frame;tf.clear();tf.word_wrap=False
        tf.margin_left=tf.margin_right=tf.margin_top=tf.margin_bottom=0
        for i,line in enumerate(lines):
            p=tf.paragraphs[0] if i==0 else tf.add_paragraph()
            p.line_spacing=Pt(size*leading);p.space_before=p.space_after=Pt(0)
            run=p.add_run();run.text=line;run.font.name='Courier New';run.font.size=Pt(size)
            run.font.color.rgb=RGBColor.from_string(color)
        d.pdf_text(text,x+.12,top,w-.24,required+.04,size,'code',color,'left',leading)
        d.record['visible_text'].append(text)

    example_x, example_w, example_h = 19.55, 5.1, 1.35
    label_x, label_w = 15.15, 4.35
    d.rect(14.8,3.28,10.45,4.64,fill='F8F9FA',line='D1D7DD')
    d.text('根因区分错误：RTL 有错，却改了正确的 SVA',
           15.0,3.45,10.0,.5,25,color=WINE,bold=True,margin=0,leading=1.18)
    d.text('错误RTL',label_x,4.525,label_w,.40,23,color=RED,
           align='left',margin=0,leading=1.18)
    code("din = 4'd5;\nalways_ff @(posedge clk)\n  dout <= 4'd2;",
         example_x,4.05,example_w,example_h,PALE,size=21,color=RED)

    code("assert property (\n  @(posedge clk) 1'b1 |=>\n  dout == $past(din));",
         15.1,5.72,4.7,1.45,'E7E6E6',size=19.5)
    code("assert property (\n  @(posedge clk) 1'b1 |=>\n  dout == 4'd2);",
         20.3,5.72,4.7,1.45,PINK_PALE,size=19.5,color=RED)
    d.line(19.8,6.445,20.3,6.445,color=GRAY,width=1.1,arrow=True)

    d.rect(14.8,8.08,10.45,4.40,fill='F8F9FA',line='D1D7DD')
    d.text('语义不等价：完整 4 位比较，被改成只查 bit 0',
           15.0,8.25,10.0,.5,25,color=WINE,bold=True,margin=0,leading=1.18)
    d.text('4位检查收窄为1位，\n错误被掩盖',
           label_x,9.185,label_w,.88,23,color=RED,align='left',margin=0,leading=1.18)

    # Keep the two sampled-value rows together below the (b) title.
    d.rect(example_x,8.95,example_w,example_h,fill=PALE,line='BAC3CB',width=.8,
           name='逐位对照背景框')
    for label, bits, y in [('输入','0101',9.10),('输出','1101',9.69)]:
        code('$past(din)' if label=='输入' else 'dout',example_x,y,2.36,.43,None,size=19)
        for i, bit in enumerate(bits):
            is_low = i==3
            fill = GREEN_PALE if is_low else 'E8EBEF'
            color = RED if label=='输出' and i==0 else INK
            box(bit,22.12+i*.58,y,.50,.43,fill,size=23,color=color,bold=True)

    code("assert property (\n  @(posedge clk) 1'b1 |=>\n  dout == $past(din));",
         15.1,10.75,4.7,1.35,'E7E6E6',size=19.5)
    code("assert property (\n  @(posedge clk) 1'b1 |=>\n  dout[0]==$past(din[0]));",
         20.3,10.75,4.7,1.35,PINK_PALE,size=19.5,color=RED)
    d.line(19.8,11.425,20.3,11.425,color=GRAY,width=1.1,arrow=True)
    d.caption('图 3  错误修改断言的两个例子（示意）',14.8,12.65,10.45)

    for index, shape in enumerate(list(d.slide.shapes)[first_shape:]):
        shape.name = f'第7页案例_{index:02d}_{shape.name}'


PAGE8_SOURCE = (
    '论文 §1.1、§4.1、§4.2.2–§4.2.4、§4.4；图 4 取自 PosEntry 的 a_hic_03854 计数器目标；'
    'PPT 参考文献 [3]（对应论文参考文献 [48]）'
    'Large Lemma Miners，§III、§IV、§V、§VI-E：https://arxiv.org/html/2511.02521v1'
)
PAGE8_TALKING_POINTS = (
    'Large Lemma Miners 由 LLM 提出候选引理，由形式工具检查它们与原目标能否共同构成归纳证明。'
    '该文已联合检验辅助引理与原目标，不能将只证明辅助关系的风险说成其已知缺陷。'
    '§VI-E 的评估筛除了存在反例的性质，保留本身成立但难以直接归纳证明的任务；'
    '本文据此将研究缺口限定为需要新增环境契约才能成立的目标及其结果验收。'
    '红字段落讨论扩展到环境契约场景后的风险，并非声称该文已误报条件证明：'
    '若新增环境约束未被明确记录，排除反例后的条件成立可能被误解为原环境下成立。'
    '原目标保持、新增前提可核验、结果边界明确三个要求依次说明目标、前提和结论的验收。'
    '新增辅助关系应与原目标联合证明；环境契约需记录来源与内容，并检查活动可达性。'
    '活动可达性用于排除空洞约束，不等同于证明集成环境一定履行该契约。'
    '右侧图 4 使用论文及交付包中的真实 PosEntry 目标 a_hic_03854，'
    '将原监视器对 _GEN_39 的断言按两态正常路径规范化为 to_cnt_1 < 23\'d10000，'
    '时钟、复位条件和检查义务保持；RTL 代码是该计数器更新分支的等义摘录。'
    '锁持续保持时，计数器可从零达到 10000，违反原目标；原 PDR 为 TIMEOUT，'
    '图中“存在反例”描述论文已复核的可达状态，而非声称该次 PDR 直接返回 FAIL。'
    '新增的 age 是独立活动监视器 env_to_cnt_1_age 的图内简称，'
    '其复位、锁活动增一与活动解除清零逻辑沿用论文 §4.2.3。'
    '环境 assume 限制 age < 10000，辅助 assert 证明 to_cnt_1 == age；'
    '原目标与辅助关系联合验证，在 B=10000 时 Yices 和 ABC PDR 均 PASS。'
    '结果来自交付包 03_全部结果汇总/sby_experiments/stage_b_posentry/contract_sweep/results.json，'
    '而非仅根据摘录代码生成新的实验统计。只有明确采用该环境约束才可报告条件证明，'
    '不得解释为原环境下无条件成立。'
)


def page8_text(d):
    d.text('证明结果的成立条件与适用范围不清',
           1.1,2.23,13.3,.9,34,color='0070C0',bold=True)
    first_shape = len(d.slide.shapes)
    items = [
        '已有研究通过辅助引理推进证明。例如，Large Lemma Miners [3] 由 LLM 生成候选引理，再用形式工具检验其与原目标能否构成归纳证明；但其选取的是原目标本身成立的任务，未覆盖需要新增环境约束才能成立的情形。',
        ('如图4所示，加上新的环境限制后，一些原本会让断言失败的情况被排除，验证因此可能通过。如果没有说清楚原有性质是因为新增了环境约束而通过验证，就容易把“新增环境限制后成立”误认为“原环境也成立”，夸大证明结果。',RED),
        '为了保证证明增强仍在验证原目标，并明确证明结果成立的条件，需要满足以下三个要求：',
        '· 原目标保持：保留原断言的表达式、目标身份、时钟和复位条件，避免增强过程中改写原检查义务。',
        '· 新增前提可核验：辅助关系与原目标联合证明；新增环境契约明确记录来源和内容，并检查相关活动仍然可达。',
        '· 结果边界明确：区分原环境证明、环境契约下的条件证明与仍未闭合，说明结论依赖哪些附加条件。'
    ]
    body_y = d.paragraphs(items[:1],x=1.1,y=3.42,w=13.1,size=30,gap=.10,leading=1.18)
    end_y = d.paragraphs(items[1:],x=1.1,y=body_y,w=13.0,size=30,gap=.10,leading=1.18)
    for index in range(first_shape,first_shape+3):
        frame=d.slide.shapes[index].text_frame
        first=frame.paragraphs[0]
        for paragraph in list(frame.paragraphs)[1:]:
            first.add_line_break()
            for run in paragraph.runs:
                first._p.append(copy.deepcopy(run._r))
            frame._txBody.remove(paragraph._p)
    return end_y


def page8_diagrams(d):
    """The actual PosEntry counter target before and after an environment bound."""
    first_shape = len(d.slide.shapes)
    font_file = '/usr/share/fonts/truetype/liberation2/LiberationMono-Regular.ttf'
    FONTS['code'] = fitz.Font(fontfile=font_file)
    d.page.insert_font(fontname=getattr(d,'pdf_font_prefix','')+'code',fontfile=font_file)

    def code(text,x,y,w,h,fill,size=20,color=INK):
        d.rect(x,y,w,h,fill=fill,line='BAC3CB',width=.8)
        lines=text.split('\n');leading=1.14
        required=len(lines)*size*leading/72
        if required>h or any(FONTS['code'].text_length(line,fontsize=size)>(w-.24)*72 for line in lines):
            d.overflows.append({'page':8,'code':text,'height':h,'required':required})
        top=y+(h-required)/2
        shape=d.slide.shapes.add_textbox(emu(x+.12),emu(top),emu(w-.24),emu(required+.04))
        shape.name='RTL_SVA代码'
        frame=shape.text_frame;frame.clear();frame.word_wrap=False
        frame.margin_left=frame.margin_right=frame.margin_top=frame.margin_bottom=0
        for index,line in enumerate(lines):
            p=frame.paragraphs[0] if index==0 else frame.add_paragraph()
            p.line_spacing=Pt(size*leading);p.space_before=p.space_after=Pt(0)
            run=p.add_run();run.text=line;run.font.name='Courier New';run.font.size=Pt(size)
            run.font.color.rgb=RGBColor.from_string(color)
        d.pdf_text(text,x+.12,top,w-.24,required+.04,size,'code',color,'left',leading)
        d.record['visible_text'].append(text)

    d.rect(14.8,2.60,10.45,9.95,fill='F8F9FA',line='D1D7DD')
    d.text('PosEntry：锁等待计数器',15.0,2.80,10.0,.5,27,
           color=WINE,bold=True,margin=0,leading=1.18)
    code("always @(posedge clock)\n  if (!(mes_g_lockSet && to_cnt_1[22]))\n    to_cnt_1 <= mes_g_lockSet ?\n                to_cnt_1 + 23'd1 : 23'd0;\n\na_hic_03854: assert property (\n  @(posedge clock) disable iff (reset)\n  to_cnt_1 < 23'd10000);",
         15.05,3.73,9.95,3.19,'E7E6E6',size=20)
    d.text('原环境：锁可以一直不释放',15.05,7.99,4.7,.40,22,
           color=WINE,margin=0,leading=1.18)
    d.text('加入环境约束与辅助关系',20.3,7.99,4.7,.40,22,
           color=WINE,margin=0,leading=1.18)
    code("mes_g_lockSet = 1'b1;",15.05,8.51,4.7,.65,PALE,size=19.5)
    code("always @(posedge clock)\n  if (!reset) begin\n    assume(age < 23'd10000);\n    assert(to_cnt_1 == age);\n  end",
         20.3,8.66,4.7,1.80,'E7E6E6',size=18.5)
    d.text('存在反例',15.05,10.98,4.7,.45,26,color=RED,
           bold=True,align='center',margin=0,leading=1.18)
    d.text('PASS（条件证明）',20.3,10.98,4.7,.45,24,color='42795A',
           bold=True,align='center',margin=0,leading=1.18)
    conclusion='条件 PASS ≠ 原环境下成立'
    text_width=FONTS['body'].text_length(conclusion,fontsize=25)
    highlight_x=15.05*72+(9.95*72-text_width)/2
    d.page.draw_rect(fitz.Rect(highlight_x,11.89*72,
                              highlight_x+text_width,11.89*72+25*1.18),
                     color=None,fill=rgb('FFFF00'),overlay=True)
    highlighted=d.text(conclusion,15.05,11.89,9.95,.45,25,
                       color=RED,align='center',margin=0,leading=1.18)
    for paragraph in highlighted.text_frame.paragraphs:
        for run in paragraph.runs:
            highlight=OxmlElement('a:highlight')
            fill=OxmlElement('a:srgbClr');fill.set('val','FFFF00');highlight.append(fill)
            run._r.get_or_add_rPr().insert_element_before(highlight,'a:latin','a:ea')
    d.caption('图 4  PosEntry 原目标与条件证明（代码摘录）',14.8,12.72,10.45)
    for index,shape in enumerate(list(d.slide.shapes)[first_shape:]):
        shape.name=f'第8页案例_{index:02d}_{shape.name}'


PAGE9_SOURCE = 'PPT 第6–8页的最新研究不足；论文 §1.1、§1.3、§3.1–§3.3、§4.1–§4.2'
PAGE9_TALKING_POINTS = (
    '本页逐项归纳第6–8页的最新不足，不再列出两项研究方向方框或共用基础小字。'
    '问题一强调名称匹配不足以稳定确定字段、延迟、通道与触发条件，'
    '应结合规格与实际驱动关系建立对应。'
    '问题二同时包含RTL错误与断言错误的根因区分、以及恢复后的语义保障，'
    '恢复验收包括形式通过、规格语义等价、验证边界保持，避免误改正确断言或丢失检查义务。'
    '问题三强调新增环境约束可能排除原反例，应说明新增约束的来源和内容，'
    '区分原环境证明、附加约束下的条件证明与仍未闭合，不能把条件PASS解释为原环境下成立。'
)
PAGE9_PROBLEMS = [
    ('问题一：规格义务与实现信号之间缺少稳定对应。',
     '仅凭名称匹配容易引用错误的字段、周期或通道。需要结合规格与实际驱动关系，明确字段、延迟、通道和触发条件。'),
    ('问题二：失败根因难以准确区分，恢复结果缺少语义保障。',
     '根因误判可能误改正确断言、掩盖 RTL 缺陷；恢复后的断言也可能丢失原检查义务。需要区分失败根因，并联合检查形式通过、规格语义等价与验证边界保持。'),
    ('问题三：证明结果的成立条件与适用范围不清。',
     '新增环境约束可能排除原有反例，使断言通过。需要说明新增约束的来源和内容，明确区分原环境证明、附加约束下的条件证明与仍未闭合。'),
]


def page9_text(d):
    end_y = 0
    for y, (heading, body) in zip((2.55,6.0,9.45), PAGE9_PROBLEMS):
        d.text(heading,1.1,y,24.1,.85,35,color=RED,leading=1.25)
        shape_index = len(d.slide.shapes)
        end_y = d.paragraphs([body],x=1.1,y=y+1.10,w=24.1,
                             size=33,gap=.20,leading=1.35)
        frame=d.slide.shapes[shape_index].text_frame
        first=frame.paragraphs[0]
        for paragraph in list(frame.paragraphs)[1:]:
            first.add_line_break()
            for run in paragraph.runs:
                first._p.append(copy.deepcopy(run._r))
            frame._txBody.remove(paragraph._p)
    return end_y


def divider(d,template,part,label):
    d.start(template,source='沿用参考 PPT 章节过渡页',talking='进入本部分，先说明本部分回答的问题。')
    d.remove_text()
    d.text(f'Part {part:02}',9.81,4.67,6.40,1.60,85.3,font='title',color=WINE,align='center',leading=1.10,margin=0)
    d.text(label,8.45,6.52,9.0,1.0,49.7,font='title',color=WINE,align='center',leading=1.10,margin=0)
    d.record['title']=label
    d.finish_slide()


def page6_roundrect(d, x, y, w, h, fill, line=None, radius=.10):
    shape=d.slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE,emu(x),emu(y),emu(w),emu(h))
    shape.name='图 2 圆角框'
    shape.adjustments[0]=radius
    shape.fill.solid();shape.fill.fore_color.rgb=RGBColor.from_string(fill)
    if line:
        shape.line.color.rgb=RGBColor.from_string(line);shape.line.width=Pt(.8)
    else:
        shape.line.fill.background()
    d.page.draw_rect(fitz.Rect(x*72,y*72,(x+w)*72,(y+h)*72),
                    fill=rgb(fill),color=rgb(line) if line else None,width=.8,radius=radius)
    return shape


def page6_content(d):
    d.paragraphs([
        '现有研究中，多数方法采用名称匹配关联规格与 RTL 信号。例如，AssertionForge [1] 采用精确／模糊名称匹配，利用缩写和编辑距离建立对应关系。但信号名称不能完整反映字段来源、流水延迟和通道信息，因此若仅凭名称相似性进行绑定，容易导致对应关系歧义。',
        ('如表1所示，当同宽字段、不同流水级或 通道 的信号名称相似时，仅凭名称进行匹配，容易建立错误的规格义务与实现信号对应关系，使断言引用错误的字段、周期或通道。',RED),
        '想要建立明确的对应关系，应检查候选信号的四个属性：',
        '· 字段：要验证的数据含义及来源，如事务标识或操作码。',
        '· 延迟：输入采样到被检查输出之间相隔的时钟周期数。',
        '· 通道：向量字段对应的通道或索引，保证比较同一通道。',
        '· 触发条件：决定何时进行性质检查的条件，例如有效位、握手条件或复位状态。'
    ],x=1.1,y=3.42,w=12.8,size=30,gap=.17,leading=1.23)
    # A shared input and orthogonal fork avoid suggesting a one-to-one link
    # from either input to one particular matching method.
    page6_roundrect(d,14.65,2.60,10.55,.92,'EEF3F7','CCD6DF',.13)
    d.text('行为规格',15.20,2.81,3.75,.58,29,color='354B64',bold=True,align='center',margin=0)
    d.text('＋',19.49,2.82,.85,.55,27,color='8395A4',align='center',margin=0)
    d.text('RTL 信号',20.88,2.81,3.75,.58,29,color='354B64',bold=True,align='center',margin=0)
    d.line(19.925,3.52,19.925,3.87,color='8395A4',width=1.4)
    d.line(17.15,3.87,22.70,3.87,color='8395A4',width=1.4)
    d.line(17.15,3.87,17.15,4.18,color='8395A4',width=1.4,arrow=True)
    d.line(22.70,3.87,22.70,4.18,color='8395A4',width=1.4,arrow=True)
    page6_roundrect(d,14.65,4.18,5.00,2.62,'FCF3F6','E7CED8',.075)
    page6_roundrect(d,20.20,4.18,5.00,2.62,'EFF7F3','C8DFD4',.075)
    d.text('仅按名称匹配',14.95,4.47,4.40,.60,28,color=WINE,bold=True,align='center',margin=0)
    d.text('规格＋驱动链',20.50,4.47,4.40,.60,28,color='286B53',bold=True,align='center',margin=0)
    xx=20.445
    for label,ww in [('字段',.85),('延迟',.85),('通道',.95),('触发条件',1.50)]:
        page6_roundrect(d,xx,5.22,ww,.58,'DCEDE4',None,.12)
        d.text(label,xx,5.33,ww,.42,20,color='286B53',align='center',margin=0)
        xx+=ww+.12
    page6_roundrect(d,14.91,6.06,4.48,.49,'FFFFFF',None,.12)
    page6_roundrect(d,20.46,6.06,4.48,.49,'FFFFFF',None,.12)
    d.text('对应关系可能有歧义',14.91,6.12,4.48,.45,23,color=WINE,bold=True,align='center',margin=0)
    d.text('建立可验证的对应关系',20.46,6.12,4.48,.45,23,color='286B53',bold=True,align='center',margin=0)
    d.caption('图 2  规格与 RTL 信号的两种对应方式',14.5,7.03,11.0)

    # Keep the example table independent of Figure 2.
    d.line(14.65,7.75,25.20,7.75,color='E0E4E8',width=.7)
    page6_roundrect(d,14.65,8.48,10.55,.84,'EEF3F7','CCD6DF',.10)
    d.text('一个歧义引发的匹配错误的例子',14.90,8.67,10.05,.62,26,color='354B64',bold=True,margin=0,name='表格示例标题')
    table_x,table_y,row_h=14.65,9.50,.70
    for row,fill in [(0,'EEF3F7'),(2,'F8FAFB'),(3,'EFF7F3')]:
        d.rect(table_x,table_y+row*row_h,10.55,row_h,fill=fill,line=None,name='示例表底色')
    shape=d.table(['候选信号','追溯后的实际含义','是否匹配'],[
        ['txn_id_d2[1]','1 号通道、2 周期前的事务编号','周期不对'],
        ['txn_id_d3[0]','0 号通道、3 周期前的事务编号','通道不对'],
        ['txn_id_d3[1]','1 号通道、3 周期前的事务编号','匹配'],
    ],table_x,table_y,[2.85,5.20,2.50],row_h=row_h,size=22,
       aligns=['left','left','center'],emph=lambda row,col: col==2 and row<2)
    for row,fill in [(0,'EEF3F7'),(2,'F8FAFB'),(3,'EFF7F3')]:
        for cell in shape.table.rows[row].cells:
            cell.fill.fore_color.rgb=RGBColor.from_string(fill)
    d.caption('表 1  候选信号与规格义务对照',14.5,12.57,11.0)


def build_front(d):
    # 1 — original cover artwork, position and typography.
    d.start(1,source='论文封面；参考 PPT 第 1 页',talking='介绍论文题目、姓名和导师。全文围绕断言恢复与证明增强两项工作展开。')
    d.remove_text()
    d.text('大语言模型辅助的形式化验证\n恢复与证明增强方法研究',1.52,6.13,22.86,2.18,66,font='title',color=WINE,align='center',leading=1.12,margin=0)
    for yy,tx in [(8.70,'姓名    韦境'),(9.25,'学号    2410103055'),(9.80,'导师    蔡晔')]:
        d.text(tx,11.04,yy,6.4,.52,26.8,font='caption',leading=1.12,margin=0)
    d.record['title']='论文封面';d.finish_slide()

    # 2 — original contents page, including the photograph and numbered circles.
    d.start(2,source='参考 PPT 第 2 页',talking='按研究背景与现状、研究内容、实验结果、取得成果四部分介绍。')
    d.remove_text()
    d.text('目录',6.84,6.46,3.33,1.07,56.9,font='title',color='FFFFFF',align='center',leading=1.12,margin=0)
    d.text('CONTENTS',6.88,7.83,3.33,.67,35.6,color='FFFFFF',align='center',leading=1.12,margin=0)
    for i,(yy,label) in enumerate([(3.536,'研究背景与现状'),(5.814,'研究内容'),(8.073,'实验结果'),(10.201,'取得成果')],1):
        d.text(str(i),13.597,yy-.08,1.348,.94,49.7,font='title',color='FFFFFF',align='center',leading=1.12,margin=0)
        d.text(label,15.576,yy,9.8,.86,42.65,font='title',color=WINE,leading=1.12,margin=0)
    d.record['title']='目录';d.finish_slide()

    divider(d,3,1,'研究背景与现状')

    d.start(4,'1.1 研究背景','论文 §1.1、§2.1–2.3；图 2.1',
            '复杂硬件的错误可能只在特定事务次序、背压和长时序下发生。形式工具给出结果，但结果本身不足以决定修改对象或证明条件。')
    d.paragraphs([
        '复杂 RTL 中的并发、流水与背压，使错误可能仅在特定输入组合或长时间活动后出现。',
        '形式验证以状态转移模型检查性质，能够分析仿真难以枚举的执行路径。',
        ('FAIL 需要区分性质建模错误与真实设计错误；UNKNOWN / TIMEOUT 需要区分求解困难与目标实际不成立。',RED),
        '大语言模型可辅助理解规格与代码、生成局部候选，但候选的正确性仍需独立形式工具验收。'
    ],size=32,gap=.20)
    xs=[1.45,6.65,11.85,17.05]
    labs=['RTL、规格与 SVA','前端展开与形式模型','BMC / 归纳 / PDR','证明、反例或未闭合']
    for xx,lab in zip(xs,labs):d.node(lab,xx,9.55,4.25,1.45,size=27)
    for xx in xs[:-1]:d.line(xx+4.25,10.28,xx+5.2,10.28,arrow=True)
    d.text('共同目标：使生成动作、验证依据与原始验证目标保持一致。',2.1,11.75,22.4,.90,34,color=WINE,align='center')
    d.caption('图 1  形式验证流程与结果类型（依据论文图 2.1 重绘）',2.0,13.03,22.8);d.finish_slide()

    d.start(5,'1.2 研究现状',PAGE5_SOURCE,PAGE5_TALKING_POINTS)
    page5_content(d);d.finish_slide()

    d.start(6,'1.3.1 现有研究的不足（一）',
            '论文 §1.1、§2.4.2、§3.2；PPT 参考文献 [1]（对应论文参考文献 [12]）AssertionForge，附录 A-D（Fuzzy Signal Name Matching）：https://arxiv.org/html/2503.19174v1#A1.SS4',
            '正文按作者指定使用“多数方法”；当前已核对的 AssertionForge 引文用于支撑具体匹配方法，不构成方法数量占比的统计依据。AssertionForge 附录 A-D 明确采用精确与模糊名称匹配，结合缩写、大小写及编辑距离；原文举例将 transmit data valid 对应到 tx_data_valid。完整框架同时使用知识图谱和 RTL 结构，此处只说明其名称匹配环节，不将整个方法概括为只凭名称。名称相似可能带来歧义属于本页的方法分析，不表示原论文报告了该示例的错误。随后解释字段、延迟、通道 和触发条件。')
    d.text('规格义务与实现信号之间缺少稳定对应',1.1,2.23,13.2,.9,34,color='0070C0',bold=True)
    page6_content(d)
    d.text('\n'.join(wrap_reference(REFERENCES[0]['entry'],22.22,20)),2.2,13.25,22.3,1.15,20,
           color=GRAY,leading=1.18,name='完整参考文献',nowrap=True)
    d.finish_slide()

    d.start(7,'1.3.2 现有研究的不足（二）',PAGE7_SOURCE,PAGE7_TALKING_POINTS)
    page7_text(d)
    page7_diagrams(d)
    d.text('\n'.join(wrap_reference(REFERENCES[1]['entry'],22.22,20)),2.2,13.25,22.3,1.15,20,
           color=GRAY,leading=1.18,name='完整参考文献',nowrap=True)
    d.finish_slide()

    d.start(8,'1.3.3 现有研究的不足（三）',PAGE8_SOURCE,PAGE8_TALKING_POINTS)
    page8_text(d)
    page8_diagrams(d)
    d.text('\n'.join(wrap_reference(REFERENCES[2]['entry'],22.22,20)),2.2,13.45,22.3,.95,20,
           color=GRAY,leading=1.18,name='完整参考文献',nowrap=True)
    d.finish_slide()

    d.start(9,'1.4 研究问题总结',PAGE9_SOURCE,PAGE9_TALKING_POINTS)
    page9_text(d)
    d.finish_slide()


def build_methods(d):
    divider(d,10,2,'研究内容')

    d.start(11,'2.0 研究内容概览','论文 §1.3、§3、§4',
            '本文的两项创新都由外部形式工具约束生成过程。恢复允许局部改写错误性质；证明增强保持原始断言不变。')
    d.text('研究一：规格语义与驱动链约束的断言恢复',1.15,2.5,24.0,1.0,38,color=WINE,bold=True)
    d.paragraphs([
        '融合独立规格义务、目标局部驱动链与形式反馈，生成局部断言候选。',
        ('以形式证明、路径内双向等价和目标保持联合验收，区分性质错误与 RTL 错误。',RED)
    ],x=1.4,y=3.75,w=23.5,size=33,gap=.28)
    d.text('研究二：原目标保持的受限证明工件生成与验证增强',1.15,7.0,24.0,1.0,38,color=WINE,bold=True)
    d.paragraphs([
        '先进行引擎复验和反例分析，再在有限动作空间生成环境契约与辅助关系。',
        ('冻结原始断言，以双引擎证明、活动可达性和边界扫描验证工件及其条件。',RED)
    ],x=1.4,y=8.3,w=23.5,size=33,gap=.28)
    d.text('共同基础：独立验收 + 目标保护 + 可追溯证据',2.1,12.1,22.3,.95,35,align='center',color=WINE)
    d.finish_slide()

    d.start(12,'2.0 研究总体框架','论文图 2.2；§3.1、§4.1、§4.5',
            '从同一目标的原始状态进入分流。性质错误走恢复分支，未闭合目标走证明增强分支，RTL 错误保留性质及反例。最终结论由独立工具和证据账本共同记录。')
    d.node('独立规格义务',1.5,2.5,5.2,1.2,fill=PALE,size=29)
    d.node('RTL / SVA / 局部驱动链',1.5,4.3,5.2,1.2,size=28)
    d.node('原始目标、日志与反例',1.5,6.1,5.2,1.2,size=28)
    for yy in [3.1,4.9,6.7]:d.line(6.7,yy,8.1,4.9,arrow=True)
    d.node('状态归一化\n错误归因与任务分流',8.1,3.8,6.4,2.2,fill=PALE,size=30)
    d.line(14.5,4.3,16.0,3.6,arrow=True)
    d.line(14.5,5.45,16.0,7.0,arrow=True)
    d.node('性质错误 → 断言恢复\n规格 + 驱动链 + 形式反馈',16.0,2.6,9.0,2.0,fill=GREEN_PALE,size=29)
    d.node('未闭合 → 证明增强\n冻结原目标 + 受限证明工件',16.0,6.0,9.0,2.0,fill=BLUE_PALE,size=29)
    d.text('RTL 错误：保留性质并报告反例',7.8,7.65,7.6,1.4,29,color=RED,align='center')
    d.line(20.5,4.6,20.5,5.3,arrow=True)
    d.node('形式证明 · 语义等价 · 保持审计',16.0,4.85,9.0,.9,fill=PALE,size=26)
    d.line(20.5,8.0,20.5,8.6,arrow=True)
    d.node('Yices / ABC PDR · 活动 cover · 边界检查',16.0,8.6,9.0,1.2,fill=PALE,size=25)
    d.node('目标级证据账本：原始状态、候选、修改、环境前提与最终结论',2.0,11.3,22.8,1.35,fill=BLUE_PALE,size=30)
    d.line(20.5,9.8,20.5,11.3,arrow=True)
    d.line(11.4,9.0,11.4,11.3,arrow=True)
    d.caption('图 5  证据驱动的验证恢复与证明增强总体框架',2.0,13.1,22.8);d.finish_slide()

    d.start(13,'2.1.1 断言恢复：目标与任务边界','论文 §3.1.1、§3.2、§3.3.1',
            '介绍恢复任务的输入和可修改对象。修复局部错误表达式，同时保持绑定、时钟、复位及基础环境不变。')
    d.paragraphs([
        ('目标：恢复错误断言所表达的规格义务，并保护用于发现 RTL 错误的正确性质。',RED),
        '已有做法：将失败断言、工具日志或 RTL 上下文交给模型，生成新的表达式。',
        '关键问题：候选可编译、可证明，不代表字段、周期、通道 与原规格一致。',
        '任务边界：仅修改目标局部表达式；模块绑定、时钟、复位、其他性质及基础环境保持不变。'
    ],x=1.1,y=2.25,w=24.1,size=33,gap=.30)
    d.node('输入证据\n失败目标 + 独立规格 + 驱动关系',1.6,9.4,7.1,1.9,size=29)
    d.node('允许动作\n选择字段、历史级、通道 或运算关系',9.6,9.4,7.1,1.9,fill=PALE,size=29)
    d.node('验收结果\n有效恢复 / RTL 错误 / 未恢复',17.6,9.4,7.1,1.9,fill=GREEN_PALE,size=29)
    d.line(8.7,10.35,9.6,10.35,arrow=True);d.line(16.7,10.35,17.6,10.35,arrow=True)
    d.caption('图 6  局部恢复任务的输入、动作与输出',1.5,12.4,23.3);d.finish_slide()

    d.start(14,'2.1.2 断言恢复：规格义务与驱动链','论文 §3.2；图 3.2、图 3.3',
            '规格描述观察量、字段、相对周期、通道和触发条件。TaskPipe 通过独立历史监视器保存参考值；别名场景则沿赋值关系恢复实际来源。')
    d.paragraphs([
        '规格关系组织为：观察量、来源字段、相对周期、向量通道和触发条件。',
        'TaskPipe 覆盖 32 个字段、75 bit 载荷，形成 64 条字段义务与 68 条去重语义义务。',
        ('驱动链记录组合赋值、寄存器延迟及位选择，在名称线索缺失时追溯字段来源。',RED)
    ],size=32,gap=.22)
    d.text('独立历史监视器：按周期建立参考值',1.5,6.15,23.3,.7,30,bold=True)
    d.node('输入字段',1.6,7.25,4.3,1.15,size=28)
    d.node('前周期历史值',7.4,7.25,5.0,1.15,fill=PALE,size=28)
    d.node('S3 字段\nFS1 检查',14.05,7.02,6.0,1.6,fill=GREEN_PALE,size=28)
    d.line(5.9,7.83,7.4,7.83,arrow=True);d.line(12.4,7.83,14.05,7.83,arrow=True)
    d.node('S3 字段',1.6,9.45,4.3,1.15,size=28)
    d.node('历史 1 → 历史 2 → 历史 3',7.4,9.45,10.6,1.15,fill=PALE,size=27)
    d.node('输出字段\nFS5 检查',19.45,9.2,5.0,1.6,fill=GREEN_PALE,size=28)
    d.line(5.9,10.03,7.4,10.03,arrow=True);d.line(18.0,10.03,19.45,10.03,arrow=True)
    d.text('无语义别名 → 逐级驱动表达式 → 输入字段 / 周期 / 通道 → 与规格匹配',1.6,11.8,23.0,1.0,30,color=WINE,align='center')
    d.caption('图 7  字段时序义务与驱动链证据（依据论文图 3.2、图 3.3 重绘）',1.3,13.08,24.0);d.finish_slide()

    d.start(15,'2.1.3 断言恢复：三类条件联合验收','论文 §3.3.2–3.3.3；表 3.1；图 3.4',
            'S 表示独立规格，Q 表示候选，Γ 表示原检查路径。双向查询都为 UNSAT 才可确认路径内等价；任一未知都不能计入有效恢复。')
    d.text('候选通过形式证明后，还必须保持规格语义与验证边界。',1.15,2.25,24.0,.95,34,color=RED)
    d.node('形式证明\nRTL 与基础环境下 Q 通过',1.5,4.05,7.5,1.8,fill=BLUE_PALE,size=29)
    d.node('路径内双向等价\n原路径 Γ 内 S ↔ Q',9.6,4.05,7.5,1.8,fill=PALE,size=30)
    d.node('目标与环境保持\n绑定、时钟、复位及非目标行',17.7,4.05,7.5,1.8,fill=GREEN_PALE,size=28)
    d.text('检查一：Γ ∧ S ∧ ¬Q → UNSAT\n检查二：Γ ∧ Q ∧ ¬S → UNSAT',7.15,6.65,13.0,1.6,31,align='center',leading=1.45)
    for xx in [5.25,21.45]:
        d.line(xx,5.85,xx,8.9)
        d.line(xx,8.9,13.35,8.9)
    d.line(13.35,5.85,13.35,6.35,arrow=True)
    d.line(13.35,8.3,13.35,9.6,arrow=True)
    d.node('联合验收：三个条件同时满足',6.9,9.6,12.9,1.35,fill=PALE,size=32)
    d.line(13.35,10.95,13.35,11.6,arrow=True)
    d.text('有效恢复；否则拒绝候选并保留原因与历史证据',3.0,11.65,20.7,.95,32,color=WINE,align='center')
    d.note('S：独立规格；Q：候选性质；Γ：原检查路径。路径存在性由相关 cover 证据支撑。');d.finish_slide()

    d.start(16,'2.1.4 断言恢复：双向故障诊断','论文 §3.3.3；表 3.2',
            '诊断依据是性质与规格的关系、RTL 与规格的关系。对 RTL 错误，正确动作是保留性质与反例，而不是修改成通过。')
    d.paragraphs([
        '通过“性质是否符合规格”与“RTL 是否满足规格”两组关系，判断失败应由哪一侧解释。',
        ('RTL_BUG：保留正确性质与反例；PROPERTY_BUG：仅在独立验收约束下恢复性质。',RED)
    ],size=33,gap=.30)
    d.table(['性质与规格','RTL 与规格','诊断及处理'],[
        ['一致','违反','RTL_BUG：保留性质，报告设计错误'],
        ['不一致','满足','PROPERTY_BUG：生成并验收候选'],
        ['不一致','违反或未确定','保留证据，避免混合错误被自动掩盖'],
        ['一致','未确定','结合环境条件与求解状态继续分析'],
    ],1.45,5.75,[5.7,5.7,12.15],row_h=1.18,size=29)
    d.caption('表 2  双向故障诊断及对应动作（依据论文表 3.2）',1.7,12.35,23.3)
    d.note('诊断成功包含正确弃修；不能只用 FAIL → PASS 衡量所有任务。');d.finish_slide()

    d.start(17,'2.1.5 断言恢复：证据约束的闭环流程','论文图 3.1；算法 3.1',
            '先诊断，再生成。每一轮只提出局部候选，并保留形式结果、等价分类和保持审计结果作为下一轮反馈。')
    d.node('原始失败目标 + 独立规格',1.45,2.6,7.1,1.3,fill=PALE,size=30)
    d.node('目标路径与局部驱动链',9.75,2.6,7.1,1.3,size=30)
    d.node('错误类别诊断',18.05,2.6,7.1,1.3,size=30)
    d.line(8.55,3.25,9.75,3.25,arrow=True);d.line(16.85,3.25,18.05,3.25,arrow=True)
    d.line(21.6,3.9,21.6,4.6,arrow=True)
    d.node('RTL 错误：保留性质并终止修复',17.35,4.6,7.8,1.3,fill=PINK_PALE,size=27)
    d.text('性质错误',12.6,4.6,4.0,.7,28,color=GRAY,align='center')
    d.line(18.05,3.25,17.5,3.25)
    d.line(17.5,3.25,17.5,4.45)
    d.line(17.5,4.45,4.0,4.45)
    d.line(4.0,4.45,4.0,6.7,arrow=True)
    cols=[1.45,7.65,13.85,20.05]
    for xx,lab,col in zip(cols,['LLM 局部候选','形式证明','路径双向等价','目标保持审计'],[BLUE_PALE,BLUE_PALE,PALE,GREEN_PALE]):
        d.node(lab,xx,6.7,5.1,1.5,fill=col,size=29)
    for xx in cols[:-1]:d.line(xx+5.1,7.45,xx+6.2,7.45,arrow=True)
    d.line(22.6,8.2,22.6,10.25,arrow=True)
    d.node('全部通过 → 有效恢复',16.15,10.25,9.0,1.45,fill=GREEN_PALE,size=31)
    d.node('未通过：反馈错误类型与历史证据',1.45,10.25,12.0,1.45,fill=PALE,size=29)
    d.line(10.2,8.2,7.45,10.25,arrow=True)
    d.line(1.45,10.98,.95,10.98);d.line(.95,10.98,.95,7.45);d.line(.95,7.45,1.45,7.45,arrow=True)
    d.caption('图 8  规格与形式证据共同约束的断言恢复闭环',1.7,12.9,23.4)
    d.note('超出轮次预算或无法确定归因时，记录未恢复与不确定状态。',y=13.75);d.finish_slide()

    d.start(18,'2.2.1 证明增强：目标与问题定义','论文 §4.1；图 4.1',
            '对未闭合目标先冻结原始断言。能在原环境中用新引擎证明的直接闭合；存在自由环境反例的目标，只在明确契约下讨论条件有效性。')
    d.paragraphs([
        ('目标：保持原始断言不变，利用受限证明工件推进未闭合目标，并明确结论的环境前提。',RED),
        '已有做法：依据当前证明反馈生成辅助引理或不变量，再通过形式工具筛选。',
        '关键问题：未知状态不等于性质成立；新增假设可能改变允许行为；辅助工件通过不能替代原目标证明。',
        '本文顺序：同目标引擎复验 → 自由环境反例分析 → 受限工件生成 → 独立验收。'
    ],size=33,gap=.27)
    d.node('引擎复验取得 PASS\n原环境下完成证明',1.6,9.75,10.5,1.85,fill=GREEN_PALE,size=30)
    d.node('自由环境存在反例\n显式环境契约下进行条件证明',14.5,9.75,10.5,1.85,fill=PALE,size=29)
    d.caption('图 9  原环境证明与条件证明的分流',1.6,12.7,23.4);d.finish_slide()

    d.start(19,'2.2.2 证明增强：允许动作与目标保持','论文 §4.1.2、§4.2.1；表 4.1',
            '原始目标始终冻结。辅助关系通过 assert 独立证明；环境契约通过 assume 表达允许行为，其证明结果必须带条件标记。')
    d.paragraphs([
        '冻结目标标识、原始表达式、RTL、模块绑定、时钟和复位配置。',
        ('新增环境契约与辅助断言分别记录，并审计它们对证明结论的影响。',RED)
    ],size=33,gap=.28)
    d.table(['动作 / 工件','可调整对象','原目标','结论类别'],[
        ['引擎切换','求解引擎与资源预算','冻结','原环境证明 / 反例'],
        ['辅助关系','监视状态与辅助 assert','冻结','原环境下联合证明'],
        ['环境契约','环境行为约束 assume','冻结','条件证明'],
        ['联合工件','环境契约 + 辅助 assert','冻结','条件联合证明'],
    ],1.45,5.55,[4.25,9.0,2.8,7.5],row_h=1.22,size=29)
    d.caption('表 3  受限证明增强动作与结论类别（依据论文表 4.1）',1.5,12.25,23.5)
    d.note('设备状态关系作为待证明的辅助断言，不能直接视为可信环境假设。');d.finish_slide()

    d.start(20,'2.2.3 证明增强：环境年龄与辅助对齐','论文 §4.2.2–4.2.5；图 4.2',
            '独立年龄监视器记录连续活动周期。环境契约限制活动年龄，辅助断言证明设备计数器与年龄一致，再共同支撑冻结目标。')
    d.paragraphs([
        '计数器类目标可能在长时间连续活动后违反阈值；需先保留自由环境下的反例。',
        '独立环境年龄 h 记录连续活动周期，在非活动或复位时清零。',
        ('环境契约限制 h 的上界；辅助断言检查设备计数器 c 与 h 对齐。原始目标 P 保持不变。',RED)
    ],size=32,gap=.23)
    d.node('环境活动信号',1.45,8.25,4.2,1.6,size=28)
    d.node('环境年龄 h\n活动累加，非活动清零',7.0,6.85,6.2,1.8,size=28)
    d.node('设备计数器 c\n由原 RTL 更新',7.0,10.0,6.2,1.8,size=28)
    d.line(5.65,8.8,7.0,7.75,arrow=True);d.line(5.65,9.3,7.0,10.9,arrow=True)
    d.node('环境契约\nh ≤ m',15.0,6.85,4.65,1.8,fill=PALE,size=30)
    d.node('辅助断言\nc == h',15.0,10.0,4.65,1.8,fill=GREEN_PALE,size=30)
    d.line(13.2,7.75,15.0,7.75,arrow=True)
    d.line(13.2,10.9,15.0,10.9,arrow=True)
    d.line(11.1,8.65,15.0,10.0,arrow=True)
    d.node('冻结的\n原目标 P',21.45,8.4,3.55,1.8,fill=PALE,size=29)
    d.line(19.65,7.75,21.45,8.8,arrow=True);d.line(19.65,10.9,21.45,9.6,arrow=True)
    d.caption('图 10  独立环境年龄、设备计数器与原目标之间的关系',1.5,12.65,23.5)
    d.note('m 为包含上界；与实验扫描的严格上界 B 对应：h ≤ m 等价于 h < m + 1。');d.finish_slide()

    d.start(21,'2.2.4 证明增强：受限生成与独立验收','论文 §4.3；图 4.3；算法 4.1',
            '模型只在有限参数和关系模式中提出工件。固定模板负责编译；两个引擎分别验证原目标与辅助断言，并结合 cover、边界和保持审计解释结论。')
    d.text('有限候选空间，明确验收条件',1.1,2.25,13.2,.9,35,color='0070C0',bold=True)
    d.paragraphs([
        '输入：冻结目标、违规阈值、活动信号及已获得的反例信息。',
        '生成：结构化参数 m ∈ {9998, 9999, 10000}，以及 counter == environment_age 关系。',
        '编译：检查字段与参数类型，由固定模板生成年龄监视器、环境契约和辅助断言。',
        ('验收：原目标保持，Yices 与 ABC PDR 独立验证，并检查活动 cover 与契约边界。',RED),
        '输出：原环境证明、条件证明、反例或仍未闭合的记录。'
    ],x=1.1,y=3.5,w=12.75,size=31,gap=.29)
    d.node('LLM 结构化输出\n参数 m + 对齐关系',15.35,2.7,9.45,1.5,size=29)
    d.line(20.08,4.2,20.08,4.85,arrow=True)
    d.node('参数解析与固定模板编译',15.35,4.85,9.45,1.3,fill=PALE,size=29)
    d.line(20.08,6.15,17.55,7.05,arrow=True);d.line(20.08,6.15,22.6,7.05,arrow=True)
    d.node('Yices prove',15.35,7.05,4.4,1.25,fill=GREEN_PALE,size=29)
    d.node('ABC PDR',20.4,7.05,4.4,1.25,fill=GREEN_PALE,size=29)
    d.line(17.55,8.3,20.08,9.1,arrow=True);d.line(22.6,8.3,20.08,9.1,arrow=True)
    d.node('目标保持 + 活动 cover\n+ 契约边界检查',15.35,9.1,9.45,1.8,fill=PALE,size=29)
    d.line(20.08,10.9,20.08,11.6,arrow=True)
    d.text('结论与工件证据共同入账',15.05,11.65,10.1,.95,31,color=WINE,align='center')
    d.caption('图 11  有限工件生成与独立形式验收',14.8,12.95,10.5);d.finish_slide()


def build_results(d):
    divider(d,22,3,'实验结果')

    d.start(23,'3.0 实验环境与评价指标','论文 §3.4.1、§4.4.1；表 3.3、表 3.4、表 4.3',
            '介绍开源验证工具链、deepseek-flash、任务分组和统计口径。不同实验的重复实例不能相加为独立故障数量。')
    d.text('实验平台',1.1,2.18,23.5,.75,35,bold=True)
    d.table(['组成','配置与作用'],[
        ['验证原型与数据','HiC-Verify；648 个 RTL 文件，650 个 SVA 文件'],
        ['前端与任务管理','Yosys 0.71+77；SymbiYosys 0.71-7-gb21f778'],
        ['独立求解与复验','Yices 2.8.0；Z3 4.15.5；ABC PDR'],
        ['模型与生成预算','deepseek-flash；困难恢复每次 3000 token，最多 3 轮'],
        ['稳定性复核','采样温度 0.3 与 0.7；同任务重复运行'],
    ],1.5,3.2,[5.1,18.6],row_h=.88,size=28)
    d.text('实验对象与评价方式',1.1,9.05,23.5,.75,35,bold=True)
    d.paragraphs([
        '恢复：30 个困难故障、10 模块跨模块任务、11 个别名任务，以及双向故障诊断。',
        '证明增强：152 个模块、890 个尝试目标；对未闭合目标进行引擎与工件实验。',
        ('评价：精确恢复、目标保持、非空性、定向变异检测、证明类别及 token / 时间成本。',RED)
    ],x=1.3,y=10.1,w=23.8,size=30,gap=.17,leading=1.30)
    d.note('端到端统计包括不可解析输出；不同实验分别报告唯一目标、重复实例和引擎运行次数。');d.finish_slide()

    d.start(24,'3.1 困难性质恢复效果与成本','论文 §3.4.3–3.4.5；表 3.6、表 3.7、表 3.8、表 3.9',
            '每种上下文都针对 30 个唯一故障运行三次。结构化规格与泛化规格均恢复 90/90，仅日志为 73/90。成本采用统一门控重放口径，避免混用历史实际调用。')
    d.text('30 个唯一故障 × 每条件 3 次采样；有效恢复须通过联合验收。',1.1,2.17,24.0,.9,32)
    d.bar_chart(['结构化规格','泛化规格','仅日志'],[100,100,73/90*100],1.1,3.55,12.3,7.8,
                colors=[TEAL,GOLD,PINK],maxval=100,value_labels=['90/90','90/90','73/90'],ylabel='有效恢复率 / %',size=27)
    d.caption('图 12  三类上下文的有效恢复率',1.1,11.45,12.3)
    d.table(['上下文','尝试次数','总 token'],[
        ['结构化规格','101','368,010'],
        ['泛化规格','114','454,976'],
        ['仅日志','152','598,619'],
    ],14.3,3.9,[4.0,3.0,3.8],row_h=1.10,size=27)
    d.text('结构化规格相较仅日志',14.35,9.1,10.65,.75,31,bold=True)
    d.paragraphs([
        ('恢复率提高 18.9 个百分点',RED),
        '尝试次数减少 33.6%',
        '总 token 减少 38.5%'
    ],x=14.35,y=10.1,w=10.65,size=30,gap=.18,leading=1.22)
    d.note('成本采用统一语义门控重放口径。确定性结构搜索：30/30；本结果不表示 LLM 在所有任务上优于规则方法。',y=13.65,size=19)
    d.finish_slide()

    d.start(24,'3.2 无语义别名下的驱动链作用','论文 §3.4.7；表 3.11；图 3.13–3.15',
            '同一组 11 个任务取消内部命名线索后，两条件各计划 44 次采样。主图使用全部计划实例，右表补充可解析实例和唯一任务覆盖。')
    d.text('11 个任务 × 2 个温度 × 每温度 2 轮；内部信号以无语义别名表示。',1.1,2.17,24.0,.9,32)
    d.bar_chart(['仅别名','别名 + 驱动链'],[5/44*100,33/44*100],1.1,3.55,12.3,7.8,
                colors=[PINK,TEAL],maxval=100,value_labels=['5/44','33/44'],ylabel='端到端有效恢复率 / %',size=27)
    d.caption('图 13  按全部计划实例统计的恢复率',1.1,11.45,12.3)
    d.table(['评价口径','仅别名','带驱动链'],[
        ['可解析实例','35/44','35/44'],
        ['可解析实例中恢复','5/35','33/35'],
        ['至少一次成功任务','2/11','9/11'],
        ['全部重复成功任务','1/11','7/11'],
        ['语义假阳性','2','0'],
    ],14.0,3.85,[5.1,3.0,3.2],row_h=1.02,size=26)
    d.text('驱动链提供实际来源、周期与 通道 依据，减少对信号命名规则的依赖。',14.1,10.65,11.1,1.7,31,color=RED)
    d.note('名称规则在本组无语义别名任务中未产生可用候选。两组均有 35 个可解析实例，统计分母分别保留。',y=13.65,size=19)
    d.finish_slide()

    d.start(25,'3.3 双向诊断与设计错误保护','论文 §3.4.8–3.4.9；表 3.12、表 3.13；图 3.16',
            '对 RTL 故障的成功标准是报告设计错误且不修改正确性质。性质故障还必须达到精确恢复。101 个定向变异只说明对所选变化的检测能力。')
    d.text('分别构造 12 个 RTL 故障与 12 个性质故障；每组跨温度共运行 72 次。',1.1,2.17,24.0,.95,32)
    d.table(['故障类型','计划实例','可解析','正确诊断','安全有效动作'],[
        ['RTL 错误','72','72','72','保留性质 72'],
        ['性质错误','72','65','65','精确恢复 63'],
    ],1.5,4.0,[4.7,4.0,3.4,4.5,6.9],row_h=1.3,size=29)
    d.node('RTL 错误\n72/72 正确报告且未修改性质',1.75,8.9,10.9,1.9,fill=PINK_PALE,size=31)
    d.node('性质错误\n可解析的 65 次均正确分类',14.1,8.9,10.9,1.9,fill=GREEN_PALE,size=31)
    d.text('定向变异：10 个模块、101 个单点变异，原设计 101/101 通过，对应变异 101/101 检出。',1.5,11.7,23.5,1.0,30,color=RED)
    d.note('性质错误的 72 次计划实例中有 7 次不可解析；101/101 仅对应本实验所选择的定向变异集合。',y=13.55,size=20)
    d.finish_slide()

    d.start(24,'3.4 批量验证与同目标引擎复验','论文 §4.4.1–4.4.3；表 4.3–4.5；图 4.5–4.7',
            '先报告完整分母和工具不兼容状态。初始 318 个无界证明之外，PDR 额外闭合 FastQueue 的 1 个目标；PosEntry 的 4 个目标在自由环境下均构造出反例。')
    d.text('152 个模块，890 个尝试目标；340 个进入论文所定义的可评估关系集合。',1.1,2.17,24.0,.95,32)
    d.bar_chart(['无界证明','有界/未知','反例','前端错误','层级不兼容'],[318,5,14,3,550],1.1,3.7,13.45,7.55,
                colors=[TEAL,GOLD,PINK,'A4ADB3','B7B7B7'],maxval=600,value_labels=['318','5','14','3','550'],ylabel='初始状态的目标数',size=24)
    d.caption('图 14  890 个目标的初始状态分布',1.15,11.5,13.2)
    d.text('5 个初始未知目标的后续分析',15.35,3.65,9.8,1.1,31,bold=True)
    d.node('FastQueue：1 个目标\nABC PDR 额外获得无界证明',15.4,5.25,9.55,2.0,fill=GREEN_PALE,size=29)
    d.node('PosEntry：4 个目标\n自由环境下均构造出反例',15.4,8.05,9.55,2.0,fill=PALE,size=29)
    d.text('四个目标后续按显式环境契约评价条件证明。',15.4,11.0,9.55,1.65,30,color=RED)
    d.note('初始 318 个无界证明与 PDR 额外闭合的 1 个目标分别报告；层级不兼容状态不计作证明失败。',y=13.65,size=19)
    d.finish_slide()

    d.start(24,'3.5 环境契约与辅助关系的策略消融','论文 §4.4.4–4.4.5；表 4.6、表 4.7；图 4.8、图 4.10',
            '前三种配置各有 8 次运行，联合策略跨 7 个边界有 56 次运行。仅联合策略获得 42 次 PASS。严格上界 10000 等价于最大允许年龄 9999。未闭合不单独等同于反例。')
    d.text('四个原目标保持不变；联合策略同时提供环境活动限制和可证的计数器对齐关系。',1.1,2.17,24.0,.95,32)
    d.bar_chart(['无干预','仅契约','仅辅助关系','联合策略'],[0,0,0,75],1.05,3.65,12.3,7.65,
                colors=['B7B7B7',GOLD,PINK,TEAL],maxval=100,value_labels=['0/8','0/8','0/8','42/56'],ylabel='引擎运行的 PASS 比例 / %',size=24)
    d.caption('图 15  四类配置的通过比例与运行分母',1.05,11.5,12.3)
    d.text('严格上界扫描（节选）',14.25,3.7,11.0,.7,31,bold=True)
    d.table(['B','≤26999','最高位 A','≤9999','最高位 B'],[
        ['10000','通过','通过','通过','通过'],
        ['10001','通过','通过','未闭合','通过'],
        ['27001','未闭合','通过','未闭合','通过'],
    ],14.0,5.0,[2.0,2.25,2.3,2.3,2.3],row_h=1.13,size=24)
    d.text('B = 10000 时，允许的最大年龄为 9999，四目标均通过。边界放宽后，较小阈值目标首先失去闭合。',14.2,10.25,10.8,2.25,29,color=RED)
    d.note('共 80 次运行：无干预、仅契约、仅辅助关系各 8 次，联合策略 56 次；“通过”为双引擎均 PASS。',y=13.65,size=19)
    d.finish_slide()

    d.start(26,'3.6 受限工件生成与条件证明结果','论文 §4.4.6–4.4.7；表 4.8–4.10；图 4.11',
            '六次生成均选择最大连续活动年龄 9999。每次工件在四个固定目标与两个引擎上验证，合计 48 次条件证明通过。条件覆盖与目标保持单独审计。')
    d.text('6 次有效工件 × 4 个原目标 × 2 个引擎 = 48/48 次条件证明通过',1.1,2.17,24.0,1.05,34,color=RED)
    d.table(['温度','有效生成','最大年龄','四目标双引擎全通过','生成 token'],[
        ['0.3','3/3','9999','3/3','2,811'],
        ['0.7','3/3','9999','3/3','2,560'],
        ['合计','6/6','9999','6/6','5,371'],
    ],1.5,4.0,[3.0,4.3,4.1,7.1,5.0],row_h=1.04,size=28)
    d.text('验收证据',1.5,9.1,11.3,.7,33,bold=True)
    d.paragraphs([
        '原目标冻结：4/4 保持。',
        '活动 cover：4/4 可达，第 66 步达到 63 周期活动。',
        ('结论类别：显式环境契约下的条件无界证明。',RED)
    ],x=1.5,y=10.1,w=11.3,size=29,gap=.21,leading=1.25)
    d.text('每目标平均求解时间 / s',14.0,8.9,11.3,.65,31,bold=True)
    d.table(['目标尾号','Yices','ABC PDR'],[
        ['03852','0.328','0.535'],['03853','0.300','0.530'],
        ['03854','0.301','0.544'],['03855','0.299','0.535'],
    ],14.0,9.85,[3.6,3.7,3.9],row_h=.65,size=24)
    d.note('六次生成来自同一计数器工件族；48 次表示工件—目标—引擎组合，不表示 48 个不同的性质。',y=13.75,size=19)
    d.finish_slide()

    d.start(27,'3.7 实验总结','论文 §3.5、§4.6、§5.1',
            '用一张表回扣四个评价问题。突出证据与结论一一对应，同时保留端到端、重复实例和条件证明的限定。')
    d.table(['评价问题','主要证据','实验结论'],[
        ['恢复效果','结构化 90/90；仅日志 73/90\n重放 token 减少 38.5%','规格语义提高有效恢复率\n并减少重复尝试'],
        ['命名线索缺失','仅别名 5/44；带驱动链 33/44','驱动关系支撑字段、周期\n和 通道 的语义追踪'],
        ['诊断与性质保护','RTL 故障 72/72 安全处理\n性质故障 63 次精确恢复','设计错误与性质错误\n采用不同的恢复动作'],
        ['未闭合目标处理','PDR 额外闭合 1 个目标\n4 个目标取得条件证明','分别记录原环境证明\n和显式契约下的证明'],
    ],1.4,3.15,[4.5,9.4,9.9],row_h=1.62,size=28)
    d.text('结论建立在本文规格、任务集合、生成预算与环境契约范围内。',1.7,12.2,23.1,1.0,33,color=RED,align='center')
    d.finish_slide()

    d.start(28,'3.8 创新点总结','论文 §1.3、§5.1',
            '凝练两项创新。创新一以独立规格与驱动链约束候选及诊断；创新二以冻结目标和受限语法把生成工件转化为可独立验证的条件证明。')
    d.text('创新一：规格语义与驱动链联合约束的断言恢复',1.1,2.35,24.1,1.0,38,color=WINE,bold=True)
    d.paragraphs([
        '按目标组织字段、周期、通道、触发条件与实际驱动证据。',
        '将形式证明、路径双向等价及目标保持结合为候选验收条件。',
        ('通过双向诊断区分 RTL 错误与性质错误，保留设计缺陷检测能力。',RED)
    ],x=1.4,y=3.7,w=23.5,size=32,gap=.20)
    d.text('创新二：原目标保持的受限工件生成与证明增强',1.1,7.7,24.1,1.0,38,color=WINE,bold=True)
    d.paragraphs([
        '以引擎复验与反例分析确定未闭合目标的处理路径。',
        '在有限参数和关系模式内生成工件，由固定模板编译并独立验证。',
        ('通过环境年龄、辅助对齐、活动可达性和边界扫描解释条件证明。',RED)
    ],x=1.4,y=9.05,w=23.5,size=32,gap=.20)
    d.finish_slide()


def build_end(d):
    divider(d,29,4,'取得成果')
    d.start(30,'4. 取得成果与后续工作','论文 §5.1–5.2；HiC-Verify 原型及论文实验',
            '成果按已完成的方法、原型和实验列出，不加入未经确认的论文或专利发表状态。后续研究扩展驱动分析与系统级契约保证。')
    d.text('方法成果',1.1,2.3,24.0,.8,35,color=WINE,bold=True)
    d.paragraphs([
        '完成规格语义与驱动链约束的断言恢复方法，以及原目标保持的受限证明增强方法。',
    ],x=1.4,y=3.45,w=23.5,size=33)
    d.text('原型实现',1.1,5.3,24.0,.8,35,color=WINE,bold=True)
    d.paragraphs([
        '基于 HiC-Verify 组织候选生成、形式验证、语义等价、目标审计及目标级证据记录。',
    ],x=1.4,y=6.45,w=23.5,size=33)
    d.text('实验验证',1.1,8.25,24.0,.8,35,color=WINE,bold=True)
    d.paragraphs([
        '完成困难恢复、跨模块、无语义别名、双向诊断、定向变异及受限工件生成实验。',
    ],x=1.4,y=9.4,w=23.5,size=33)
    d.text('后续工作：扩展复杂驱动关系与工件类型；在系统层验证局部环境契约的来源。',1.4,12.0,23.5,1.2,31,color=RED)
    d.finish_slide()

    d.start(31,source='沿用参考 PPT 结束页',talking='感谢各位老师，进入提问环节。')
    d.remove_text()
    d.text('谢谢聆听',5.229,5.885,14.497,3.23,137.85,font='title',color=WINE,align='center',leading=1.1,margin=0)
    d.record['title']='谢谢聆听';d.finish_slide()


def build_backup(d):
    d.start(17,'备用 1  规格覆盖与非空性验证','论文 §3.4.2；表 3.5',
            '区分字段数、位宽、去重语义义务与断言声明数。所有 cover 均有可达证据，但有限的 cover 不等于对任意场景的完备性证明。')
    d.text('TaskPipe 独立规格监视器：字段、控制关系与调试导出共同构成验证义务。',1.1,2.15,24.0,.95,32)
    d.table(['评价项目','结果','含义'],[
        ['规格条款','FS1、FS5、FS6、FS7','字段传递、背压与调试关系'],
        ['载荷字段与位宽','32 个字段，75 bit','按字段组织，不按 bit 重复计数'],
        ['字段义务','64 条','前周期与三周期关系分别展开'],
        ['去重语义义务','68 条','64 条字段义务 + 4 条控制 / 导出义务'],
        ['断言声明','75 条','含 7 条重复表达或抽查关系'],
        ['形式复验','Yices / Z3 / ABC PDR 均 PASS','使用三个独立求解引擎'],
        ['可达性 cover','原始 12/12 + 新增 64/64 = 76/76','有效路径与字段非零活动可达'],
    ],1.4,3.7,[5.0,8.3,10.3],row_h=1.05,size=28)
    d.note('覆盖与非空性证据用来辅助解释规格检查的有效性，不替代原性质的形式证明。',y=13.45)
    d.finish_slide()

    d.start(17,'备用 2  反馈轮次与温度复验','论文 §3.4.4–3.4.5；表 3.8、表 3.9',
            '轮次消融按累计有效恢复统计。温度复验仍使用同一组 30 个唯一故障，两个温度下的重复实例不是新的独立故障。')
    d.text('反馈轮次消融：同一组 30 个故障，每条件 90 个重复实例。',1.2,2.15,24.0,.85,32)
    d.table(['上下文','第 1 轮','第 2 轮','第 3 轮'],[
        ['结构化规格','79/90','90/90','90/90'],
        ['泛化规格','71/90','85/90','90/90'],
        ['仅日志','54/90','64/90','73/90'],
    ],1.45,3.35,[7.2,5.5,5.5,5.5],row_h=.9,size=29)
    d.text('温度复验：每种温度、每种条件重复两轮，共 60 个实例。',1.2,7.75,24.0,.85,32)
    d.table(['上下文','温度 0.3','温度 0.7','两温度合计'],[
        ['结构化规格','60/60','60/60','120/120'],
        ['泛化规格','58/60','60/60','118/120'],
        ['仅日志','49/60','44/60','93/120'],
    ],1.45,8.95,[7.2,5.5,5.5,5.5],row_h=.9,size=29)
    d.note('结构化规格在本组实验中两轮完成主实验恢复，两个温度下均保持全实例有效恢复。',y=13.45)
    d.finish_slide()

    d.start(17,'备用 3  跨模块与确定性基线','论文 §3.4.3、§3.4.6–3.4.7；表 3.6、表 3.10',
            '确定性结构搜索在结构规则清楚的任务上具有低成本优势。跨模块结果必须区分计划实例和已评价实例，LLM 的作用主要在命名失效与语义证据推理场景评价。')
    d.text('跨模块集合：10 个模块、30 个唯一任务；两种模型上下文各重复两轮。',1.1,2.15,24.0,.9,32)
    d.table(['方法','计划实例','已评价','有效恢复','端到端率','模型 token'],[
        ['无 RTL 上下文','60','54','54','90.0%','159,739'],
        ['带 RTL 上下文','60','59','59','98.3%','158,688'],
        ['确定性关系匹配','30','30','30','100.0%','0'],
    ],1.4,3.7,[5.6,3.4,3.4,3.4,3.6,4.1],row_h=1.1,size=27)
    d.paragraphs([
        '已评价实例中，两种模型条件均达到 100% 恢复；端到端差异包含输出可用性。',
        '困难性质主实验中，确定性结构搜索同样达到 30/30，表面算子翻转为 0/30。',
        ('无语义别名场景中，名称规则未产生可用候选；驱动链为模型提供额外的实际来源信息。',RED),
        '因此，规则生成与模型推理适用于不同证据条件，应共用外部验收标准。'
    ],x=1.4,y=9.0,w=23.5,size=31,gap=.25)
    d.finish_slide()

    d.start(17,'备用 4  完整契约边界扫描','论文 §4.4.5；表 4.7；图 4.10',
            '表中 B 为严格上界 h < B。最大允许年龄 9999 等价于 B=10000。未闭合记录原始 UNKNOWN/TIMEOUT；不能直接将其替代为某一轮的反例结论。')
    d.text('严格年龄上界 h < B；“通过”表示同一目标在 Yices 与 ABC PDR 中均 PASS。',1.1,2.15,24.0,.95,32)
    d.table(['严格上界 B','03852','03853','03854','03855','双引擎 PASS 数'],[
        ['9999','通过','通过','通过','通过','8'],
        ['10000','通过','通过','通过','通过','8'],
        ['10001','通过','通过','未闭合','通过','6'],
        ['26999','通过','通过','未闭合','通过','6'],
        ['27000','通过','通过','未闭合','通过','6'],
        ['27001','未闭合','通过','未闭合','通过','4'],
        ['4194304','未闭合','通过','未闭合','通过','4'],
    ],1.4,3.7,[4.3,3.4,3.4,3.4,3.4,5.4],row_h=.95,size=28)
    d.text('统一上界选择：B = 10000，即最大允许年龄 m = 9999，可保留更多合法活动并闭合四目标。',1.4,12.1,23.3,1.1,31,color=RED)
    d.note('目标编号为 a_hic_03852 至 a_hic_03855。边界扫描与自由环境反例证据结合解释。',y=13.5)
    d.finish_slide()

    d.start(17,'备用 5  原目标审计与长反例证据','论文 §4.2.2、§4.4.3、§4.4.7；表 4.2、表 4.5、表 4.10',
            '四个原目标在自由环境下都有反例。条件证明保留原目标，并增加显式的环境年龄契约及待证明的对齐关系，不能表述为四个无条件证明。')
    d.table(['原目标','计数器','自由环境首次记录违规值','条件证明'],[
        ['a_hic_03852','to_cnt','27,000','双引擎通过'],
        ['a_hic_03853','to_cnt','4,194,304','双引擎通过'],
        ['a_hic_03854','to_cnt_1','10,000','双引擎通过'],
        ['a_hic_03855','to_cnt_1','4,194,304','双引擎通过'],
    ],1.4,2.7,[5.3,4.5,8.8,4.9],row_h=1.12,size=29)
    d.paragraphs([
        '原目标保持：四个断言标识、表达式及原 RTL 均保持。',
        '显式新增条件：最大连续活动年龄 9999；辅助断言为设备计数器等于环境年龄。',
        '非空性：四个 63 周期活动 cover 均在第 66 步可达。',
        ('结论边界：环境是否履行该契约，仍需在系统集成层面结合协议与调度规则确认。',RED)
    ],x=1.4,y=9.2,w=23.5,size=31,gap=.22)
    d.finish_slide()


def build_references(d):
    for start, label in [(0,'一'),(4,'二')]:
        selected = REFERENCES[:4] if start==0 else REFERENCES[4:]
        mapping = '；'.join(f"PPT [{r['number']}] 对应论文 [{r['thesis_number']}]" for r in selected)
        d.start(17,f'参考文献（{label}）','论文末尾参考文献；'+mapping,
                '参考文献以第 6 页开始的引用顺序为起点统一编号。作者、题名、文献类型、发表信息和访问链接沿用论文。'+mapping)
        d.text('自第 6 页起编号，著录信息沿用论文参考文献。',1.4,2.2,23.5,.85,31)
        y=3.65
        size=27 if len(selected)>4 else 29
        for ref in selected:
            lines=wrap_reference(ref['entry'],23.2-.08,size)
            height=len(lines)*size*1.38/72+.12
            d.text('\n'.join(lines),1.6,y,23.2,height,size,leading=1.38,name='参考文献条目',nowrap=True)
            y+=height+(.50 if len(selected)>4 else .72)
        d.note('编号在全稿中统一；同一篇文献再次引用时沿用原编号。',y=13.55)
        d.finish_slide()


def build():
    d=Deck()
    build_front(d)
    build_methods(d)
    build_results(d)
    build_end(d)
    assert len(d.meta)==34, len(d.meta)
    build_backup(d)
    assert len(d.meta)==39, len(d.meta)
    build_references(d)
    assert len(d.meta)==41, len(d.meta)
    d.save()


if __name__=='__main__':
    build()
