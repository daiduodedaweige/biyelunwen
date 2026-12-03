"""Editable blue/purple framework diagram for slide 8; retain original slides 6–7."""
from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED
from copy import deepcopy
import json
import math
import shutil
import tempfile

import fitz
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Inches, Pt

NAVY='303B69'
BLUE='3D6C91'
PURPLE='593185'
LAVENDER='E2D7EA'
PANEL_BORDER='BCA5CD'
BACKGROUND='F6F6F6'
GREEN='609C4C'
RED='BD1829'
INK='222222'
LINE='777777'
WHITE='FFFFFF'
PREFIX='流程图新样式_'


def rgb(value):
    return tuple(int(value[i:i+2],16)/255 for i in (0,2,4))


class Painter:
    def __init__(self,slide,page,fonts):
        self.slide=slide
        self.page=page
        self.fonts=fonts
        self.labels=[]
        self.boxes=[]
        for name,(data,font) in fonts.items():
            page.insert_font(fontname='flow_'+name,fontbuffer=data)

    def shape(self,x,y,w,h,fill,kind='rect',line=None):
        s=self.slide.shapes.add_shape(MSO_SHAPE.RECTANGLE,
                                      Inches(x),Inches(y),Inches(w),Inches(h))
        s.name=PREFIX+kind
        s.fill.solid();s.fill.fore_color.rgb=RGBColor.from_string(fill)
        if line:s.line.color.rgb=RGBColor.from_string(line);s.line.width=Pt(.7)
        else:s.line.fill.background()
        rect=fitz.Rect(x*72,y*72,(x+w)*72,(y+h)*72)
        self.page.draw_rect(rect,color=rgb(line) if line else None,fill=rgb(fill),width=.7)
        return s

    def wrap(self,text,width,size,bold=False):
        font=self.fonts['bold' if bold else 'body'][1]
        lines=[]
        for paragraph in text.split('\n'):
            line=''
            for ch in paragraph:
                if line and font.text_length(line+ch,fontsize=size)>width*72:
                    lines.append(line);line=''
                line+=ch
            lines.append(line)
        return lines

    def text(self,label,x,y,w,h,size=27,color=NAVY,bold=False):
        lines=self.wrap(label,w-.25,size,bold)
        lineheight=size*1.23/72
        assert len(lines)*lineheight<=h+.01,(label,lines,h)
        top=y+(h-len(lines)*lineheight)/2
        s=self.slide.shapes.add_textbox(Inches(x+.10),Inches(top),Inches(w-.20),Inches(len(lines)*lineheight+.10))
        s.name=PREFIX+'文字';tf=s.text_frame;tf.clear();tf.word_wrap=False
        tf.margin_left=tf.margin_right=tf.margin_top=tf.margin_bottom=0
        tf.vertical_anchor=MSO_ANCHOR.TOP
        for i,line in enumerate(lines):
            p=tf.paragraphs[0] if i==0 else tf.add_paragraph()
            p.alignment=PP_ALIGN.CENTER;p.line_spacing=Pt(size*1.23);p.space_before=p.space_after=Pt(0)
            r=p.add_run();r.text=line;r.font.name='微软雅黑';r.font.size=Pt(size);r.font.bold=bold
            r.font.color.rgb=RGBColor.from_string(color)
            ea=OxmlElement('a:ea');ea.set('typeface','微软雅黑');r._r.get_or_add_rPr().append(ea)
            font=self.fonts['bold' if bold else 'body'][1]
            tw=font.text_length(line,fontsize=size)
            self.page.insert_text((x*72+(w*72-tw)/2,top*72+size*.91+i*size*1.23),line,
                                  fontname='flow_'+('bold' if bold else 'body'),fontsize=size,color=rgb(color))
        self.labels.append('\n'.join(lines))
        return s

    def node(self,label,x,y,w,h,fill=BLUE,kind='rect',size=27,accent=False):
        self.shape(x,y,w,h,fill,kind)
        self.text(label,x,y,w,h,size,WHITE,bold=True)
        self.boxes.append([label,x,y,w,h])

    def arrow(self,start,end,head=True):
        s=self.slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,
            Inches(start[0]),Inches(start[1]),Inches(end[0]),Inches(end[1]))
        s.name=PREFIX+'直线箭头';s.line.color.rgb=RGBColor.from_string(LINE);s.line.width=Pt(1.1)
        ln=s._element.spPr.get_or_add_ln()
        if head:
            tail=OxmlElement('a:tailEnd');tail.set('type','triangle');tail.set('w','sm');tail.set('len','sm');ln.append(tail)
        self.page.draw_line((start[0]*72,start[1]*72),(end[0]*72,end[1]*72),color=rgb(LINE),width=1.1)
        if head:
            dx=end[0]-start[0];dy=end[1]-start[1];length=math.hypot(dx,dy)
            if length:
                ux,uy=dx/length,dy/length
                tri=[end,(end[0]-.12*ux+.055*uy,end[1]-.12*uy-.055*ux),
                     (end[0]-.12*ux-.055*uy,end[1]-.12*uy+.055*ux)]
                p=self.page.new_shape();p.draw_polyline([(a*72,b*72) for a,b in tri]+[(end[0]*72,end[1]*72)])
                p.finish(color=rgb(LINE),fill=rgb(LINE));p.commit()

    def card(self,title,body,x,y,w,h,header=.75,size=26):
        self.shape(x,y,w,h,WHITE,line=PURPLE)
        self.shape(x,y,w,header,PURPLE)
        self.text(title,x,y,w,header,27,WHITE,bold=True)
        self.text(body,x+.08,y+header+.10,w-.16,h-header-.18,size,INK)

    def section(self,title,y=4.3,h=5.4):
        self.shape(14.75,y,10.25,h,LAVENDER,line=PANEL_BORDER)
        self.text(title,15.0,y+.18,9.75,.66,27,INK,bold=True)

    def check(self,title,x,y,w,h,size=26):
        self.shape(x,y,w,h,WHITE,line=PURPLE)
        self.text(title,x,y,w,h,size,PURPLE,bold=True)


def page6(d):
    d.section('规格与信号对应',h=5.4)
    d.arrow((17.3,3.75),(17.3,4.3));d.arrow((22.65,3.75),(22.65,4.3))
    d.node('行为规格',15.0,2.7,4.6,1.05,size=28)
    d.node('候选信号集合',20.35,2.7,4.6,1.05,size=28)
    d.card('名称匹配','依据候选信号名称',15.1,5.4,4.55,2.15,size=25)
    d.card('规格＋驱动链','结合行为规格\n与实际驱动证据',20.1,5.4,4.55,2.15,size=25)
    d.check('同时核对：字段、延迟、\n通道 与触发条件',15.85,8.05,8.0,1.0,size=25)
    d.arrow((17.35,9.7),(17.35,10.35));d.arrow((22.3,9.7),(22.3,10.35))
    d.node('对应关系\n可能有歧义',14.95,10.35,4.8,1.05,fill=RED,size=25)
    d.node('建立可验证的\n对应关系',19.95,10.35,4.8,1.05,fill=GREEN,size=25)


def page7(d):
    d.section('失败归因与恢复处理',h=5.4)
    d.node('形式工具返回 FAIL',16.25,2.7,7.3,1.05,size=29)
    d.arrow((19.9,3.75),(19.9,4.3))
    d.card('性质错误','生成修复候选',15.1,5.35,4.55,1.85,size=27)
    d.card('RTL 错误','保留正确性质',20.1,5.35,4.55,1.85,size=27)
    d.arrow((17.375,7.2),(17.375,7.8))
    d.check('候选 A == A 可通过\n却丢失 A == B 的检查义务',15.1,7.8,9.55,1.05,size=25)
    d.arrow((17.375,9.7),(17.375,10.15));d.arrow((22.375,9.7),(22.375,10.15))
    d.node('语义弱化：不能验收',14.95,10.15,4.8,1.0,fill=RED,size=25)
    d.node('保留正确性质',19.95,10.15,4.8,1.0,fill=GREEN,size=27)
    d.text('PASS 必须与独立规格联合解释',14.95,11.45,9.8,.55,size=27,color=PURPLE,bold=True)


def page8(d):
    d.section('证明增强方法',h=4.5)
    d.node('UNKNOWN / TIMEOUT',14.95,2.7,4.8,1.05,size=24)
    d.node('原目标与环境',20.15,2.7,4.8,1.05,size=27)
    d.arrow((17.35,3.75),(17.35,4.3));d.arrow((22.55,3.75),(22.55,4.3))
    d.node('保持原环境',15.1,5.35,4.55,1.35,fill=PURPLE,size=29)
    d.node('引入环境契约',20.1,5.35,4.55,1.35,fill=PURPLE,size=29)
    d.check('原目标与辅助关系联合验证',15.85,7.35,8.0,.90,size=25)
    d.arrow((17.35,8.8),(17.35,9.05));d.arrow((22.35,8.8),(22.35,9.05))
    d.text('成功',14.95,9.05,4.8,.75,size=34,color=GREEN,bold=True)
    d.text('未完成证明',19.95,9.05,4.8,.75,size=32,color=RED,bold=True)
    d.arrow((17.35,9.8),(17.35,10.15));d.arrow((22.35,9.8),(22.35,10.15))
    d.node('证明完成\n记录环境条件',14.95,10.15,4.8,1.3,fill=GREEN,size=26)
    d.node('仍未闭合\n保留已有分析证据',19.95,10.15,4.8,1.3,fill=RED,size=25)


def restyle_diagrams(ppt,pdf,manifest):
    for number,draw in [(8,page8)]:
        slide=ppt.slides[number-1];page=pdf[number-1]
        if any(sh.name.startswith('第8页案例_') for sh in slide.shapes):
            continue
        fonts={}
        for role in ('body','bold'):
            info=next(f for f in page.get_fonts() if f[4]==role)
            data=pdf.extract_font(info[0])[3];fonts[role]=(data,fitz.Font(fontbuffer=data))
        bottom=11.88 if number==8 else 12.2
        for sh in list(slide.shapes):
            x,y=sh.left/914400,sh.top/914400
            old_graph=(x>=14.3 and 2.3<=y<bottom and sh.shape_type!=13)
            if old_graph or sh.name.startswith(PREFIX):
                sh._element.getparent().remove(sh._element)
        page.add_redact_annot(fitz.Rect(14.3*72,2.3*72,25.4*72,bottom*72),fill=(1,1,1))
        page.apply_redactions(images=0,graphics=2)
        d=Painter(slide,page,fonts)
        d.shape(14.4,2.35,10.95,bottom-2.4,BACKGROUND,line='C9C9C9')
        draw(d)
        record=manifest[number-1]
        record['visible_text']=[sh.text for sh in slide.shapes if sh.has_text_frame and sh.text.strip() and sh.name!='页码']
        record['diagram_style']='最新参考图：蓝色输入框、浅紫色模块区、紫色标题栏、白色内容框、细实线箭头、绿色成功与红色未完成结果框'


def main():
    root=Path(__file__).resolve().parents[1]
    ppt_path=next(root.glob('*.pptx'));pdf_path=next(root.glob('*.pdf'))
    work=Path(tempfile.mkdtemp(prefix='thesis-flow-restyle-'))
    shutil.copy2(ppt_path,work/'before.pptx');shutil.copy2(pdf_path,work/'before.pdf')
    ppt=Presentation(ppt_path);pdf=fitz.open(pdf_path)
    manifest_path=root/'制作源文件/slide_manifest.json'
    manifest=json.loads(manifest_path.read_text())
    restyle_diagrams(ppt,pdf,manifest)
    ppt.save(work/'generated.pptx')
    parts={'ppt/slides/slide8.xml'}
    with ZipFile(ppt_path) as src,ZipFile(work/'generated.pptx') as new,ZipFile(work/'final.pptx','w',ZIP_DEFLATED) as dst:
        for info in src.infolist():dst.writestr(info,new.read(info.filename) if info.filename in parts else src.read(info.filename))
    pdf.save(work/'final.pdf',garbage=4,deflate=True);pdf.close()
    shutil.copy2(work/'final.pptx',ppt_path);shutil.copy2(work/'final.pdf',pdf_path)
    manifest_path.write_text(json.dumps(manifest,ensure_ascii=False,indent=2))
    print(json.dumps({'changed_slides':[8],'backup':str(work)},ensure_ascii=False))


if __name__=='__main__':main()
