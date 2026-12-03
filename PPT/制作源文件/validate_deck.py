#!/usr/bin/env python3
"""Check the deliverable package, rendered text and thesis-backed figures."""
import hashlib
import json
import posixpath
import re
from collections import Counter
from pathlib import Path
from zipfile import ZipFile

import fitz
from docx import Document
from lxml import etree
from pptx import Presentation

ROOT=Path(__file__).resolve().parents[2]
OUT=ROOT/'PPT'
STEM='韦境_毕业答辩_大语言模型辅助的形式化验证恢复与证明增强方法研究'
PPT=OUT/(STEM+'.pptx')
PDF=OUT/(STEM+'.pdf')
REF=next((ROOT/'PPT_REF').glob('*.pptx'))
DOC=next((ROOT/'论文').glob('*.docx'))
manifest=json.loads((OUT/'制作源文件/slide_manifest.json').read_text())
issues=[]
checks=[]


def check(ok, label):
    checks.append({'check':label,'passed':bool(ok)})
    if not ok:issues.append(label)


def norm(s):
    return re.sub(r'\s+','',str(s)).replace(',','').replace('，',',').replace('•','·')


with ZipFile(PPT) as z:
    names=z.namelist();known=set(names)
    check(not [n for n,c in Counter(names).items() if c>1], 'PPTX has unique ZIP members')
    check(z.testzip() is None,'PPTX ZIP CRC passes')
    for name in names:
        if name.endswith(('.xml','.rels')):
            try:root=etree.fromstring(z.read(name))
            except etree.XMLSyntaxError:issues.append('Invalid XML: '+name);continue
            if name.endswith('.rels'):
                base='' if name=='_rels/.rels' else posixpath.dirname(posixpath.dirname(name))
                for rel in root:
                    if rel.get('TargetMode')=='External':continue
                    target=rel.get('Target','')
                    resolved=target.lstrip('/') if target.startswith('/') else posixpath.normpath(posixpath.join(base,target))
                    if resolved not in known:issues.append(f'Missing relationship target: {name} → {resolved}')
    check(not any(x.startswith(('Invalid XML','Missing relationship')) for x in issues),'All XML and internal relationships resolve')

p=Presentation(PPT);ref=Presentation(REF);pdf=fitz.open(PDF)
check(len(p.slides)==len(pdf)==len(manifest)==41,'41 pages: 34 main, 5 backup and 2 references')
check((p.slide_width,p.slide_height)==(ref.slide_width,ref.slide_height),'Exact reference canvas size')
check(len(pdf.get_toc())>30,'PDF navigation bookmarks present')
check(p.core_properties.author=='韦境','Updated author metadata')
check(p.core_properties.title=='大语言模型辅助的形式化验证恢复与证明增强方法研究','Updated thesis title metadata')
check(all(s.has_notes_slide for s in p.slides),'Speaker notes on every slide')

image_hashes={hashlib.sha256(sh.image.blob).hexdigest() for s in ref.slides for sh in s.shapes if sh.shape_type==13}
actual_hashes={hashlib.sha256(sh.image.blob).hexdigest() for s in p.slides for sh in s.shapes if sh.shape_type==13}
check(actual_hashes<=image_hashes,'All bitmap assets come directly from the reference deck')
check(sum(sh.has_table for s in p.slides for sh in s.shapes)>=12,'Data tables remain native PowerPoint tables')

texts=[]
for i,s in enumerate(p.slides):
    parts=[]
    ids=[]
    for sh in s.shapes:
        ids.append(sh.shape_id)
        if sh.has_text_frame:parts.append(sh.text)
        if sh.has_table:
            parts.extend(' '.join(c.text for c in row.cells) for row in sh.table.rows)
        if sh.shape_type!=13 and (sh.left<0 or sh.top<0 or sh.left+sh.width>p.slide_width+9144 or sh.top+sh.height>p.slide_height+9144):
            issues.append(f'Out-of-slide editable object on page {i+1}: {sh.name}')
    check(len(ids)==len(set(ids)),f'Page {i+1}: unique shape IDs')
    texts.append(norm('\n'.join(parts)))
    rendered=norm(pdf[i].get_text())
    for tx in manifest[i]['visible_text']:
        for cell in tx.split(' | '):
            if norm(cell) not in rendered:issues.append(f'PDF text mismatch page {i+1}: {cell[:70]}')
    if '\ufffd' in rendered:issues.append(f'Unicode replacement glyph on page {i+1}')

check(not any('PDF text mismatch' in x or 'replacement glyph' in x for x in issues),'All authored text survives PDF rendering and extraction')
check(not any('Out-of-slide' in x for x in issues),'Editable objects stay within the slide')
check(not any(x in ''.join(texts) for x in ['JasperGold','6,347','13.49M','SupportingContext']),'Old draft platform and experimental claims removed')

doc=Document(DOC)
tables=[[[c.text.strip() for c in row.cells] for row in t.rows] for t in doc.tables]
reference_map=json.loads((OUT/'制作源文件/references.json').read_text())
original_references={}
for paragraph in doc.paragraphs:
    match=re.match(r'^\[(\d+)\]\s*(.+)',paragraph.text)
    if match:original_references[int(match.group(1))]=match.group(2)
first_citations=[]
for slide in list(p.slides)[5:]:
    # Parse original spacing, and exclude RTL array indices such as id_d3[1].
    raw_text='\n'.join(sh.text for sh in slide.shapes if sh.has_text_frame)
    for index in re.findall(r'(?<![A-Za-z0-9_\]\[])\[([1-9]\d*)\]',raw_text):
        if int(index) not in first_citations:first_citations.append(int(index))
check(first_citations==list(range(1,10)),'PPT references numbered consecutively from page 6')
for reference in reference_map:
    original=original_references[reference['thesis_number']]
    entry=re.sub(r'^\[\d+\]\s*','',reference['entry'])
    check(norm(entry)==norm(original),f"Reference [{reference['number']}] retains thesis bibliographic format")
check(any('容易导致对应关系歧义' in norm(sh.text) and 'AssertionForge[1]' in norm(sh.text)
          for sh in p.slides[5].shapes if sh.has_text_frame),
      'Page 6 paper example and matching concern occupy one paragraph block')


def table_with(header):
    return next(t for t in tables if t[0]==header)


def on_page(page, needles, label):
    check(all(norm(x) in texts[page-1] for x in needles),label)


t=table_with(['条件','唯一故障','实例数','有效恢复','恢复率/%'])
recovery={r[0]:r for r in t[1:]}
on_page(24,[f"{recovery[k][3]}/{recovery[k][2]}" for k in ['结构化规格','泛化规格','仅日志']],
        'Main recovery counts match the thesis table')
t=table_with(['条件','有效恢复','重放尝试','重放token','历史实际尝试','历史实际token'])
on_page(24,[r[c] for r in t[1:] for c in (2,3)],'Recovery replay cost values match the thesis')
structured=next(r for r in t[1:] if r[0]=='结构化')
log=next(r for r in t[1:] if r[0]=='仅日志')
reduction=(1-int(structured[3].replace(',',''))/int(log[3].replace(',','')))*100
on_page(24,[f'{reduction:.1f}%'],'Token reduction is recomputed from thesis values')

t=table_with(['温度','条件','计划实例','可解析','有效恢复','语义假阳性','token'])
agg=[r for r in t[1:] if r[0]=='合计']
on_page(25,[f'{r[4]}/{r[2]}' for r in agg]+[f'{r[4]}/{r[3]}' for r in agg],
        'Alias results preserve both planned and parseable denominators')
t=table_with(['故障类别','温度','计划实例','可解析','正确诊断','安全有效动作'])
for key in ['RTL错误','性质错误']:
    rows=[r for r in t[1:] if r[0]==key]
    totals=[str(sum(int(r[j]) for r in rows)) for j in range(2,6)]
    on_page(26,totals,f'{key}: diagnosis totals match both temperatures')

t=table_with(['指标','核心批量','扩展批量','合并'])
on_page(27,[r[3] for r in t[1:]],'Batch counts match thesis merged column')
t=table_with(['温度','计划生成','有效工件','生成上界','Yices四目标全通过','PDR四目标全通过','token'])
on_page(29,['9999',t[-1][-1],'48/48','6/6'],'Limited artifact results preserve generated-artifact and run counts')
check('条件' in texts[28] and '自由环境' in texts[26],'Conditional proof scope is explicit')

t=table_with(['严格上界B','a_hic_03852','a_hic_03853','a_hic_03854','a_hic_03855','双引擎PASS数'])
for row in t[1:]:
    normalized=['通过' if c=='PASS' else c for c in row]
    on_page(38,[' '.join(normalized)],f'Full contract boundary row B={row[0]} matches thesis')

layout=json.loads((OUT/'制作源文件/layout_check.json').read_text())
check(not layout['overflows'],'No computed text/table overflow')
report={'passed':not issues,'main_slides':34,'backup_slides':5,'reference_slides':2,'checks':checks,'issues':issues,
        'pptx_bytes':PPT.stat().st_size,'pdf_bytes':PDF.stat().st_size,
        'source_sha256':{str(x.relative_to(ROOT)):hashlib.sha256(x.read_bytes()).hexdigest() for x in [REF,DOC]}}
(OUT/'制作源文件/verification.json').write_text(json.dumps(report,ensure_ascii=False,indent=2))
print(json.dumps({'passed':not issues,'checks':len(checks),'issues':issues},ensure_ascii=False,indent=2))
raise SystemExit(0 if not issues else 1)
