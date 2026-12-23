# -*- coding: utf-8 -*-
"""生成 Word 版简历。用法：python export_docx.py state.json out.docx"""
import base64
import io
import json
import sys

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

INK = RGBColor(0x1A, 0x18, 0x14)
ACCENT = RGBColor(0xB0, 0x3A, 0x2E)
MUTED = RGBColor(0x8A, 0x83, 0x78)
LV = ['', '了解', '一般', '熟练', '精通', '专家']
CN = ['零', '一', '二', '三', '四', '五', '六', '七', '八', '九']


def set_font(run, size=10.5, bold=False, color=INK, east='宋体'):
    run.font.name = 'Times New Roman'
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    run._element.rPr.rFonts.set(qn('w:eastAsia'), east)


def heading(doc, text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10)
    p.paragraph_format.space_after = Pt(4)
    r = p.add_run(text)
    set_font(r, size=12, bold=True, color=ACCENT, east='黑体')
    pPr = p._p.get_or_add_pPr()
    pbdr = OxmlElement('w:pBdr')
    bottom = OxmlElement('w:bottom')
    bottom.set(qn('w:val'), 'single')
    bottom.set(qn('w:sz'), '6')
    bottom.set(qn('w:space'), '2')
    bottom.set(qn('w:color'), 'B03A2E')
    pbdr.append(bottom)
    pPr.append(pbdr)
    return p


def kv(doc, k, v):
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(2)
    r1 = p.add_run(k + '：')
    set_font(r1, bold=True)
    r2 = p.add_run(str(v))
    set_font(r2)
    return p


def bullets(doc, items):
    for it in items:
        if it and str(it).strip():
            p = doc.add_paragraph(style='List Bullet')
            r = p.add_run(str(it).strip())
            set_font(r)
            p.paragraph_format.space_after = Pt(2)


def join_fields(parts):
    return ' · '.join(x for x in parts if x and str(x).strip())


def main():
    if len(sys.argv) < 3:
        print('usage: export_docx.py state.json out.docx')
        sys.exit(2)
    with open(sys.argv[1], 'r', encoding='utf-8') as fp:
        state = json.load(fp)
    fields = state.get('fields') or {}
    lists = state.get('lists') or {}

    def lv(n):
        try:
            return LV[max(1, min(5, int(n or 3)))]
        except Exception:
            return LV[3]

    doc = Document()
    sec = doc.sections[0]
    sec.page_width, sec.page_height = Cm(21), Cm(29.7)
    sec.top_margin = sec.bottom_margin = Cm(2.2)
    sec.left_margin = sec.right_margin = Cm(2.6)
    normal = doc.styles['Normal']
    normal.font.name = 'Times New Roman'
    normal.font.size = Pt(10.5)
    normal.element.rPr.rFonts.set(qn('w:eastAsia'), '宋体')

    name = (fields.get('name') or '【姓名】').strip()
    tp = doc.add_paragraph()
    tp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    tp.paragraph_format.space_after = Pt(2)
    r = tp.add_run(name)
    set_font(r, size=22, bold=True, east='黑体')
    if fields.get('intent') or fields.get('job'):
        ip = doc.add_paragraph()
        ip.alignment = WD_ALIGN_PARAGRAPH.CENTER
        ip.paragraph_format.space_after = Pt(6)
        r = ip.add_run('求职意向：' + (fields.get('intent') or fields.get('job')).strip())
        set_font(r, size=11, color=MUTED)

    heading(doc, '一、个人基本情况')
    basics = [('性别', 'gender'), ('出生年月', 'birth'), ('民族', 'nation'), ('籍贯', 'origin'),
              ('政治面貌', 'politics'), ('最高学历', 'degree'), ('电话', 'phone'), ('邮箱', 'email'),
              ('现居', 'city')]
    for label, key in basics:
        if fields.get(key):
            kv(doc, label, fields[key])

    heading(doc, '二、求职意向')
    objs = [('意向岗位', 'intent' if fields.get('intent') else 'job'), ('期望城市', 'city2'),
            ('期望薪资', 'salary'), ('工作性质', 'workType'), ('到岗时间', 'onboard')]
    any_o = False
    for label, key in objs:
        if fields.get(key):
            kv(doc, label, fields[key])
            any_o = True
    if fields.get('decl'):
        kv(doc, '求职宣言', fields['decl'])
        any_o = True
    if not any_o:
        kv(doc, '（待填写）', '')

    heading(doc, '三、教育背景')
    if fields.get('school'):
        kv(doc, '毕业院校', fields['school'])
    for i, e in enumerate(lists.get('edus') or [], 1):
        line = join_fields([e.get('school'), e.get('degree'), e.get('major'), e.get('time')])
        if line:
            kv(doc, '教育经历 %d' % i, line)
        if e.get('courses'):
            kv(doc, '主修课程', e['courses'])

    heading(doc, '四、特长技能')
    for s in list(lists.get('skillsA') or []) + list(lists.get('skillsB') or []):
        if s.get('name'):
            kv(doc, s['name'], lv(s.get('lv')))

    heading(doc, '五、项目经历')
    for i, p in enumerate(lists.get('projects') or [], 1):
        line = join_fields([p.get('name'), p.get('role'), p.get('time')])
        if line:
            kv(doc, '项目 %d' % i, line)
        if p.get('desc'):
            kv(doc, '简介', p['desc'])
        bullets(doc, p.get('bullets') or [])

    heading(doc, '六、社会实践经历')
    for s in lists.get('socials') or []:
        line = join_fields([s.get('name'), s.get('role'), s.get('time')])
        if line:
            kv(doc, '实践', line)

    heading(doc, '七、培训 / 工作经历')
    for w in lists.get('works') or []:
        line = join_fields([w.get('name'), w.get('role'), w.get('time')])
        if line:
            kv(doc, '工作', line)

    heading(doc, '八、荣誉奖励')
    for h in lists.get('honors') or []:
        line = join_fields([h.get('y'), h.get('t')])
        if line:
            kv(doc, '荣誉', line)

    heading(doc, '九、自我评价 / 兴趣爱好')
    if fields.get('selfEval'):
        kv(doc, '自我评价', fields['selfEval'])
    if fields.get('hobby'):
        kv(doc, '兴趣爱好', fields['hobby'])
    for c in lists.get('customs') or []:
        if c.get('title') and c.get('content'):
            heading(doc, c['title'])
            for ln in str(c['content']).split('\n'):
                if ln.strip():
                    kv(doc, '', ln.strip())

    heading(doc, '附件清单')
    for i, a in enumerate(lists.get('appendix') or [], 1):
        num = CN[i] if i < 10 else str(i)
        line = join_fields([a.get('name'), a.get('org'), (a.get('count') + ' 份') if a.get('count') else ''])
        if line:
            kv(doc, num, line)

    if state.get('sign'):
        try:
            data = state['sign'].split(',', 1)[1]
            img = io.BytesIO(base64.b64decode(data))
            sp = doc.add_paragraph()
            sp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            sp.add_run().add_picture(img, height=Cm(1.8))
            pp = doc.add_paragraph()
            pp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
            r = pp.add_run('承诺人（签名）：' + name)
            set_font(r)
        except Exception:
            pass

    doc.save(sys.argv[2])


if __name__ == '__main__':
    main()
