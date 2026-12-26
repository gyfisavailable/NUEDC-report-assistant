#!/usr/bin/env python3
# -*- coding: utf-8 -*-
import argparse
import json
import os
import re
import shutil
import sys
import zipfile
from docx import Document
from lxml import etree

import report_paths

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
NS_SPACE = '{http://www.w3.org/XML/1998/namespace}space'
BASE = report_paths.report_dir()
TEMPLATE = report_paths.template_path()

CN_NUM = ['一', '二', '三', '四', '五', '六', '七', '八', '九', '十']

SECTIONS = [
    ('系统方案', ['1. 方案选择与比较', '2. 整体方案描述']),
    ('理论分析与计算', []),
    ('电路与程序设计', ['1. 硬件电路设计', '2. 软件程序设计']),
    ('测试方案与测试结果', ['1. 测试环境', '2. 测试方案', '3. 测试结果与数据', '4. 测试结果分析']),
]


def q(tag):
    return '{%s}%s' % (W, tag)


def p_style(p):
    ppr = p.find(q('pPr'))
    if ppr is None:
        return ''
    ps = ppr.find(q('pStyle'))
    return ps.get(q('val')) if ps is not None else ''


def p_text(p):
    return ''.join(t.text or '' for t in p.iter(q('t')))


def clean_title(s):
    return re.sub(r'^\s*\d+(\.\d+)*(?:[.、]|\s)\s*', '', str(s))


def clean_caption(s):
    return re.sub(r'^\s*(图|表)\s*\d*\s*', '', str(s))


def _base_p(style_id):
    p = etree.Element(q('p'))
    pPr = etree.SubElement(p, q('pPr'))
    ps = etree.SubElement(pPr, q('pStyle'))
    ps.set(q('val'), style_id)
    return p, pPr


def _run(p, text, sz=None):
    r = etree.SubElement(p, q('r'))
    rPr = etree.SubElement(r, q('rPr'))
    rf = etree.SubElement(rPr, q('rFonts'))
    rf.set(q('hint'), 'eastAsia')
    if sz is not None:
        s = etree.SubElement(rPr, q('sz'))
        s.set(q('val'), str(sz))
        scs = etree.SubElement(rPr, q('szCs'))
        scs.set(q('val'), str(sz))
    t = etree.SubElement(r, q('t'))
    t.set(NS_SPACE, 'preserve')
    t.text = text


def _run_tnr(p, text, sz=None):
    r = etree.SubElement(p, q('r'))
    rPr = etree.SubElement(r, q('rPr'))
    rf = etree.SubElement(rPr, q('rFonts'))
    rf.set(q('ascii'), 'Times New Roman')
    rf.set(q('hAnsi'), 'Times New Roman')
    if sz is not None:
        s = etree.SubElement(rPr, q('sz'))
        s.set(q('val'), str(sz))
        scs = etree.SubElement(rPr, q('szCs'))
        scs.set(q('val'), str(sz))
    t = etree.SubElement(r, q('t'))
    t.set(NS_SPACE, 'preserve')
    t.text = text


NUM_RE = re.compile(r'^\d+(\.\d+)*\.?\s+')

STYLE_IND = {
    '20': {'left': 284, 'hanging': 284},
    '32': {'left': 708, 'hanging': 510},
}


def new_heading(style_id, text, numbered=False, before=None, after=None):
    p, pPr = _base_p(style_id)
    if not numbered:
        numPr = etree.SubElement(pPr, q('numPr'))
        numId = etree.SubElement(numPr, q('numId'))
        numId.set(q('val'), '0')
    sp = etree.SubElement(pPr, q('spacing'))
    if style_id == '32':
        sp.set(q('afterLines'), '0')
        sp.set(q('after'), '0')
    sp.set(q('line'), '440')
    sp.set(q('lineRule'), 'exact')
    if before is not None:
        sp.set(q('before'), str(before))
    if after is not None:
        sp.set(q('after'), str(after))
    ind = STYLE_IND.get(style_id)
    if ind:
        ie = etree.SubElement(pPr, q('ind'))
        for k, v in ind.items():
            ie.set(q(k), str(v))
    sz = 24 if style_id == '32' else None
    m = NUM_RE.match(text)
    if m:
        _run_tnr(p, m.group(0), sz)
        _run(p, text[m.end():], sz)
    else:
        _run(p, text, sz)
    return p


def set_heading_numbered_text(p, text):
    for r in p.findall(q('r')):
        p.remove(r)
    sz = 24 if p_style(p) == '32' else None
    m = NUM_RE.match(text)
    if m:
        _run_tnr(p, m.group(0), sz)
        _run(p, text[m.end():], sz)
    else:
        _run(p, text, sz)


def new_body(text):
    p, pPr = _base_p('afff9')
    sp = etree.SubElement(pPr, q('spacing'))
    sp.set(q('line'), '440')
    sp.set(q('lineRule'), 'exact')
    ind = etree.SubElement(pPr, q('ind'))
    ind.set(q('firstLine'), '480')
    _run(p, text)
    return p


def new_pic_placeholder(caption):
    p, pPr = _base_p('afff9')
    st = etree.SubElement(pPr, q('snapToGrid'))
    st.set(q('val'), '0')
    sp = etree.SubElement(pPr, q('spacing'))
    sp.set(q('beforeLines'), '30')
    sp.set(q('before'), '97')
    sp.set(q('line'), '240')
    sp.set(q('lineRule'), 'auto')
    ind = etree.SubElement(pPr, q('ind'))
    ind.set(q('firstLineChars'), '0')
    ind.set(q('firstLine'), '0')
    jc = etree.SubElement(pPr, q('jc'))
    jc.set(q('val'), 'center')
    _run(p, '【此处插入：图片：%s】' % caption)
    return p


def new_caption(num, caption, prefix='图'):
    p, pPr = _base_p('afffb')
    sp = etree.SubElement(pPr, q('spacing'))
    sp.set(q('beforeLines'), '20')
    sp.set(q('before'), '65')
    sp.set(q('afterLines'), '20')
    sp.set(q('after'), '65')
    _run(p, '%s %d %s' % (prefix, num, caption))
    return p


def new_table(nrows, ncols):
    nrows = max(int(nrows), 1)
    ncols = max(int(ncols), 1)
    tbl = etree.Element(q('tbl'))
    tblPr = etree.SubElement(tbl, q('tblPr'))
    tw = etree.SubElement(tblPr, q('tblW'))
    tw.set(q('w'), '9228')
    tw.set(q('type'), 'dxa')
    tj = etree.SubElement(tblPr, q('jc'))
    tj.set(q('val'), 'center')
    tl = etree.SubElement(tblPr, q('tblLayout'))
    tl.set(q('type'), 'fixed')
    grid = etree.SubElement(tbl, q('tblGrid'))
    col_w = 9228 // ncols
    for _ in range(ncols):
        gc = etree.SubElement(grid, q('gridCol'))
        gc.set(q('w'), str(col_w))
    for ri in range(nrows):
        tr = etree.SubElement(tbl, q('tr'))
        trPr = etree.SubElement(tr, q('trPr'))
        tj2 = etree.SubElement(trPr, q('jc'))
        tj2.set(q('val'), 'center')
        for _ in range(ncols):
            tc = etree.SubElement(tr, q('tc'))
            tcPr = etree.SubElement(tc, q('tcPr'))
            tcw = etree.SubElement(tcPr, q('tcW'))
            tcw.set(q('w'), str(col_w))
            tcw.set(q('type'), 'dxa')
            tcb = etree.SubElement(tcPr, q('tcBorders'))

            def _bd(name, sz):
                b = etree.SubElement(tcb, q(name))
                b.set(q('val'), 'single')
                b.set(q('sz'), str(sz))
                b.set(q('space'), '0')
                b.set(q('color'), 'auto')

            if ri == 0:
                _bd('top', 12)
                _bd('bottom', 6)
            if ri == nrows - 1:
                _bd('bottom', 12)
            va = etree.SubElement(tcPr, q('vAlign'))
            va.set(q('val'), 'center')
            p = etree.SubElement(tc, q('p'))
            pPr = etree.SubElement(p, q('pPr'))
            sp = etree.SubElement(pPr, q('spacing'))
            sp.set(q('afterLines'), '0')
            sp.set(q('after'), '0')
            sp.set(q('line'), '240')
            sp.set(q('lineRule'), 'auto')
            pj = etree.SubElement(pPr, q('jc'))
            pj.set(q('val'), 'center')
    return tbl


def ensure_styles(doc, log):
    try:
        with zipfile.ZipFile(TEMPLATE) as z:
            tstyles = etree.fromstring(z.read('word/styles.xml'))
    except Exception:
        return
    st_el = doc.styles.element
    existing = set()
    for st in st_el.findall(q('style')):
        sid = st.get(q('styleId'))
        if sid:
            existing.add(sid)
    added = []
    for st in tstyles.findall(q('style')):
        sid = st.get(q('styleId'))
        if sid and sid not in existing:
            st_el.append(st)
            existing.add(sid)
            added.append(sid)
    if added:
        log('已补全文档缺失样式：%s' % ', '.join(added))


def safe_save(doc, target, log):
    try:
        doc.save(target)
        return True
    except PermissionError:
        log('错误：无法写入 %s' % target)
        log('目标文件可能正被 Word 或其他程序占用，或为只读属性。')
        log('请先关闭 Word 中打开的该文档（删除 ~$ 临时锁文件），然后重试。')
        return False
    except OSError as ex:
        log('错误：写入文件失败：%s' % ex)
        return False


def check_writable(target, log):
    try:
        if os.path.exists(target) and not os.access(target, os.W_OK):
            log('错误：目标文件不可写（可能正被 Word 打开或为只读）：%s' % target)
            log('请先关闭 Word 中的该文档，然后重试。')
            return False
    except OSError:
        pass
    return True


def replace_title(p, text):
    runs = p.findall(q('r'))
    if not runs:
        _run(p, text)
        return
    first = runs[0]
    ts = first.findall(q('t'))
    if ts:
        ts[0].text = text
        for extra in ts[1:]:
            first.remove(extra)
    else:
        t = etree.SubElement(first, q('t'))
        t.set(NS_SPACE, 'preserve')
        t.text = text
    for r in runs[1:]:
        p.remove(r)


def clear_keep_label(p):
    runs = p.findall(q('r'))
    if not runs:
        return
    first = runs[0]
    for r in runs[1:]:
        p.remove(r)
    ts = first.findall(q('t'))
    for t in ts[1:]:
        first.remove(t)


def insert_before(ref_elem, elems):
    for el in elems:
        ref_elem.addprevious(el)


def insert_after(anchor_elem, elems):
    for el in elems:
        anchor_elem.addnext(el)
        anchor_elem = el
    return anchor_elem if elems else anchor_elem


def add_page_break_before(p):
    ppr = p.find(q('pPr'))
    if ppr is None:
        ppr = etree.Element(q('pPr'))
        p.insert(0, ppr)
    if ppr.find(q('pageBreakBefore')) is not None:
        return
    pb = etree.Element(q('pageBreakBefore'))
    ps = ppr.find(q('pStyle'))
    if ps is not None:
        ps.addnext(pb)
    else:
        ppr.insert(0, pb)


def remove_page_break_before(p):
    ppr = p.find(q('pPr'))
    if ppr is None:
        return
    pb = ppr.find(q('pageBreakBefore'))
    if pb is not None:
        ppr.remove(pb)


def ensure_page_breaks(body, ref_heading):
    first = True
    for c in body:
        if c.tag == q('p') and p_style(c) == '1':
            if first:
                add_page_break_before(c)
                first = False
            else:
                remove_page_break_before(c)
        if c is ref_heading:
            break


def find_by_style(body, style_id):
    for c in body:
        if c.tag == q('p') and p_style(c) == style_id:
            return c
    return None


def parse_sections(raw):
    h1_list = []
    for sec in raw or []:
        if isinstance(sec, (list, tuple)):
            name = clean_title(sec[0] if len(sec) > 0 else '')
            blocks_raw = sec[1] if len(sec) > 1 else []
            h1_body = sec[2] if len(sec) > 2 else None
        else:
            name = clean_title(sec)
            blocks_raw = []
            h1_body = None
        blocks = []
        for b in blocks_raw:
            if isinstance(b, dict):
                if 'fig' in b:
                    cap = clean_caption(b['fig'])
                    if cap:
                        blocks.append({'fig': cap})
                elif 't2' in b:
                    t2 = clean_title(b.get('t2'))
                    subs = []
                    for s in (b.get('blocks') or []):
                        if isinstance(s, dict):
                            if 'fig' in s:
                                cap = clean_caption(s['fig'])
                                if cap:
                                    subs.append({'fig': cap})
                            elif 't3' in s:
                                t3 = clean_title(s.get('t3'))
                                if t3:
                                    subs.append({'t3': t3, 'body': s.get('body')})
                    if t2:
                        blocks.append({'t2': t2, 'blocks': subs, 'body': b.get('body')})
            elif isinstance(b, (list, tuple)) and len(b) >= 1:
                t2 = clean_title(b[0])
                subs = [{'t3': clean_title(x)} for x in (b[1] if len(b) > 1 else []) if clean_title(x)]
                if t2:
                    blocks.append({'t2': t2, 'blocks': subs, 'body': None})
        if name:
            h1_list.append([name, blocks, h1_body])
    return h1_list


FIG_LINE_RE = re.compile(r'^\s*《(.+?)》\s*$')
TABLE_LINE_RE = re.compile(r'^\s*\[(.+?)\]\s*$')


def body_paras(body, placeholder='点击输入正文'):
    paras = []
    if body is None:
        paras.append(new_body(placeholder))
        return paras
    for ln in str(body).split('\n'):
        ln = ln.strip()
        if not ln:
            continue
        m = FIG_LINE_RE.match(ln)
        if m:
            cap = clean_caption(m.group(1))
            if cap:
                paras.append(new_pic_placeholder(cap))
                paras.append(new_caption(0, cap))
            continue
        m = TABLE_LINE_RE.match(ln)
        if m:
            parts = [x.strip() for x in re.split(r'[,，]', m.group(1))]
            title = parts[0] if parts else '表格'
            rows = cols = None
            if len(parts) > 1:
                try:
                    rows = int(parts[1])
                except ValueError:
                    rows = None
            if len(parts) > 2:
                try:
                    cols = int(parts[2])
                except ValueError:
                    cols = None
            if rows and cols and rows > 0 and cols > 0:
                paras.append(new_caption(0, clean_caption(title), prefix='表'))
                paras.append(new_table(rows, cols))
            else:
                paras.append(new_body(ln))
            continue
        paras.append(new_body(ln))
    return paras


def build_h2_elems(blk):
    elems = [new_heading('20', blk['t2'], before=65, after=65)]
    elems.extend(body_paras(blk.get('body')))
    for sub in blk.get('blocks') or []:
        if 'fig' in sub:
            elems.append(new_pic_placeholder(sub['fig']))
            elems.append(new_caption(0, sub['fig']))
        elif 't3' in sub:
            elems.append(new_heading('32', sub['t3']))
            elems.extend(body_paras(sub.get('body')))
    return elems


def build_h1_elems(name, blocks, h1_body=None):
    elems = [new_heading('1', name, numbered=True)]
    elems.extend(body_paras(h1_body))
    for blk in blocks:
        if 'fig' in blk:
            elems.append(new_pic_placeholder(blk['fig']))
            elems.append(new_caption(0, blk['fig']))
        elif 't2' in blk:
            elems.extend(build_h2_elems(blk))
    return elems


def set_after_label(p, content):
    runs = p.findall(q('r'))
    if not runs:
        return
    first = runs[0]
    for r in runs[1:]:
        p.remove(r)
    ts = first.findall(q('t'))
    for t in ts[1:]:
        first.remove(t)
    r = etree.SubElement(p, q('r'))
    rPr = etree.SubElement(r, q('rPr'))
    rf = etree.SubElement(rPr, q('rFonts'))
    rf.set(q('hint'), 'eastAsia')
    t = etree.SubElement(r, q('t'))
    t.set(NS_SPACE, 'preserve')
    t.text = content


def node_last_elem(node):
    if node['children']:
        return node_last_elem(node['children'][-1])
    if node['body']:
        return node['body'][-1]
    return node['elem']


def replace_node_body(node, body):
    for el in node['body']:
        parent = el.getparent()
        if parent is not None:
            parent.remove(el)
    node['body'] = []
    paras = body_paras(body)
    if paras:
        ref = node['elem']
        for p in paras:
            ref.addnext(p)
            ref = p
        node['body'] = paras


def ensure_heading_ind(p):
    ind = STYLE_IND.get(p_style(p))
    if not ind:
        return
    ppr = p.find(q('pPr'))
    if ppr is None:
        return
    if ppr.find(q('ind')) is not None:
        return
    ie = etree.Element(q('ind'))
    for k, v in ind.items():
        ie.set(q(k), str(v))
    sp = ppr.find(q('spacing'))
    if sp is not None:
        sp.addnext(ie)
    else:
        ppr.append(ie)


def renumber_doc(body, ref_heading, title_para, abs_kw):
    h2n = 0
    h3n = 0
    fign = 0
    tabn = 0
    for c in body:
        if c is ref_heading:
            break
        if c is title_para or c in abs_kw:
            continue
        if c.tag != q('p'):
            continue
        st = p_style(c)
        if st == '1':
            h2n = 0
            h3n = 0
        elif st == '20':
            h2n += 1
            h3n = 0
            ensure_heading_ind(c)
            set_heading_numbered_text(c, '%d. %s' % (h2n, clean_title(p_text(c))))
        elif st == '32':
            h3n += 1
            ensure_heading_ind(c)
            set_heading_numbered_text(c, '%d.%d %s' % (h2n, h3n, clean_title(p_text(c))))
        elif st == 'afffb':
            t = p_text(c)
            if re.match(r'^图\s*\d+\s*', t):
                fign += 1
                replace_title(c, '图 %d %s' % (fign, clean_caption(t)))
            elif re.match(r'^表\s*\d+\s*', t):
                tabn += 1
                replace_title(c, '表 %d %s' % (tabn, clean_caption(t)))


def find_abs_kw(body, title_para, ref_heading):
    children = list(body)
    ti = children.index(title_para)
    ri = children.index(ref_heading)
    abs_kw = []
    for c in children[ti + 1:ri]:
        if c.tag != q('p'):
            continue
        ptext = p_text(c)
        if ptext.startswith('摘要') or ptext.startswith('关键词'):
            abs_kw.append(c)
    return abs_kw


def generate_new(target, main_title, h1_list, log, abstract=None, keywords=None):
    doc = Document(target)
    ensure_styles(doc, log)
    body = doc.element.body
    title_para = find_by_style(body, 'afffc')
    if title_para is None:
        log('错误：模板中未找到主标题段。')
        return False
    ref_heading = None
    for c in body:
        if c.tag == q('p') and p_style(c) == '1' and '参考文献' in p_text(c):
            ref_heading = c
            break
    if ref_heading is None:
        log('错误：模板中未找到「参考文献」一级标题。')
        return False
    abs_kw = find_abs_kw(body, title_para, ref_heading)
    for c in list(body):
        if c is ref_heading:
            break
        if c is title_para or c in abs_kw:
            continue
        body.remove(c)
    for p in abs_kw:
        clear_keep_label(p)
    if abstract is not None and abs_kw:
        set_after_label(abs_kw[0], abstract)
    if keywords is not None and len(abs_kw) > 1:
        set_after_label(abs_kw[1], keywords)
    replace_title(title_para, main_title)
    elems = []
    for sec in h1_list:
        name = sec[0]
        blocks = sec[1] if len(sec) > 1 else []
        h1_body = sec[2] if len(sec) > 2 else None
        elems.extend(build_h1_elems(name, blocks, h1_body))
    insert_before(ref_heading, elems)
    renumber_doc(body, ref_heading, title_para, abs_kw)
    ensure_page_breaks(body, ref_heading)
    return safe_save(doc, target, log)


def match_lists(config_entries, doc_nodes):
    avail = list(doc_nodes)
    total = len(config_entries)
    pairs = []
    for i, entry in enumerate(config_entries):
        key = clean_title(entry[0])
        idx = next((k for k, n in enumerate(avail) if clean_title(n['text']) == key), None)
        if idx is None and len(avail) == (total - i):
            idx = 0
        if idx is None:
            pairs.append((entry, None))
        else:
            pairs.append((entry, avail.pop(idx)))
    return pairs, avail


def parse_doc_tree(body, ref_heading, title_para, abs_kw):
    root = {'children': []}
    cur_h1 = None
    cur_h2 = None
    cur_h3 = None

    def attach(el):
        if cur_h3 is not None:
            cur_h3['body'].append(el)
        elif cur_h2 is not None:
            cur_h2['body'].append(el)
        elif cur_h1 is not None:
            cur_h1['body'].append(el)

    for c in body:
        if c is ref_heading:
            break
        if c is title_para or c in abs_kw:
            continue
        if c.tag != q('p'):
            attach(c)
            continue
        st = p_style(c)
        if st == '1':
            cur_h1 = {'elem': c, 'text': p_text(c), 'children': [], 'body': []}
            root['children'].append(cur_h1)
            cur_h2 = None
            cur_h3 = None
        elif st == '20' and cur_h1 is not None:
            cur_h2 = {'elem': c, 'text': p_text(c), 'children': [], 'body': []}
            cur_h1['children'].append(cur_h2)
            cur_h3 = None
        elif st == '32' and cur_h2 is not None:
            cur_h3 = {'elem': c, 'text': p_text(c), 'children': [], 'body': []}
            cur_h2['children'].append(cur_h3)
        else:
            attach(c)
    return root


def collect_node_elems(node):
    elems = [node['elem']] + list(node['body'])
    for child in node['children']:
        elems.extend(collect_node_elems(child))
    return elems


def delete_doc_node(node):
    for el in collect_node_elems(node):
        parent = el.getparent()
        if parent is not None:
            parent.remove(el)


def reconcile_children(node, config_blocks, log, fig_check):
    doc_children = list(node['children'])
    anchor = node['elem']
    consumed = 0

    def delete_remaining():
        nonlocal consumed
        while consumed < len(doc_children):
            log('删除标题：%s（含其下内容）' % doc_children[consumed]['text'])
            delete_doc_node(doc_children[consumed])
            consumed += 1

    for blk in config_blocks:
        if 't2' in blk:
            key = clean_title(blk['t2'])
            idx = next((i for i in range(consumed, len(doc_children))
                        if clean_title(doc_children[i]['text']) == key), None)
            if idx is None:
                anchor = insert_after(anchor, build_h2_elems(blk))
                continue
            for d in doc_children[consumed:idx]:
                log('删除标题：%s（含其下内容）' % d['text'])
                delete_doc_node(d)
            child = doc_children[idx]
            consumed = idx + 1
            replace_title(child['elem'], blk['t2'])
            if blk.get('body') is not None:
                replace_node_body(child, blk['body'])
            reconcile_children(child, blk.get('blocks') or [], log, fig_check)
            anchor = node_last_elem(child)
        elif 't3' in blk:
            key = clean_title(blk['t3'])
            idx = next((i for i in range(consumed, len(doc_children))
                        if clean_title(doc_children[i]['text']) == key), None)
            if idx is None:
                anchor = insert_after(anchor, [new_heading('32', blk['t3'])] + body_paras(blk.get('body')))
                continue
            for d in doc_children[consumed:idx]:
                log('删除标题：%s（含其下内容）' % d['text'])
                delete_doc_node(d)
            child = doc_children[idx]
            consumed = idx + 1
            replace_title(child['elem'], blk['t3'])
            if blk.get('body') is not None:
                replace_node_body(child, blk['body'])
            anchor = node_last_elem(child)
        elif 'fig' in blk:
            if fig_check(blk['fig']):
                log('图注「%s」已存在，跳过重复插入' % blk['fig'])
            else:
                anchor = insert_after(anchor, [new_pic_placeholder(blk['fig']), new_caption(0, blk['fig'])])
    delete_remaining()


def generate_modify(target, main_title, h1_list, log, abstract=None, keywords=None):
    doc = Document(target)
    ensure_styles(doc, log)
    body = doc.element.body
    title_para = find_by_style(body, 'afffc')
    ref_heading = None
    for c in body:
        if c.tag == q('p') and p_style(c) == '1' and '参考文献' in p_text(c):
            ref_heading = c
            break
    if ref_heading is None:
        log('错误：文档中未找到「参考文献」一级标题。')
        return False
    abs_kw = find_abs_kw(body, title_para, ref_heading) if title_para is not None else []

    def fig_check(caption):
        cap = clean_caption(caption)
        for c in body:
            if c is ref_heading:
                break
            if c.tag != q('p'):
                continue
            if p_style(c) == 'afffb' and clean_caption(p_text(c)) == cap:
                return True
        return False

    root = parse_doc_tree(body, ref_heading, title_para, abs_kw)
    pairs, extra = match_lists(h1_list, root['children'])
    for entry, node in pairs:
        if node is None:
            insert_before(ref_heading, build_h1_elems(entry[0], entry[1], entry[2] if len(entry) > 2 else None))
            log('新增一级标题：%s' % entry[0])
        else:
            if clean_title(node['text']) != clean_title(entry[0]):
                log('一级标题改名：%s → %s' % (node['text'], entry[0]))
            replace_title(node['elem'], entry[0])
            if len(entry) > 2 and entry[2] is not None:
                replace_node_body(node, entry[2])
            reconcile_children(node, entry[1], log, fig_check)
    for kept in extra:
        log('删除一级标题：%s（含其下内容）' % kept['text'])
        delete_doc_node(kept)
    if title_para is not None and main_title:
        replace_title(title_para, main_title)
    if abstract is not None and abs_kw and abs_kw[0] is not None:
        set_after_label(abs_kw[0], abstract)
    if keywords is not None and len(abs_kw) > 1:
        set_after_label(abs_kw[1], keywords)
    renumber_doc(body, ref_heading, title_para, abs_kw)
    ensure_page_breaks(body, ref_heading)
    return safe_save(doc, target, log)


def generate(cfg, log=print):
    tid = report_paths.sanitize_filename_component(cfg.get('tid'))
    main_title = str(cfg.get('main_title') or '').strip()
    h1_list = parse_sections(cfg.get('sections'))

    if not tid:
        log('错误：未填写题号，或题号包含无效字符。')
        return False
    if not main_title:
        log('错误：未填写主标题。')
        return False
    if not os.path.isfile(TEMPLATE):
        log('错误：找不到模板 %s' % TEMPLATE)
        return False

    os.makedirs(BASE, exist_ok=True)
    fdir = os.path.join(BASE, tid)
    os.makedirs(fdir, exist_ok=True)
    target_name = report_paths.normalize_report_name(cfg.get('target_name'))
    if not target_name:
        target_name = '%s报告' % tid
    target = os.path.join(fdir, target_name + '.docx')

    modify_mode = bool(cfg.get('modify')) and os.path.isfile(target)
    abstract = cfg.get('abstract')
    keywords = cfg.get('keywords')
    if not check_writable(target, log):
        return False
    if modify_mode:
        log('修改模式：在已有文档基础上更新标题结构与正文')
        ok = generate_modify(target, main_title, h1_list, log, abstract, keywords)
    else:
        try:
            shutil.copy(TEMPLATE, target)
        except PermissionError:
            log('错误：无法覆盖 %s' % target)
            log('目标文件可能正被 Word 或其他程序占用，或为只读属性，请关闭后重试。')
            return False
        except OSError as ex:
            log('错误：复制模板失败：%s' % ex)
            return False
        log('已从模板创建：%s' % target)
        ok = generate_new(target, main_title, h1_list, log, abstract, keywords)

    if not ok:
        return False
    log('')
    log('已写入：%s' % target)
    log('')
    log('生成的大小标题结构：')
    log('【%s】' % main_title)
    fign = 0
    for idx, sec in enumerate(h1_list):
        name = sec[0]
        blocks = sec[1] if len(sec) > 1 else []
        log('%s、%s' % (CN_NUM[idx], name))
        h2n = 0
        for blk in blocks:
            if 't2' in blk:
                h2n += 1
                log('  %d. %s' % (h2n, blk['t2']))
                h3n = 0
                for sub in blk['blocks']:
                    if 't3' in sub:
                        h3n += 1
                        log('    %d.%d %s' % (h2n, h3n, sub['t3']))
                    elif 'fig' in sub:
                        fign += 1
                        log('    [图 %d] %s' % (fign, sub['fig']))
            elif 'fig' in blk:
                fign += 1
                log('  [图 %d] %s' % (fign, blk['fig']))
    log('%s、参考文献' % CN_NUM[len(h1_list)])
    return True


def collect_section(name, defaults):
    print()
    print('【%s】' % name)
    if defaults:
        print('  默认标题（直接回车即采用）：')
        for d in defaults:
            print('    ' + d)
    print('  或输入你的标题：每行一个标题2；行首加空格或Tab的行 = 该标题2下的标题3；空行结束。')
    lines = []
    while True:
        try:
            line = input()
        except EOFError:
            break
        if line.strip() == '':
            break
        lines.append(line.rstrip())
    if not lines:
        result = []
        for d in defaults:
            m = re.match(r'^(\d+)\.\s*(.*)$', d)
            result.append([m.group(2) if m else d, []])
        return result
    result = []
    for line in lines:
        indented = line[:1] in (' ', '\t') or line.startswith('\u3000')
        title = clean_title(line.strip())
        if not title:
            continue
        if indented and result:
            result[-1][1].append(title)
        else:
            result.append([title, []])
    return result


def main_cli():
    print('=' * 44)
    print('  NUEDC 报告大小标题生成工具（命令行）')
    print('=' * 44)
    tid = input('题号（如 2026C）：').strip()
    if not tid:
        print('未输入题号，退出。')
        return
    main_title = input('赛题主标题（如：基于无线通信的数字钥匙实验系统）：').strip()
    if not main_title:
        print('未输入主标题，退出。')
        return
    sections = []
    for name, defaults in SECTIONS:
        sections.append([name, collect_section(name, defaults)])
    print()
    extra_ans = input('是否补充额外的一级标题（如 误差分析、附录）？[y/N]：').strip().lower()
    if extra_ans in ('y', 'yes'):
        print('输入额外一级标题，每行一个，空行结束：')
        while True:
            try:
                line = input()
            except EOFError:
                break
            if line.strip() == '':
                break
            sections.append([clean_title(line.strip()), []])
    cfg = {
        'tid': tid,
        'main_title': main_title,
        'sections': sections,
        'target_name': None,
    }
    generate(cfg)


def main():
    global BASE, TEMPLATE
    ap = argparse.ArgumentParser(description='NUEDC 报告大小标题生成工具')
    ap.add_argument('--config', help='JSON 配置文件路径（非交互模式）')
    ap.add_argument('--output-dir', help='报告输出根目录（默认读取 NUEDC_REPORT_DIR）')
    ap.add_argument('--template', help='报告模板 .docx 路径（默认读取 NUEDC_REPORT_TEMPLATE）')
    args = ap.parse_args()
    if args.output_dir:
        BASE = os.path.abspath(os.path.expanduser(args.output_dir))
    if args.template:
        TEMPLATE = os.path.abspath(os.path.expanduser(args.template))
    if args.config:
        try:
            with open(args.config, 'r', encoding='utf-8') as f:
                cfg = json.load(f)
        except Exception as ex:
            print('读取配置文件失败：%s' % ex)
            sys.exit(1)
        ok = generate(cfg)
        sys.exit(0 if ok else 1)
    main_cli()


if __name__ == '__main__':
    main()
