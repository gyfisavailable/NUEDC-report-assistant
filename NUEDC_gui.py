#!/usr/bin/env python3
# -*- coding: utf-8 -*-
import json
import os
import re
import subprocess
import sys
import tkinter as tk
import zipfile
from tkinter import messagebox, scrolledtext, ttk
from xml.etree import ElementTree as ET

import report_paths

HERE = os.path.dirname(os.path.abspath(__file__))
TOOL_SCRIPT = os.path.join(HERE, 'NUEDC_tool.py')
CONFIG_DIR = report_paths.config_dir()
WIN_CFG = os.path.join(CONFIG_DIR, 'last_config.json')
REPORT_WIN = report_paths.report_dir()
TEMPLATE_PATH = report_paths.template_path()

WNS = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'


def _clean_title(s):
    return re.sub(r'^\s*\d+(\.\d+)*(?:[.、]|\s)\s*', '', str(s)).strip()


def _clean_caption(s):
    return re.sub(r'^\s*(图|表)\s*\d*\s*', '', str(s)).strip()


def read_docx_structure(path):
    with zipfile.ZipFile(path) as z:
        xml = z.read('word/document.xml')
    root = ET.fromstring(xml)
    body = root.find(WNS + 'body')
    items = []
    main_title = ''
    abstract = ''
    keywords = ''
    cur_h1 = None
    cur_t2 = None
    cur_t3 = None
    pending_table_title = ''

    def add_body(line):
        if cur_t3 is not None:
            cur_t3['body'] += line
        elif cur_t2 is not None:
            cur_t2['body'] += line
        elif cur_h1 is not None:
            cur_h1[2] += line

    for child in body:
        tag = child.tag
        if tag == WNS + 'tbl':
            trs = child.findall(WNS + 'tr')
            rows = len(trs)
            cols = len(trs[0].findall(WNS + 'tc')) if trs else 0
            title = pending_table_title or '表格'
            pending_table_title = ''
            add_body('[%s,%d,%d]\n' % (title, rows, cols))
            continue
        if tag != WNS + 'p':
            continue
        p = child
        style = ''
        ppr = p.find(WNS + 'pPr')
        if ppr is not None:
            ps = ppr.find(WNS + 'pStyle')
            if ps is not None:
                style = ps.get(WNS + 'val') or ''
        text = ''.join(t.text or '' for t in p.iter(WNS + 't')).strip()
        if style == 'afffc' and not main_title:
            main_title = text
            continue
        if style == '1':
            name = _clean_title(text)
            if not name:
                continue
            if '参考文献' in text:
                break
            cur_h1 = [name, [], '']
            items.append(cur_h1)
            cur_t2 = None
            cur_t3 = None
        elif style == '20' and cur_h1 is not None:
            t2 = _clean_title(text)
            if not t2:
                continue
            cur_t2 = {'t2': t2, 'blocks': [], 'body': ''}
            cur_h1[1].append(cur_t2)
            cur_t3 = None
        elif style == '32' and cur_t2 is not None:
            t3 = _clean_title(text)
            if not t3:
                continue
            cur_t3 = {'t3': t3, 'body': ''}
            cur_t2['blocks'].append(cur_t3)
        elif style == 'afffb':
            if re.match(r'^图\s*\d+\s*', text):
                cap = _clean_caption(text)
                if cap:
                    add_body('《%s》\n' % cap)
            elif re.match(r'^表\s*\d+\s*', text):
                cap = _clean_caption(text)
                if cap:
                    pending_table_title = cap
        else:
            if not abstract and re.match(r'^\s*摘要\s*[:：]', text):
                abstract = re.sub(r'^\s*摘要\s*[:：]\s*', '', text).strip()
                continue
            if not keywords and re.match(r'^\s*关键词\s*[:：]', text):
                keywords = re.sub(r'^\s*关键词\s*[:：]\s*', '', text).strip()
                continue
            if text and text != '点击输入正文' and not text.startswith('【此处插入：图片'):
                add_body(text + '\n')
    for sec in items:
        if sec[2]:
            sec[2] = sec[2].rstrip()
        for blk in sec[1]:
            if isinstance(blk, dict) and 'body' in blk:
                blk['body'] = blk['body'].rstrip()
            for sub in blk.get('blocks') or []:
                if isinstance(sub, dict) and 'body' in sub:
                    sub['body'] = sub['body'].rstrip()
    return main_title, abstract, keywords, items


def find_report(tid):
    tid = report_paths.sanitize_filename_component(tid)
    if not tid:
        return None
    folder = os.path.join(REPORT_WIN, tid)
    if not os.path.isdir(folder):
        return None
    default = os.path.join(folder, '%s报告.docx' % tid)
    if os.path.isfile(default):
        return default
    for f in sorted(os.listdir(folder)):
        if f.startswith('~$') or not f.endswith('.docx'):
            continue
        return os.path.join(folder, f)
    return None


def python_executable():
    """Prefer console python.exe for capturing child-process output on Windows."""
    exe = sys.executable
    if os.name == 'nt' and os.path.basename(exe).lower() == 'pythonw.exe':
        candidate = os.path.join(os.path.dirname(exe), 'python.exe')
        if os.path.isfile(candidate):
            return candidate
    return exe


def open_path(path):
    if os.name == 'nt':
        os.startfile(path)
    elif sys.platform == 'darwin':
        subprocess.Popen(['open', path])
    else:
        subprocess.Popen(['xdg-open', path])


CN_NUM = ['一', '二', '三', '四', '五', '六', '七', '八', '九', '十']

TEMPLATES = {
    '电赛模板': [
        ['系统方案', [['方案选择与比较', []], ['整体方案描述', []]]],
        ['理论分析与计算', []],
        ['电路与程序设计', [['硬件电路设计', []], ['软件程序设计', []]]],
        ['测试方案与测试结果', [['测试环境', []], ['测试方案', []], ['测试结果与数据', []], ['测试结果分析', []]]],
    ],
    '邀请赛模板': [
        ['系统方案', [['方案描述', []], ['电路设计', []], ['软件流程设计', []]]],
        ['理论分析与计算', []],
        ['测试方案与测试结果', [['测试结果与数据', []], ['测试结果分析', []]]],
    ],
}


class HeadingEditor(ttk.Frame):
    def __init__(self, master):
        super().__init__(master, padding=6)
        self._seq = 0
        self.node_body = {}
        self._current_body_iid = None

        top = ttk.Frame(self)
        top.pack(fill='x')
        ttk.Label(top, text='标题结构（双击/F2 改标题）', font=('', 11, 'bold')).pack(side='left')
        self.template_var = tk.StringVar(value=list(TEMPLATES.keys())[0])
        ttk.Combobox(top, textvariable=self.template_var, values=list(TEMPLATES.keys()),
                     state='readonly', width=12).pack(side='right', padx=(0, 6))
        ttk.Button(top, text='套用模板默认', command=self.set_defaults).pack(side='right')

        self.tree = ttk.Treeview(self, columns=('no',), show='tree headings', selectmode='browse', height=14)
        self.tree.heading('#0', text='标题')
        self.tree.heading('no', text='编号')
        self.tree.column('#0', anchor='w')
        self.tree.column('no', width=64, anchor='e', stretch=False)
        self.tree.pack(fill='both', expand=True)
        self.tree.bind('<Double-1>', self.start_edit)
        self.tree.bind('<F2>', self.start_edit)
        self.tree.bind('<<TreeviewSelect>>', self._on_tree_select)
        self._edit_entry = None

        row = ttk.Frame(self)
        row.pack(fill='x', pady=(4, 0))
        self.entry = ttk.Entry(row)
        self.entry.pack(side='left', fill='x', expand=True)
        self.entry.bind('<Return>', lambda e: self.add_h1())
        for text, cmd in [('添加一级', self.add_h1), ('添加二级', self.add_h2),
                          ('添加三级', self.add_h3), ('更新选中', self.update_selected),
                          ('删除选中', self.delete_selected)]:
            ttk.Button(row, text=text, command=cmd).pack(side='left', padx=(3, 0))

        ttk.Separator(self).pack(fill='x', pady=(6, 4))

        self.body_path = tk.StringVar(value='正文：请在下方选择标题后撰写')
        ttk.Label(self, textvariable=self.body_path, foreground='#333', font=('', 9, 'bold')).pack(anchor='w')
        body_top = ttk.Frame(self)
        body_top.pack(fill='x')
        self.body_text = tk.Text(body_top, height=8, wrap='word', undo=True, font=('SimSun', 11))
        self.body_text.pack(side='left', fill='both', expand=True)
        ttk.Button(body_top, text='插入表格[]', command=self.insert_table_marker).pack(side='right', padx=(4, 0))
        ttk.Button(body_top, text='插入图注《》', command=self.insert_fig_marker).pack(side='right', padx=(4, 0))
        ttk.Label(self,
                  text='正文多段用回车分段；《图注文字》=插入图片；[表格标题,行数,列数]=插入三线表（如 [测试数据表,4,3]）。',
                  foreground='#888').pack(anchor='w', pady=(2, 0))

        self.set_defaults()

    def _new_iid(self, parent=None):
        self._seq += 1
        return '%s#%d' % (parent or 'h', self._seq)

    def _refresh_numbers(self):
        for i, h1 in enumerate(self.tree.get_children(), 1):
            self.tree.set(h1, 'no', '%s、' % (CN_NUM[i - 1] if i <= len(CN_NUM) else str(i)))
            h2n = 0
            for c in self.tree.get_children(h1):
                h2n += 1
                self.tree.set(c, 'no', '%d.' % h2n)
                h3n = 0
                for g in self.tree.get_children(c):
                    h3n += 1
                    self.tree.set(g, 'no', '%d.%d' % (h2n, h3n))

    def insert_fig_marker(self):
        text = self._entry_text()
        self.body_text.focus_set()
        if text:
            self.body_text.insert('insert', '《%s》\n' % text)
            self.entry.delete(0, 'end')
        else:
            self.body_text.insert('insert', '《》\n')
            idx = self.body_text.index('insert')
            self.body_text.mark_set('insert', '%s-2c' % idx)

    def insert_table_marker(self):
        text = self._entry_text()
        self.body_text.focus_set()
        marker = '[%s,3,4]\n' % (text or '表格标题')
        self.body_text.insert('insert', marker)
        if text:
            self.entry.delete(0, 'end')

    def path_of(self, iid):
        parts = []
        cur = iid
        while cur:
            parts.append(self.tree.item(cur, 'text'))
            cur = self.tree.parent(cur)
        return ' → '.join(reversed(parts)) if parts else ''

    def save_current_body(self):
        if self._current_body_iid is not None:
            self.node_body[self._current_body_iid] = self.body_text.get('1.0', 'end-1c')

    def _on_tree_select(self, event=None):
        self.save_current_body()
        sel = self.tree.selection()
        if not sel:
            self._current_body_iid = None
            self.body_path.set('正文：未选择标题')
            self.body_text.delete('1.0', 'end')
            return
        iid = sel[0]
        self._current_body_iid = iid
        self.body_path.set('正文：' + self.path_of(iid))
        self.body_text.delete('1.0', 'end')
        self.body_text.insert('1.0', self.node_body.get(iid, ''))

    def _drop_body(self, iid):
        self.node_body.pop(iid, None)
        for c in self.tree.get_children(iid):
            self._drop_body(c)

    def set_defaults(self):
        template = TEMPLATES.get(self.template_var.get(), list(TEMPLATES.values())[0])
        self.save_current_body()
        self.tree.delete(*self.tree.get_children())
        self.node_body = {}
        self._current_body_iid = None
        for h1, items in template:
            hid = self._new_iid()
            self.tree.insert('', 'end', iid=hid, text=h1)
            self.node_body[hid] = ''
            for t2, subs in items:
                pid = self._new_iid(hid)
                self.tree.insert(hid, 'end', iid=pid, text=t2)
                self.node_body[pid] = ''
                for s in subs:
                    gid = self._new_iid(pid)
                    self.tree.insert(pid, 'end', iid=gid, text=s)
                    self.node_body[gid] = ''
        self.body_path.set('正文：请在下方选择标题后撰写')
        self.body_text.delete('1.0', 'end')
        self._refresh_numbers()

    def _entry_text(self):
        return self.entry.get().strip()

    def _h1_parent(self, iid):
        pid = self.tree.parent(iid)
        if pid:
            gpid = self.tree.parent(pid)
            if gpid:
                return gpid
            return pid
        return iid

    def add_h1(self, event=None):
        text = self._entry_text()
        if not text:
            return
        iid = self._new_iid()
        self.tree.insert('', 'end', iid=iid, text=text)
        self.node_body[iid] = ''
        self.entry.delete(0, 'end')
        self.tree.selection_set(iid)
        self._refresh_numbers()

    def add_h2(self):
        text = self._entry_text()
        if not text:
            return
        sel = self.tree.selection()
        if not sel:
            messagebox.showinfo('提示', '请先选择其下的一级标题，再添加二级标题。')
            return
        parent = self._h1_parent(sel[0])
        iid = self._new_iid(parent)
        self.tree.insert(parent, 'end', iid=iid, text=text)
        self.node_body[iid] = ''
        self.entry.delete(0, 'end')
        self.tree.selection_set(iid)
        self._refresh_numbers()

    def add_h3(self):
        text = self._entry_text()
        if not text:
            return
        sel = self.tree.selection()
        parent = None
        if sel:
            iid = sel[0]
            p = self.tree.parent(iid)
            if p:
                if self.tree.parent(p):
                    parent = p
                else:
                    parent = iid
        if parent is None:
            messagebox.showinfo('提示', '请在二级标题下添加三级标题（或先选择二级标题）。')
            return
        iid = self._new_iid(parent)
        self.tree.insert(parent, 'end', iid=iid, text=text)
        self.node_body[iid] = ''
        self.entry.delete(0, 'end')
        self.tree.selection_set(iid)
        self._refresh_numbers()

    def update_selected(self):
        sel = self.tree.selection()
        if not sel:
            return
        text = self._entry_text()
        if text:
            self.tree.item(sel[0], text=text)
            self.entry.delete(0, 'end')
            self._refresh_numbers()
            self.body_path.set('正文：' + self.path_of(sel[0]))

    def delete_selected(self):
        sel = self.tree.selection()
        if not sel:
            return
        self.save_current_body()
        iid = sel[0]
        self._drop_body(iid)
        self.tree.delete(iid)
        self._current_body_iid = None
        self.body_path.set('正文：请在下方选择标题后撰写')
        self.body_text.delete('1.0', 'end')
        self._refresh_numbers()

    def start_edit(self, event=None):
        if self._edit_entry is not None:
            return
        sel = self.tree.selection()
        if not sel:
            return
        iid = sel[0]
        bbox = self.tree.bbox(iid, '#0')
        if not bbox:
            return
        x, y, w, h = bbox
        entry = tk.Entry(self.tree, relief='solid', borderwidth=1)
        entry.place(x=x - 1, y=y - 1, width=w + 2, height=h + 2)
        entry.insert(0, self.tree.item(iid, 'text'))
        entry.select_range(0, 'end')
        entry.focus_set()
        self._edit_entry = entry

        def commit(event=None):
            if self._edit_entry is None:
                return
            self._edit_entry = None
            text = entry.get().strip()
            if text:
                self.tree.item(iid, text=text)
                self._refresh_numbers()
            entry.destroy()

        def cancel(event=None):
            if self._edit_entry is None:
                return
            self._edit_entry = None
            entry.destroy()

        entry.bind('<Return>', commit)
        entry.bind('<Escape>', cancel)
        entry.bind('<FocusOut>', commit)

    def get_items(self):
        self.save_current_body()
        items = []
        for h1 in self.tree.get_children():
            h1text = self.tree.item(h1, 'text')
            if not h1text:
                continue
            blocks = []
            for c in self.tree.get_children(h1):
                t2 = self.tree.item(c, 'text')
                if not t2:
                    continue
                subs = []
                for g in self.tree.get_children(c):
                    t3 = self.tree.item(g, 'text')
                    if t3:
                        subs.append({'t3': t3, 'body': self.node_body.get(g, '')})
                blocks.append({'t2': t2, 'blocks': subs, 'body': self.node_body.get(c, '')})
            items.append([h1text, blocks, self.node_body.get(h1, '')])
        return items

    def load_items(self, items):
        self.save_current_body()
        self.tree.delete(*self.tree.get_children())
        self.node_body = {}
        self._current_body_iid = None
        for sec in items:
            h1 = sec[0]
            blocks = sec[1] if len(sec) > 1 else []
            h1body = sec[2] if len(sec) > 2 else ''
            hid = self._new_iid()
            self.tree.insert('', 'end', iid=hid, text=h1)
            self.node_body[hid] = h1body
            for blk in blocks:
                if isinstance(blk, dict) and 't2' in blk:
                    pid = self._new_iid(hid)
                    self.tree.insert(hid, 'end', iid=pid, text=blk['t2'])
                    self.node_body[pid] = blk.get('body', '')
                    for sub in blk.get('blocks') or []:
                        if isinstance(sub, dict) and 't3' in sub:
                            gid = self._new_iid(pid)
                            self.tree.insert(pid, 'end', iid=gid, text=sub['t3'])
                            self.node_body[gid] = sub.get('body', '')
        self.body_path.set('正文：请在下方选择标题后撰写')
        self.body_text.delete('1.0', 'end')
        self._refresh_numbers()


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title('NUEDC 报告撰写助手')
        self.geometry('920x760')
        self.minsize(800, 640)
        self.last_file = None

        top = ttk.Frame(self, padding=(10, 10, 10, 4))
        top.pack(fill='x')
        ttk.Label(top, text='题号：').pack(side='left')
        self.tid_var = tk.StringVar()
        self.tid_entry = ttk.Entry(top, textvariable=self.tid_var, width=10)
        self.tid_entry.pack(side='left', padx=(0, 14))
        self.tid_entry.bind('<Return>', lambda e: self.read_from_doc())
        self.tid_entry.bind('<FocusOut>', lambda e: self.read_from_doc())
        ttk.Label(top, text='主标题：').pack(side='left')
        self.title_var = tk.StringVar()
        ttk.Entry(top, textvariable=self.title_var, width=48).pack(side='left', fill='x', expand=True)

        abk = ttk.Frame(self, padding=(10, 0, 10, 4))
        abk.pack(fill='x')
        row1 = ttk.Frame(abk)
        row1.pack(fill='x')
        ttk.Label(row1, text='摘要：').pack(side='left')
        self.abstract_text = tk.Text(row1, height=3, wrap='word', font=('SimSun', 11))
        self.abstract_text.pack(side='left', fill='both', expand=True)
        row2 = ttk.Frame(abk)
        row2.pack(fill='x', pady=(4, 0))
        ttk.Label(row2, text='关键词：').pack(side='left')
        self.keywords_var = tk.StringVar()
        ttk.Entry(row2, textvariable=self.keywords_var).pack(side='left', fill='x', expand=True)

        tgt = ttk.Frame(self, padding=(10, 0, 10, 4))
        tgt.pack(fill='x')
        ttk.Label(tgt, text='输出文件：').pack(side='left')
        self.target_label = tk.StringVar(value='')
        ttk.Label(tgt, textvariable=self.target_label, foreground='#444').pack(side='left')
        ttk.Label(tgt, text='   另存为文件名(留空=默认)：').pack(side='left')
        self.fname_var = tk.StringVar()
        ttk.Entry(tgt, textvariable=self.fname_var, width=18).pack(side='left')
        self.modify_var = tk.BooleanVar(value=True)
        self._modify_confirming = False
        self.modify_var.trace_add('write', self._on_modify_change)
        ttk.Checkbutton(tgt, text='在已有文档上修改(保留正文)', variable=self.modify_var).pack(side='left', padx=(12, 0))
        self.tid_var.trace_add('write', self._update_target)

        self.editor = HeadingEditor(self)
        self.editor.pack(fill='both', expand=True, padx=10, pady=(4, 4))

        btns = ttk.Frame(self, padding=(10, 0, 10, 4))
        btns.pack(fill='x')
        ttk.Button(btns, text='套用模板默认', command=self.apply_defaults).pack(side='left')
        self.open_btn = ttk.Button(btns, text='打开生成的文件', command=self.open_file, state='disabled')
        self.open_btn.pack(side='right')
        ttk.Button(btns, text='一键生成报告', command=self.do_generate).pack(side='right', padx=(0, 6))

        self.log = scrolledtext.ScrolledText(self, height=9, state='disabled', font=('Consolas', 9))
        self.log.pack(fill='both', expand=False, padx=10, pady=(0, 10))

        self._update_target()

    def _update_target(self, *_):
        tid = report_paths.sanitize_filename_component(self.tid_var.get().strip())
        self.target_label.set(os.path.join(REPORT_WIN, tid or '<题号>', (tid or '<题号>') + '报告.docx'))

    def apply_defaults(self):
        self.editor.set_defaults()

    def _log(self, text):
        self.log.configure(state='normal')
        self.log.insert('end', text + '\n')
        self.log.see('end')
        self.log.configure(state='disabled')
        self.update_idletasks()

    def _on_modify_change(self, *_):
        if self._modify_confirming or self.modify_var.get():
            return
        self._modify_confirming = True
        self.after(0, self._confirm_modify)

    def _confirm_modify(self):
        try:
            yes = messagebox.askyesno(
                '确认',
                '取消勾选后，下次生成将用模板完全重建文档，\n'
                '会覆盖文档中已有的手动修改内容\n'
                '（Word 里填写的文字、图片、表格、格式等）。\n\n'
                '确定要全部重新生成吗？')
            if not yes:
                self.modify_var.set(True)
                self.update_idletasks()
        finally:
            self._modify_confirming = False

    def read_from_doc(self, *_):
        tid = self.tid_var.get().strip()
        if not tid:
            return
        path = find_report(tid)
        if not path:
            self._log('未找到 %s 下的报告文件' % os.path.join(REPORT_WIN, tid))
            return
        try:
            main_title, abstract, keywords, items = read_docx_structure(path)
        except Exception as ex:
            self._log('读取结构失败：%s' % ex)
            return
        if main_title:
            self.title_var.set(main_title)
        self.abstract_text.delete('1.0', 'end')
        if abstract:
            self.abstract_text.insert('1.0', abstract)
        self.keywords_var.set(keywords)
        self.editor.load_items(items)
        self._log('已读取：%s' % path)
        self._log('主标题：%s，共 %d 个一级标题' % (main_title, len(items)))

    def do_generate(self):
        tid = report_paths.sanitize_filename_component(self.tid_var.get().strip())
        title = self.title_var.get().strip()
        if not tid:
            messagebox.showerror('提示', '请填写题号，且不要包含路径分隔符等无效字符。')
            return
        if not title:
            messagebox.showerror('提示', '请填写主标题。')
            return
        fname = report_paths.normalize_report_name(self.fname_var.get().strip()) or None
        cfg = {
            'tid': tid,
            'main_title': title,
            'abstract': self.abstract_text.get('1.0', 'end-1c').strip(),
            'keywords': self.keywords_var.get().strip(),
            'sections': self.editor.get_items(),
            'target_name': fname,
            'modify': bool(self.modify_var.get()),
        }
        try:
            os.makedirs(CONFIG_DIR, exist_ok=True)
            with open(WIN_CFG, 'w', encoding='utf-8') as f:
                json.dump(cfg, f, ensure_ascii=False)
        except Exception as ex:
            messagebox.showerror('错误', '写入配置文件失败：%s' % ex)
            return
        self._log('正在生成…')
        try:
            env = os.environ.copy()
            env['PYTHONUTF8'] = '1'
            env['PYTHONIOENCODING'] = 'utf-8'
            env['NUEDC_REPORT_DIR'] = REPORT_WIN
            env['NUEDC_REPORT_TEMPLATE'] = TEMPLATE_PATH
            creationflags = getattr(subprocess, 'CREATE_NO_WINDOW', 0) if os.name == 'nt' else 0
            proc = subprocess.run(
                [python_executable(), TOOL_SCRIPT, '--config', WIN_CFG],
                capture_output=True, timeout=300, cwd=HERE, env=env,
                creationflags=creationflags)
            out = proc.stdout.decode('utf-8', 'replace')
            err = proc.stderr.decode('utf-8', 'replace')
            if out.strip():
                self._log(out.rstrip())
            if err.strip():
                self._log('--- stderr ---\n' + err.rstrip())
            if proc.returncode == 0:
                self._log('✓ 生成成功')
                target_name = fname or ('%s报告' % tid)
                self.last_file = os.path.join(REPORT_WIN, tid, target_name + '.docx')
                self.open_btn.configure(state='normal')
            else:
                self._log('✗ 生成失败（退出码 %d）' % proc.returncode)
        except FileNotFoundError:
            messagebox.showerror('错误', '未找到 Python 解释器，请确认已安装 Python 3.9 或更高版本。')
        except subprocess.TimeoutExpired:
            messagebox.showerror('错误', '生成超时。')
        except Exception as ex:
            messagebox.showerror('错误', '生成失败：%s' % ex)

    def open_file(self):
        if self.last_file and os.path.isfile(self.last_file):
            try:
                open_path(self.last_file)
            except Exception as ex:
                messagebox.showerror('错误', '打开文件失败：%s' % ex)
        else:
            messagebox.showinfo('提示', '文件不存在，请先生成报告。')


def main():
    try:
        app = App()
        app.mainloop()
    except Exception as ex:
        try:
            log_path = os.path.join(HERE, 'NUEDC_gui.log')
            with open(log_path, 'a', encoding='utf-8') as f:
                f.write('%s\n' % ex)
        except Exception:
            pass
        try:
            messagebox.showerror('错误', '程序出错：%s\n详情见 NUEDC_gui.log' % ex)
        except Exception:
            pass
        sys.exit(1)


if __name__ == '__main__':
    main()
