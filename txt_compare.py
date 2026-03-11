#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
批量对比两个目录下同名 txt 文件的可视化工具
- 左右分块布局：目录及文件列表左右对照，选中文件后内容对比直接展示在下方
- 归一化文本后对比（忽略换行、标点），解决换行不一致导致无法直观看出差异
"""

import difflib
import re
import tkinter as tk
import tkinter.font as tkfont
from pathlib import Path
from tkinter import filedialog, messagebox, ttk

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

# 中英文标点、空白字符（用于归一化时忽略）
PUNCT_AND_WHITESPACE = re.compile(
    r'[\s\u3000\u3001\u3002\u300a\u300b\u300c\u300d\u300e\u300f'
    r'\u3010\u3011\u2014\u2018\u2019\u201c\u201d\u2026'
    r'[\]\[\\\'".,;:!?()（）【】《》「」『』、。，；：！？—…\s]+'
)


def normalize_for_compare(text: str) -> str:
    """归一化文本：换行直接拼接（不加空格），标点等替换为空格，多个连续空格合并为一个"""
    s = re.sub(r'[\r\n]+', '', text)  # 换行直接接上前一行，不加空格
    s = PUNCT_AND_WHITESPACE.sub(' ', s)
    return ' '.join(s.split())


def compute_diff_highlights(norm_a: str, norm_b: str):
    """基于归一化文本计算差异区间（字符级 diff，颗粒度更细）"""
    sm = difflib.SequenceMatcher(None, norm_a, norm_b)
    highlights_a, highlights_b = [], []
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == 'equal':
            continue
        if tag == 'replace':
            highlights_a.append((i1, i2, 'change'))
            highlights_b.append((j1, j2, 'change'))
        elif tag == 'delete':
            highlights_a.append((i1, i2, 'remove'))
        elif tag == 'insert':
            highlights_b.append((j1, j2, 'add'))
    return highlights_a, highlights_b


def apply_highlights_to_text_widget(widget: tk.Text, text: str, highlights: list):
    """在 Text 控件中插入文本并应用高亮"""
    widget.config(state=tk.NORMAL)
    widget.delete('1.0', tk.END)
    widget.insert('1.0', text)
    for start, end, tag in highlights:
        if start < end:
            widget.tag_add(tag, f'1.0+{start}c', f'1.0+{end}c')


def has_content_diff(path_a: Path, path_b: Path) -> bool:
    """判断两个文件内容是否有差异（归一化后比较）"""
    try:
        raw_a = path_a.read_text(encoding='utf-8', errors='replace')
        raw_b = path_b.read_text(encoding='utf-8', errors='replace')
        return normalize_for_compare(raw_a) != normalize_for_compare(raw_b)
    except Exception:
        return True


# 标点、空格分隔符（用于按短语提取上下文）
PHRASE_DELIM = re.compile(r'[\s，。！？,;:、；：\n]+')


def _split_phrases(text: str) -> list:
    """按标点或空格分割，得到短语列表"""
    parts = PHRASE_DELIM.split(text)
    return [p.strip() for p in parts if p.strip()]


def _build_phrase_positions(raw: str, norm: str) -> list:
    """
    构建短语在归一化文本中的位置映射。
    在 norm 中按顺序查找每个短语的归一化形式，得到 (start, end, phrase)。
    返回: [(norm_start, norm_end, phrase), ...]
    """
    phrases = _split_phrases(raw)
    result = []
    search_start = 0
    for p in phrases:
        norm_p = normalize_for_compare(p)
        if not norm_p:
            continue
        idx = norm.find(norm_p, search_start)
        if idx >= 0:
            result.append((idx, idx + len(norm_p), p))
            search_start = idx + len(norm_p)
        else:
            search_start = min(search_start + len(norm_p) + 1, len(norm))
    return result


def _phrase_at_position(phrase_positions: list, pos: int) -> str:
    """根据归一化位置获取包含该位置的短语"""
    for start, end, phrase in phrase_positions:
        if start <= pos < end:
            return phrase
    for start, end, phrase in phrase_positions:
        if pos < end:
            return phrase
    return phrase_positions[-1][2] if phrase_positions else ''


def extract_diff_segments(raw_a: str, raw_b: str, norm_a: str, norm_b: str) -> list:
    """
    从归一化文本中提取差异片段，按差异位置提取对应短语作为上下文。
    导出内容与界面差异一一对应，且包含差异所在短语便于理解上下文。
    返回: [(差异类型, 内容A, 内容B), ...]
    """
    pos_a = _build_phrase_positions(raw_a, norm_a)
    pos_b = _build_phrase_positions(raw_b, norm_b)

    sm = difflib.SequenceMatcher(None, norm_a, norm_b)
    segments = []
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == 'equal':
            continue
        seg_a = norm_a[i1:i2] if i2 > i1 else ''
        seg_b = norm_b[j1:j2] if j2 > j1 else ''
        mid_a = (i1 + i2) // 2 if i2 > i1 else i1
        mid_b = (j1 + j2) // 2 if j2 > j1 else j1
        phrase_a = _phrase_at_position(pos_a, mid_a) if seg_a else ''
        phrase_b = _phrase_at_position(pos_b, mid_b) if seg_b else ''
        if tag == 'replace':
            content_a = phrase_a if phrase_a else seg_a
            content_b = phrase_b if phrase_b else seg_b
        elif tag == 'delete':
            content_a = phrase_a if phrase_a else seg_a
            content_b = _phrase_at_position(pos_b, j1) if pos_b else ''
        elif tag == 'insert':
            content_a = _phrase_at_position(pos_a, i1) if pos_a else ''
            content_b = phrase_b if phrase_b else seg_b
        if not content_a.strip() and not content_b.strip():
            continue
        if tag == 'replace':
            segments.append(('修改', content_a, content_b))
        elif tag == 'delete':
            segments.append(('删除', content_a, content_b))
        elif tag == 'insert':
            segments.append(('新增', content_a, content_b))
    return segments


def build_file_list(dir_a: Path, dir_b: Path) -> list:
    """
    构建全量文件列表，同名对齐。
    返回: [(name, path_a|None, path_b|None, status)]
    status: 'diff'|'same'|'only_a'|'only_b'
    """
    files_a = {f.name: f for f in dir_a.glob('*.txt')}
    files_b = {f.name: f for f in dir_b.glob('*.txt')}
    all_names = sorted(set(files_a) | set(files_b))
    result = []
    for name in all_names:
        pa = files_a.get(name)
        pb = files_b.get(name)
        if pa and pb:
            status = 'diff' if has_content_diff(pa, pb) else 'same'
        elif pa:
            status = 'only_a'
        else:
            status = 'only_b'
        result.append((name, pa, pb, status))
    return result


# --- 主窗口：左右分块 + 内容对比内嵌 ---
class MainWindow:
    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title('TXT 批量对比')
        self.root.geometry('1100x720')
        self.root.minsize(800, 500)
        self.root.resizable(True, True)
        self.dir_a_var = tk.StringVar()
        self.dir_b_var = tk.StringVar()
        self.file_list_data: list = []
        self.show_normalized = tk.BooleanVar(value=True)

        self._setup_styles()

        # ========== 顶部：目录选择（左右分块） ==========
        top_frame = ttk.Frame(self.root, padding=10)
        top_frame.pack(fill=tk.X)
        top_frame.columnconfigure(0, weight=1)
        top_frame.columnconfigure(1, weight=1)
        top_frame.columnconfigure(2, weight=0)

        left_dir = ttk.LabelFrame(top_frame, text='目录 A', padding=6)
        left_dir.grid(row=0, column=0, sticky='ew', padx=(0, 4))
        left_dir.columnconfigure(0, weight=1)
        row_a = ttk.Frame(left_dir)
        row_a.grid(row=0, column=0, sticky='ew')
        row_a.columnconfigure(0, weight=1)
        ttk.Entry(row_a, textvariable=self.dir_a_var, width=30).grid(row=0, column=0, sticky='ew', padx=(0, 4))
        ttk.Button(row_a, text='浏览...', command=lambda: self._browse(self.dir_a_var)).grid(row=0, column=1)

        right_dir = ttk.LabelFrame(top_frame, text='目录 B', padding=6)
        right_dir.grid(row=0, column=1, sticky='ew', padx=(4, 0))
        right_dir.columnconfigure(0, weight=1)
        row_b = ttk.Frame(right_dir)
        row_b.grid(row=0, column=0, sticky='ew')
        row_b.columnconfigure(0, weight=1)
        ttk.Entry(row_b, textvariable=self.dir_b_var, width=30).grid(row=0, column=0, sticky='ew', padx=(0, 4))
        ttk.Button(row_b, text='浏览...', command=lambda: self._browse(self.dir_b_var)).grid(row=0, column=1)

        btn_bar = ttk.Frame(top_frame)
        btn_bar.grid(row=0, column=2, padx=(8, 0), sticky='e')
        ttk.Button(btn_bar, text='加载对比', command=self._load_compare, style='Primary.TButton').pack(side=tk.LEFT, padx=2)
        ttk.Button(btn_bar, text='批量导出差异', command=self._batch_export_diff, style='Primary.TButton').pack(side=tk.LEFT, padx=2)

        # ========== 中部：文件列表（左右分块） ==========
        main_paned = ttk.PanedWindow(self.root, orient=tk.VERTICAL)
        main_paned.pack(fill=tk.BOTH, expand=True, padx=8, pady=4)

        list_frame = ttk.Frame(main_paned)
        main_paned.add(list_frame, weight=1)

        list_paned = ttk.PanedWindow(list_frame, orient=tk.HORIZONTAL)
        list_paned.pack(fill=tk.BOTH, expand=True)

        # 左：目录A 文件列表
        left_list_frame = ttk.LabelFrame(list_paned, text='目录 A 文件', padding=4)
        list_paned.add(left_list_frame, weight=1)
        self.list_a = tk.Listbox(left_list_frame, font=('Consolas', 10), selectmode=tk.SINGLE, height=12,
                                 highlightthickness=0, relief=tk.FLAT, bg='#fff', selectbackground='#4a90d9', selectforeground='#fff')
        scroll_a = ttk.Scrollbar(left_list_frame, command=self.list_a.yview)
        self.list_a.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scroll_a.pack(side=tk.RIGHT, fill=tk.Y)
        self.list_a.config(yscrollcommand=scroll_a.set)
        self.list_a.bind('<Double-1>', lambda e: self._load_selected())

        # 右：目录B 文件列表
        right_list_frame = ttk.LabelFrame(list_paned, text='目录 B 文件', padding=4)
        list_paned.add(right_list_frame, weight=1)
        self.list_b = tk.Listbox(right_list_frame, font=('Consolas', 10), selectmode=tk.SINGLE, height=12,
                                 highlightthickness=0, relief=tk.FLAT, bg='#fff', selectbackground='#4a90d9', selectforeground='#fff')
        scroll_b = ttk.Scrollbar(right_list_frame, command=self.list_b.yview)
        self.list_b.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scroll_b.pack(side=tk.RIGHT, fill=tk.Y)
        self.list_b.config(yscrollcommand=scroll_b.set)
        self.list_b.bind('<Double-1>', lambda e: self._load_selected())

        # ========== 底部：内容对比（左右分块） ==========
        content_frame = ttk.Frame(main_paned)
        main_paned.add(content_frame, weight=1)

        content_toolbar = ttk.Frame(content_frame, padding=2)
        content_toolbar.pack(fill=tk.X)
        content_toolbar.columnconfigure(1, weight=1)
        ttk.Checkbutton(
            content_toolbar,
            text='显示归一化内容（忽略换行/标点）',
            variable=self.show_normalized,
            command=self._refresh_content
        ).grid(row=0, column=0, sticky='w')
        self.content_hint = ttk.Label(content_toolbar, text='双击文件查看内容对比', foreground='gray')
        self.content_hint.grid(row=0, column=1, sticky='w', padx=8)

        content_paned = ttk.PanedWindow(content_frame, orient=tk.HORIZONTAL)
        content_paned.pack(fill=tk.BOTH, expand=True)

        # 左：文件内容
        left_content = ttk.LabelFrame(content_paned, text='内容 A', padding=4)
        content_paned.add(left_content, weight=1)
        self.text_a = tk.Text(left_content, wrap=tk.WORD, font=('Consolas', 10), padx=8, pady=8,
                              bg='#fafafa', relief=tk.FLAT, highlightthickness=0, insertbackground='#333')
        scroll_ta = ttk.Scrollbar(left_content, command=self.text_a.yview)
        self.text_a.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scroll_ta.pack(side=tk.RIGHT, fill=tk.Y)
        self.text_a.config(yscrollcommand=scroll_ta.set)

        # 右：文件内容
        right_content = ttk.LabelFrame(content_paned, text='内容 B', padding=4)
        content_paned.add(right_content, weight=1)
        self.text_b = tk.Text(right_content, wrap=tk.WORD, font=('Consolas', 10), padx=8, pady=8,
                              bg='#fafafa', relief=tk.FLAT, highlightthickness=0, insertbackground='#333')
        scroll_tb = ttk.Scrollbar(right_content, command=self.text_b.yview)
        self.text_b.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scroll_tb.pack(side=tk.RIGHT, fill=tk.Y)
        self.text_b.config(yscrollcommand=scroll_tb.set)

        self.text_a.tag_configure('add', background='#d4edda')
        self.text_a.tag_configure('remove', background='#f8d7da')
        self.text_a.tag_configure('change', background='#fff3cd')
        self.text_b.tag_configure('add', background='#d4edda')
        self.text_b.tag_configure('remove', background='#f8d7da')
        self.text_b.tag_configure('change', background='#fff3cd')

        # 状态栏
        status_frame = ttk.Frame(self.root)
        status_frame.pack(fill=tk.X, padx=8, pady=4)
        status_frame.columnconfigure(0, weight=1)
        self.status_label = ttk.Label(status_frame, text='请选择两个目录后点击「加载对比」', foreground='gray')
        self.status_label.grid(row=0, column=0, sticky='w')

    def _setup_styles(self):
        """配置 ttk 样式，提升视觉效果"""
        style = ttk.Style()
        style.theme_use('clam')
        families = tkfont.families()
        font_name = next((f for f in ('Microsoft YaHei UI', 'Microsoft YaHei', '微软雅黑') if f in families), 'TkDefaultFont')
        style.configure('TFrame', background='#f0f2f5')
        style.configure('TLabel', background='#f0f2f5', font=(font_name, 9))
        style.configure('TButton', font=(font_name, 9), padding=(12, 4))
        style.configure('TLabelframe', background='#f0f2f5', font=(font_name, 9))
        style.configure('TLabelframe.Label', background='#f0f2f5', font=(font_name, 9, 'bold'))
        style.configure('Primary.TButton', font=(font_name, 9), padding=(14, 5))
        self.root.configure(bg='#f0f2f5')

    def _browse(self, var: tk.StringVar):
        path = filedialog.askdirectory(title='选择目录')
        if path:
            var.set(path)

    def _load_compare(self):
        dir_a = Path(self.dir_a_var.get().strip())
        dir_b = Path(self.dir_b_var.get().strip())
        if not dir_a.is_dir():
            messagebox.showerror('错误', f'目录 A 无效：{dir_a}')
            return
        if not dir_b.is_dir():
            messagebox.showerror('错误', f'目录 B 无效：{dir_b}')
            return
        if dir_a == dir_b:
            messagebox.showwarning('提示', '请选择两个不同的目录')
            return

        self.list_a.delete(0, tk.END)
        self.list_b.delete(0, tk.END)
        self._clear_content()
        self.status_label.config(text='加载中...', foreground='gray')
        self.root.update_idletasks()
        data = build_file_list(dir_a, dir_b)
        self._apply_file_list(data)

    def _batch_export_diff(self):
        """批量对比选中目录下所有有差异的同名文件，将差异片段导出到 Excel"""
        if not HAS_OPENPYXL:
            messagebox.showerror('错误', '请先安装 openpyxl：python -m pip install openpyxl')
            return
        dir_a = Path(self.dir_a_var.get().strip())
        dir_b = Path(self.dir_b_var.get().strip())
        if not dir_a.is_dir():
            messagebox.showerror('错误', f'目录 A 无效：{dir_a}')
            return
        if not dir_b.is_dir():
            messagebox.showerror('错误', f'目录 B 无效：{dir_b}')
            return
        if dir_a == dir_b:
            messagebox.showwarning('提示', '请选择两个不同的目录')
            return

        path = filedialog.asksaveasfilename(
            title='保存差异汇总',
            defaultextension='.xlsx',
            filetypes=[('Excel 文件', '*.xlsx'), ('所有文件', '*.*')]
        )
        if not path:
            return

        self.status_label.config(text='批量对比导出中...', foreground='gray')
        self.root.update_idletasks()
        try:
            data = build_file_list(dir_a, dir_b)
            diff_pairs = [(n, pa, pb) for n, pa, pb, s in data if s == 'diff' and pa and pb]
            path_a_base = str(dir_a).rstrip('/\\')
            path_b_base = str(dir_b).rstrip('/\\')

            file_rows = []  # [(path_a, path_b, name, [(diff_type, content_a, content_b), ...]), ...]
            for name, pa, pb in diff_pairs:
                path_a_str = f"{path_a_base}\\{name}" if path_a_base else name
                path_b_str = f"{path_b_base}\\{name}" if path_b_base else name
                try:
                    raw_a = pa.read_text(encoding='utf-8', errors='replace')
                    raw_b = pb.read_text(encoding='utf-8', errors='replace')
                    norm_a = normalize_for_compare(raw_a)
                    norm_b = normalize_for_compare(raw_b)
                    segments = extract_diff_segments(raw_a, raw_b, norm_a, norm_b)
                    file_rows.append((path_a_str, path_b_str, name, segments))
                except Exception as e:
                    file_rows.append((path_a_str, path_b_str, name, [('读取失败', str(e), '')]))

            wb = Workbook()
            ws = wb.active
            ws.title = '差异汇总'
            headers = ['文件A路径', '文件B路径', '文件名', '差异类型', '内容A', '内容B']
            for c, h in enumerate(headers, 1):
                cell = ws.cell(row=1, column=c, value=h)
                cell.font = Font(bold=True)
                cell.alignment = Alignment(wrap_text=True)

            row_num = 2
            for path_a_str, path_b_str, name, segments in file_rows:
                if not segments:
                    continue
                start_row = row_num
                for diff_type, content_a, content_b in segments:
                    ws.cell(row=row_num, column=1, value=path_a_str)
                    ws.cell(row=row_num, column=2, value=path_b_str)
                    ws.cell(row=row_num, column=3, value=name)
                    ws.cell(row=row_num, column=4, value=diff_type)
                    ws.cell(row=row_num, column=5, value=content_a)
                    ws.cell(row=row_num, column=6, value=content_b)
                    for c in range(1, 7):
                        ws.cell(row=row_num, column=c).alignment = Alignment(wrap_text=True, vertical='top')
                    row_num += 1
                end_row = row_num - 1
                if end_row > start_row:
                    ws.merge_cells(start_row=start_row, start_column=1, end_row=end_row, end_column=1)
                    ws.merge_cells(start_row=start_row, start_column=2, end_row=end_row, end_column=2)
                    ws.merge_cells(start_row=start_row, start_column=3, end_row=end_row, end_column=3)
                    merged_cell_a = ws.cell(row=start_row, column=1)
                    merged_cell_a.alignment = Alignment(wrap_text=True, vertical='top')
                    merged_cell_b = ws.cell(row=start_row, column=2)
                    merged_cell_b.alignment = Alignment(wrap_text=True, vertical='top')
                    merged_cell_b = ws.cell(row=start_row, column=3)
                    merged_cell_b.alignment = Alignment(wrap_text=True, vertical='top')

            ws.column_dimensions['A'].width = 50
            ws.column_dimensions['B'].width = 50
            ws.column_dimensions['E'].width = 40
            ws.column_dimensions['F'].width = 40
            wb.save(path)
            total_rows = sum(len(seg) for _, _, _, seg in file_rows)
            self.status_label.config(text=f'已导出 {total_rows} 条差异到 {path}', foreground='')
            messagebox.showinfo('完成', f'已导出 {total_rows} 条差异到\n{path}')
        except Exception as e:
            self.status_label.config(text='导出失败', foreground='#c00')
            messagebox.showerror('错误', f'导出失败：{e}')

    def _apply_file_list(self, file_list_data: list):
        """应用加载完成的文件列表"""
        self.file_list_data = file_list_data
        status_map = {'diff': '◆', 'same': '○', 'only_a': '仅A', 'only_b': '仅B'}

        for name, pa, pb, status in self.file_list_data:
            left_str = f"{name}  {status_map[status]}" if pa else '-'
            right_str = f"{name}  {status_map[status]}" if pb else '-'
            self.list_a.insert(tk.END, left_str)
            self.list_b.insert(tk.END, right_str)
            idx = self.list_a.size() - 1
            if status == 'diff':
                self.list_a.itemconfig(idx, bg='#fff8e1')
                self.list_b.itemconfig(idx, bg='#fff8e1')
            elif status == 'only_a':
                self.list_a.itemconfig(idx, bg='#f5f5f5')
            elif status == 'only_b':
                self.list_b.itemconfig(idx, bg='#f5f5f5')

        diff_count = sum(1 for _, _, _, s in self.file_list_data if s == 'diff')
        self.status_label.config(
            text=f'共 {len(self.file_list_data)} 个文件，有差异 {diff_count} 个。双击文件查看内容对比。',
            foreground=''
        )
        if self.file_list_data:
            self.list_a.selection_set(0)
            self.list_b.selection_set(0)
            self._load_selected()  # 自动加载第一项

    def _clear_content(self):
        self.text_a.delete('1.0', tk.END)
        self.text_b.delete('1.0', tk.END)
        self.content_hint.config(text='双击文件查看内容对比', foreground='gray')

    def _load_selected(self):
        """加载当前选中的文件对比"""
        sel = self.list_a.curselection() or self.list_b.curselection()
        idx = sel[0] if sel else -1
        if idx < 0 or idx >= len(self.file_list_data):
            self._clear_content()
            return
        name, pa, pb, status = self.file_list_data[idx]
        self.list_a.selection_clear(0, tk.END)
        self.list_b.selection_clear(0, tk.END)
        self.list_a.selection_set(idx)
        self.list_b.selection_set(idx)
        self.list_a.see(idx)
        self.list_b.see(idx)

        if not pa or not pb:
            self._clear_content()
            self.content_hint.config(text=f'「{name}」仅存在于一侧，无法对比内容', foreground='gray')
            return

        self.content_hint.config(text=f'加载中: {name}...', foreground='')
        self.root.update_idletasks()
        try:
            raw_a = pa.read_text(encoding='utf-8', errors='replace')
            raw_b = pb.read_text(encoding='utf-8', errors='replace')
            norm_a = normalize_for_compare(raw_a)
            norm_b = normalize_for_compare(raw_b)
            h_a, h_b = compute_diff_highlights(norm_a, norm_b)
            self._apply_content(raw_a, raw_b, norm_a, norm_b, h_a, h_b, name)
        except Exception as e:
            self._apply_content_error(str(e), name)

    def _apply_content(self, raw_a, raw_b, norm_a, norm_b, h_a, h_b, name):
        """应用加载完成的内容"""
        self._last_content = (raw_a, raw_b, norm_a, norm_b, h_a, h_b)
        self.content_hint.config(text=f'对比: {name}', foreground='')
        self._refresh_content()

    def _apply_content_error(self, err_msg: str, name: str):
        """加载失败"""
        self.text_a.delete('1.0', tk.END)
        self.text_a.insert('1.0', f'读取失败: {err_msg}')
        self.text_b.delete('1.0', tk.END)
        self.text_b.insert('1.0', f'读取失败: {err_msg}')
        self.content_hint.config(text=f'对比: {name} (失败)', foreground='#c00')

    def _refresh_content(self):
        if not hasattr(self, '_last_content'):
            return
        raw_a, raw_b, norm_a, norm_b, h_a, h_b = self._last_content
        if self.show_normalized.get():
            apply_highlights_to_text_widget(self.text_a, norm_a, h_a)
            apply_highlights_to_text_widget(self.text_b, norm_b, h_b)
        else:
            apply_highlights_to_text_widget(self.text_a, raw_a, [])
            apply_highlights_to_text_widget(self.text_b, raw_b, [])


def main():
    import sys
    root = tk.Tk()
    app = MainWindow(root)

    if len(sys.argv) >= 3:
        dir_a = Path(sys.argv[1])
        dir_b = Path(sys.argv[2])
        if dir_a.is_dir() and dir_b.is_dir():
            app.dir_a_var.set(str(dir_a))
            app.dir_b_var.set(str(dir_b))
            root.after(100, app._load_compare)

    root.mainloop()


if __name__ == '__main__':
    try:
        main()
    except Exception as e:
        import traceback
        print('启动失败:', e)
        traceback.print_exc()
        input('按回车键退出...')
