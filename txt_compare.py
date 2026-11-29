#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
批量对比两个目录下同名 txt 文件的可视化工具
- 左右分块布局：目录及文件列表左右对照，选中文件后内容对比直接展示在下方
- 归一化文本后对比（忽略换行、标点），解决换行不一致导致无法直观看出差异
"""
from __future__ import annotations

import os
import threading
from pathlib import Path

from asr_analysis import confusion_pairs, file_rankings
from asr_core import (
    Cancelled,
    DEFAULT_FILLERS,
    DEFAULT_TOKEN_FILLERS,
    Options as CoreOptions,
    Pair,
    align as core_align,
    evaluate as core_evaluate,
    evaluate_dataset,
    filter_ops as core_filter_ops,
    make_evaluation_options,
    normalize as core_normalize,
    parse_filler_words,
    read_text as core_read_text,
    same_directory,
    sha256_file,
    statistics as core_statistics,
    sum_stats,
)
from asr_export import export_workbook

try:
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk
    HAS_TK = True
except ImportError:
    tk = None
    filedialog = None
    messagebox = None
    ttk = None
    HAS_TK = False

try:
    import openpyxl  # noqa: F401
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

FILLER_WORDS = frozenset(DEFAULT_FILLERS)
FILLER_PHRASES = ('那个', '就是', '然后', '你知道')
LARGE_DATASET_FILE_THRESHOLD = 5000
FULLWIDTH_SPACE = '\u3000'

STATUS_FILTER_OPTIONS = (
    ('全部', 'all'),
    ('仅差异', 'diff'),
    ('缺失与异常', 'issues'),
    ('完全相同', 'same'),
)

SORT_MODE_OPTIONS = (
    ('默认路径', 'name'),
    ('CER 降序', 'cer_desc'),
    ('错误数降序', 'errors_desc'),
)


def normalize_for_compare(text: str, ignore_filler: bool = False) -> str:
    """统一归一化入口，保留兼容 API。"""
    options = CoreOptions(filler_mode='character' if ignore_filler else 'off', unicode_form='NFKC')
    return core_normalize(text, options).text


def read_text_auto(path: Path, encoding: str = 'auto') -> str:
    """严格读取文本；编码歧义直接报错，不将乱码当成 ASR 内容。"""
    return core_read_text(path, encoding).text


def _cer_char_sequences(ref: str, hyp: str) -> tuple:
    """CER 计数字符序列：去掉归一化空格，按 Unicode 字符计。"""
    return ref.replace(' ', ''), hyp.replace(' ', '')


def compute_cer_stats(ref: str, hyp: str) -> dict:
    """精确 Levenshtein CER；最短路径相同优先替换。"""
    ref_c, hyp_c = _cer_char_sequences(ref, hyp)
    ops = core_align(ref_c, hyp_c)
    stats = core_statistics(ops, len(ref_c))
    if not ref_c and not stats['errors']:
        stats['cer'] = 0.0
    return stats


def compute_corpus_cer(
    file_list: list,
    ignore_filler: bool = False,
    filter_filler_only: bool = False,
    encoding_a: str = 'auto',
    encoding_b: str = 'auto',
) -> dict:
    """汇总 corpus-level CER，沿用统一核心对齐口径。"""
    vals = []
    skipped = 0
    for name, pa, pb, status in file_list:
        if not pa or not pb or status not in ('same', 'diff', 'error'):
            continue
        try:
            pair = Pair(name, pa, pb, 'paired')
            opts = CoreOptions(
                filler_mode='character' if ignore_filler else 'off',
                filter_filler_diffs=filter_filler_only,
                unicode_form='NFKC',
                encoding_a=encoding_a,
                encoding_b=encoding_b,
            )
            vals.append(core_evaluate(pair, opts).stats)
        except Exception:
            skipped += 1
    result = sum_stats(vals)
    result.update(compared_files=len(vals), skipped_files=skipped)
    return result


def build_file_list(
    dir_a: Path,
    dir_b: Path,
    ignore_filler: bool = False,
    filter_filler_only: bool = False,
    encoding_a: str = 'auto',
    encoding_b: str = 'auto',
) -> list:
    """构建全量文件列表，按相对路径对齐，复用 asr_core 统一评测口径。"""
    opts = make_evaluation_options(
        filler_mode='character' if ignore_filler else 'off',
        filter_filler_diffs=filter_filler_only,
        encoding_a=encoding_a,
        encoding_b=encoding_b,
        raw_cer=False,
    )
    dataset = evaluate_dataset(dir_a, dir_b, opts)
    return [
        (item.pair.name if item.pair.status != 'scan_notice' else f'{item.pair.name} {item.pair.detail}',
         item.pair.path_a, item.pair.path_b, item.pair.status)
        for item in dataset.summaries
    ]


def filter_and_sort_file_rows(
    rows: list,
    dataset_by_name: dict,
    query: str = '',
    status_filter: str = 'all',
    sort_mode: str = 'name',
) -> list:
    """按关键词、状态筛选并对文件列表排序（纯函数，便于单测）。"""
    q = (query or '').strip().casefold()
    visible = []
    for row in rows:
        name, _pa, _pb, status = row
        if q and q not in name.casefold():
            continue
        if status_filter == 'diff' and status != 'diff':
            continue
        if status_filter == 'same' and status != 'same':
            continue
        if status_filter == 'issues' and status not in ('only_a', 'only_b', 'error', 'scan_notice'):
            continue
        visible.append(row)

    if sort_mode == 'cer_desc':
        def cer_key(row):
            item = dataset_by_name.get(row[0])
            stats = item.stats if item is not None else None
            if stats is None:
                return (-1, -1.0, -1, row[0])
            cer = stats.get('cer')
            if cer is None:
                # Empty reference with insertions ranks above 0% but below numeric CER
                return (1, float(stats.get('errors', 0)), stats.get('errors', 0), row[0])
            return (2, float(cer), stats.get('errors', 0), row[0])
        visible.sort(key=cer_key, reverse=True)
    elif sort_mode == 'errors_desc':
        def err_key(row):
            item = dataset_by_name.get(row[0])
            stats = item.stats if item is not None else None
            if stats is None:
                return (-1, -1, row[0])
            return (1, int(stats.get('errors', 0)), row[0])
        visible.sort(key=err_key, reverse=True)
    return visible


def _trim_highlight_spaces(text: str, start: int, end: int) -> tuple:
    """去除高亮区间首尾的空格，避免将空格计入差异。"""
    while start < end and text[start:start + 1].isspace():
        start += 1
    while end > start and text[end - 1:end].isspace():
        end -= 1
    return start, end


def map_normalized_highlights_to_raw(
    raw: str,
    normalized: str,
    highlights: list,
    ignore_filler: bool = False,
    filler_mode: str = None,
    fillers: tuple = None,
) -> list:
    """按归一化字符到原文字符的顺序映射高亮区间。"""
    mode = filler_mode if filler_mode is not None else ('character' if ignore_filler else 'off')
    opts = make_evaluation_options(filler_mode=mode, fillers=fillers, raw_cer=False)
    doc = core_normalize(raw, opts)
    result = []
    for start, end, tag in highlights:
        if start < end:
            lo, hi = doc.raw_span(start, end)
            result.append((lo, hi, tag))
    return result


def compute_diff_highlights(norm_a: str, norm_b: str, ops=None):
    """基于统一精确编辑路径生成左右高亮。"""
    ha, hb = [], []
    for op in (ops if ops is not None else core_align(norm_a, norm_b)):
        if op.tag in ('equal', 'ignored'):
            continue
        if op.tag == 'replace':
            ha.append((op.a1, op.a2, 'change'))
            hb.append((op.b1, op.b2, 'change'))
        elif op.tag == 'delete':
            ha.append((op.a1, op.a2, 'remove'))
        elif op.tag == 'insert':
            hb.append((op.b1, op.b2, 'add'))
    return ha, hb


def compute_aligned_diff(norm_a: str, norm_b: str, ops=None):
    """按统一编辑路径补全角空格，保证左右可视宽度一致。"""
    buf_a, buf_b, ha, hb = [], [], [], []
    pa = pb = 0
    for op in (ops if ops is not None else core_align(norm_a, norm_b)):
        x, y = norm_a[op.a1:op.a2], norm_b[op.b1:op.b2]
        if op.tag == 'equal':
            buf_a.append(x)
            buf_b.append(y)
            pa += len(x)
            pb += len(y)
        elif op.tag == 'ignored':
            width = max(len(x), len(y))
            buf_a.append(x + FULLWIDTH_SPACE * (width - len(x)))
            buf_b.append(y + FULLWIDTH_SPACE * (width - len(y)))
            if x:
                ha.append((pa, pa + len(x), 'ignored'))
            if y:
                hb.append((pb, pb + len(y), 'ignored'))
            pa += width
            pb += width
        elif op.tag == 'replace':
            width = max(len(x), len(y))
            buf_a.append(x + FULLWIDTH_SPACE * (width - len(x)))
            buf_b.append(y + FULLWIDTH_SPACE * (width - len(y)))
            if x:
                ha.append((pa, pa + len(x), 'change'))
            if y:
                hb.append((pb, pb + len(y), 'change'))
            pa += width
            pb += width
        elif op.tag == 'delete':
            buf_a.append(x)
            buf_b.append(FULLWIDTH_SPACE * len(x))
            ha.append((pa, pa + len(x), 'remove'))
            pa += len(x)
            pb += len(x)
        elif op.tag == 'insert':
            buf_a.append(FULLWIDTH_SPACE * len(y))
            buf_b.append(y)
            hb.append((pb, pb + len(y), 'add'))
            pa += len(y)
            pb += len(y)
    return ''.join(buf_a), ''.join(buf_b), ha, hb


def _split_oversized_blocks(blocks: list, max_len: int) -> list:
    """将超长 opcode 块拆成多个子块，便于 Unified Diff 分段展示。"""
    result = []
    for blk in blocks:
        tag, seg_a, seg_b, i1, i2, j1, j2, sa, ea, sb, eb = blk
        blen = max(len(seg_a), len(seg_b)) if tag != 'equal' else len(seg_a)
        if blen <= max_len:
            result.append(blk)
            continue
        if tag == 'equal':
            for off in range(0, len(seg_a), max_len):
                part = seg_a[off:off + max_len]
                p1, p2 = i1 + off, i1 + off + len(part)
                result.append((tag, part, part, p1, p2, p1, p2, p1, p2, p1, p2))
            continue
        if tag == 'delete':
            for off in range(0, len(seg_a), max_len):
                part = seg_a[off:off + max_len]
                p1, p2 = i1 + off, i1 + off + len(part)
                ps, pe = _trim_highlight_spaces(seg_a, off, off + len(part))
                result.append((tag, part, '', p1, p2, j1, j1, i1 + ps, i1 + pe, j1, j1))
            continue
        if tag == 'insert':
            for off in range(0, len(seg_b), max_len):
                part = seg_b[off:off + max_len]
                p1, p2 = j1 + off, j1 + off + len(part)
                ps, pe = _trim_highlight_spaces(seg_b, off, off + len(part))
                result.append((tag, '', part, i1, i1, p1, p2, i1, i1, j1 + ps, j1 + pe))
            continue
        step = max_len
        la, lb = len(seg_a), len(seg_b)
        for off_a in range(0, la, step):
            sub_a = seg_a[off_a:off_a + step]
            ratio_end = min(off_a + step, la)
            off_b_end = round(ratio_end / la * lb) if la else 0
            off_b_start = round(off_a / la * lb) if la else 0
            sub_b = seg_b[off_b_start:off_b_end]
            p_i1, p_i2 = i1 + off_a, i1 + off_a + len(sub_a)
            p_j1, p_j2 = j1 + off_b_start, j1 + off_b_start + len(sub_b)
            ps, pe = _trim_highlight_spaces(sub_a, 0, len(sub_a))
            qs, qe = _trim_highlight_spaces(sub_b, 0, len(sub_b))
            result.append((tag, sub_a, sub_b, p_i1, p_i2, p_j1, p_j2,
                           p_i1 + ps, p_i1 + pe, p_j1 + qs, p_j1 + qe))
    return result


def compute_unified_diff_chunks(norm_a: str, norm_b: str, chunk_size: int = 45, ops=None) -> list:
    """四阶段处理：opcode -> 智能切块（仅在 Equal 处断）-> 垂直补位 -> 返回可渲染的片段对。"""
    opcodes = [(op.tag, op.a1, op.a2, op.b1, op.b2) for op in (ops if ops is not None else core_align(norm_a, norm_b))]
    blocks = []
    for tag, i1, i2, j1, j2 in opcodes:
        seg_a = norm_a[i1:i2] if i2 > i1 else ''
        seg_b = norm_b[j1:j2] if j2 > j1 else ''
        sa, ea = _trim_highlight_spaces(norm_a, i1, i2) if seg_a else (i1, i1)
        sb, eb = _trim_highlight_spaces(norm_b, j1, j2) if seg_b else (j1, j1)
        blocks.append((tag, seg_a, seg_b, i1, i2, j1, j2, sa, ea, sb, eb))
    blocks = _split_oversized_blocks(blocks, max(chunk_size, 20))

    chunks_raw = []
    cur = []
    cur_len = 0
    for blk in blocks:
        tag, seg_a, seg_b = blk[0], blk[1], blk[2]
        blen = max(len(seg_a), len(seg_b)) if tag != 'equal' else len(seg_a)
        if tag == 'equal' and cur and cur_len + blen > chunk_size:
            take = max(0, chunk_size - cur_len)
            if take > 0:
                part_a = seg_a[:take]
                rest_a = seg_a[take:]
                cur.append(('equal', part_a, part_a, blk[3], blk[3] + take, blk[5], blk[5] + take,
                            blk[3], blk[3] + take, blk[5], blk[5] + take))
                chunks_raw.append(cur)
                cur = []
                cur_len = 0
                if rest_a:
                    cur.append(('equal', rest_a, rest_a, blk[3] + take, blk[4], blk[5] + take, blk[6],
                                blk[3] + take, blk[4], blk[5] + take, blk[6]))
                    cur_len = len(rest_a)
            else:
                chunks_raw.append(cur)
                cur = [blk]
                cur_len = blen
        else:
            cur.append(blk)
            cur_len += blen
            if tag == 'equal' and cur_len >= chunk_size:
                chunks_raw.append(cur)
                cur = []
                cur_len = 0
    if cur:
        chunks_raw.append(cur)

    result = []
    for chunk_blocks in chunks_raw:
        buf_a, buf_b = [], []
        ha, hb = [], []
        pa = pb = 0
        for tag, seg_a, seg_b, i1, i2, j1, j2, sa, ea, sb, eb in chunk_blocks:
            if tag == 'equal':
                buf_a.append(seg_a)
                buf_b.append(seg_b)
                pa += len(seg_a)
                pb += len(seg_b)
            elif tag == 'ignored':
                width = max(len(seg_a), len(seg_b))
                buf_a.append(seg_a + FULLWIDTH_SPACE * (width - len(seg_a)))
                buf_b.append(seg_b + FULLWIDTH_SPACE * (width - len(seg_b)))
                if sa < ea:
                    ha.append((pa + (sa - i1), pa + (ea - i1), 'ignored'))
                if sb < eb:
                    hb.append((pb + (sb - j1), pb + (eb - j1), 'ignored'))
                pa += width
                pb += width
            elif tag == 'delete':
                buf_a.append(seg_a)
                buf_b.append(FULLWIDTH_SPACE * len(seg_a))
                if sa < ea:
                    ha.append((pa + (sa - i1), pa + (ea - i1), 'remove'))
                pa += len(seg_a)
                pb += len(seg_a)
            elif tag == 'insert':
                buf_a.append(FULLWIDTH_SPACE * len(seg_b))
                buf_b.append(seg_b)
                if sb < eb:
                    hb.append((pb + (sb - j1), pb + (eb - j1), 'add'))
                pa += len(seg_b)
                pb += len(seg_b)
            elif tag == 'replace':
                width = max(len(seg_a), len(seg_b))
                buf_a.append(seg_a + FULLWIDTH_SPACE * (width - len(seg_a)))
                buf_b.append(seg_b + FULLWIDTH_SPACE * (width - len(seg_b)))
                if sa < ea:
                    ha.append((pa + (sa - i1), pa + (ea - i1), 'change'))
                if sb < eb:
                    hb.append((pb + (sb - j1), pb + (eb - j1), 'change'))
                pa += width
                pb += width
        result.append((''.join(buf_a), ''.join(buf_b), ha, hb))
    return result


def build_diff_jump_positions(h_a: list, h_b: list, aligned: bool = False) -> list:
    """根据左右高亮列表生成可跳转的差异位置 [(pos_a, pos_b), ...]。"""
    eff_a = [(s, e, tag) for s, e, tag in h_a if tag != 'ignored']
    eff_b = [(s, e, tag) for s, e, tag in h_b if tag != 'ignored']
    if aligned:
        starts = sorted({s for s, _, _ in eff_a} | {s for s, _, _ in eff_b})
        return [(s, s) for s in starts]
    positions = []
    ia = ib = 0
    while ia < len(eff_a) or ib < len(eff_b):
        if ia < len(eff_a) and ib < len(eff_b):
            sa, _, ta = eff_a[ia]
            sb, _, tb = eff_b[ib]
            if ta == 'change' and tb == 'change':
                positions.append((sa, sb))
                ia += 1
                ib += 1
            elif sa <= sb:
                positions.append((sa, sb))
                ia += 1
            else:
                positions.append((sa, sb))
                ib += 1
        elif ia < len(eff_a):
            sa = eff_a[ia][0]
            positions.append((sa, eff_b[-1][0] if eff_b else 0))
            ia += 1
        else:
            sb = eff_b[ib][0]
            positions.append((eff_a[-1][0] if eff_a else 0, sb))
            ib += 1
    return positions


def apply_highlights_to_text_widget(widget, text: str, highlights: list):
    """清空 Text 并填入内容，按字符偏移量应用高亮标签。"""
    widget.config(state=tk.NORMAL)
    widget.delete('1.0', tk.END)
    widget.insert('1.0', text)
    for start, end, tag in highlights:
        if start < end:
            widget.tag_add(tag, f'1.0+{start}c', f'1.0+{end}c')


# --- 主窗口：左右分块 + 内容对比内嵌 ---
class MainWindow:
    def __init__(self, root):
        if not HAS_TK:
            raise RuntimeError('当前 Python 环境未安装 tkinter，无法启动图形界面')
        self.root = root
        self.root.title('ASR 识别准确率分析工具')
        self.root.geometry('1280x820')
        self.root.minsize(1000, 650)
        self.root.resizable(True, True)
        self.dir_a_var = tk.StringVar()
        self.dir_b_var = tk.StringVar()
        self.encoding_a_var = tk.StringVar(value='utf-8')
        self.encoding_b_var = tk.StringVar(value='utf-8')
        self.file_list_data: list = []
        self._all_file_list_data: list = []
        self.file_search_var = tk.StringVar()
        self.status_filter_label = tk.StringVar(value=STATUS_FILTER_OPTIONS[0][0])
        self.sort_mode_label = tk.StringVar(value=SORT_MODE_OPTIONS[0][0])
        self._list_corpus_stats = None
        self._list_dataset = None
        self.show_normalized = tk.BooleanVar(value=True)
        self.use_aligned = tk.BooleanVar(value=True)
        self.use_unified_diff = tk.BooleanVar(value=False)
        self.ignore_filler = tk.BooleanVar(value=False)
        self.filter_filler_export = tk.BooleanVar(value=False)
        self.filler_mode_var = tk.StringVar(value='character')
        self.custom_fillers_text = ''
        self.use_rich_text_export = tk.BooleanVar(value=True)
        self._load_job_id = 0
        self._export_job_id = 0
        self._content_job_id = 0
        self._cancel_event = threading.Event()
        self._closing = False
        self._analysis_win = None

        self._setup_styles()
        self.root.protocol('WM_DELETE_WINDOW', self._on_close)

        # ========== 顶部：品牌标题 + 目录选择 ==========
        title_frame = ttk.Frame(self.root, padding=(22, 18, 22, 6))
        title_frame.pack(fill=tk.X)
        ttk.Label(title_frame, text='ASR 识别准确率分析', style='Title.TLabel').pack(anchor='w')
        ttk.Label(title_frame, text='对比参考文本与识别结果，统一查看 CER、内容 CER 与差异明细', style='Subtitle.TLabel').pack(anchor='w', pady=(3, 0))

        top_frame = ttk.Frame(self.root, padding=(18, 8, 18, 12))
        top_frame.pack(fill=tk.X)
        top_frame.columnconfigure(0, weight=1)
        top_frame.columnconfigure(1, weight=1)
        top_frame.columnconfigure(2, weight=0)

        left_dir = ttk.LabelFrame(top_frame, text='参考文本 · 目录 A', padding=10, style='Card.TLabelframe')
        left_dir.grid(row=0, column=0, sticky='ew', padx=(0, 4))
        left_dir.columnconfigure(0, weight=1)
        row_a = ttk.Frame(left_dir, style='Card.TFrame')
        row_a.grid(row=0, column=0, sticky='ew')
        row_a.columnconfigure(0, weight=1)
        ttk.Entry(row_a, textvariable=self.dir_a_var, width=30).grid(row=0, column=0, sticky='ew', padx=(0, 4))
        ttk.Button(row_a, text='选择目录', style='Secondary.TButton', command=lambda: self._browse(self.dir_a_var)).grid(row=0, column=1, padx=(6, 0))
        ttk.Label(row_a, text='编码').grid(row=0, column=2, padx=(6, 2))
        encoding_a_combo = ttk.Combobox(row_a, style='Modern.TCombobox', textvariable=self.encoding_a_var, values=('auto', 'utf-8', 'utf-16-le', 'utf-16-be', 'gb18030', 'gbk', 'big5'), state='readonly', width=10)
        encoding_a_combo.grid(row=0, column=3)
        encoding_a_combo.bind('<<ComboboxSelected>>', self._on_evaluation_config_change)

        right_dir = ttk.LabelFrame(top_frame, text='识别结果 · 目录 B', padding=10, style='Card.TLabelframe')
        right_dir.grid(row=0, column=1, sticky='ew', padx=(4, 0))
        right_dir.columnconfigure(0, weight=1)
        row_b = ttk.Frame(right_dir, style='Card.TFrame')
        row_b.grid(row=0, column=0, sticky='ew')
        row_b.columnconfigure(0, weight=1)
        ttk.Entry(row_b, textvariable=self.dir_b_var, width=30).grid(row=0, column=0, sticky='ew', padx=(0, 4))
        ttk.Button(row_b, text='选择目录', style='Secondary.TButton', command=lambda: self._browse(self.dir_b_var)).grid(row=0, column=1, padx=(6, 0))
        ttk.Label(row_b, text='编码').grid(row=0, column=2, padx=(6, 2))
        encoding_b_combo = ttk.Combobox(row_b, style='Modern.TCombobox', textvariable=self.encoding_b_var, values=('auto', 'utf-8', 'utf-16-le', 'utf-16-be', 'gb18030', 'gbk', 'big5'), state='readonly', width=10)
        encoding_b_combo.grid(row=0, column=3)
        encoding_b_combo.bind('<<ComboboxSelected>>', self._on_evaluation_config_change)

        ttk.Separator(top_frame, orient=tk.HORIZONTAL).grid(row=1, column=0, columnspan=2, sticky='ew', pady=(14, 0))
        btn_bar = ttk.Frame(top_frame)
        btn_bar.grid(row=2, column=0, columnspan=2, pady=(12, 0), sticky='ew')
        self.load_button = ttk.Button(btn_bar, text='开始评测', command=self._load_compare, style='Primary.TButton')
        self.load_button.pack(side=tk.LEFT, padx=2)
        self.export_button = ttk.Button(btn_bar, text='导出评测报告', command=self._batch_export_diff, style='Accent.TButton')
        self.export_button.pack(side=tk.LEFT, padx=2)
        self.analysis_button = ttk.Button(btn_bar, text='分析概览', command=self._open_analysis_window, style='Secondary.TButton')
        self.analysis_button.pack(side=tk.LEFT, padx=2)
        self.cancel_button = ttk.Button(btn_bar, text='取消任务', style='Secondary.TButton', command=self._cancel_current_task, state=tk.DISABLED)
        self.cancel_button.pack(side=tk.LEFT, padx=2)
        ttk.Label(btn_bar, text='语气词模式：').pack(side=tk.LEFT, padx=(8, 2))
        filler_combo = ttk.Combobox(btn_bar, style='Modern.TCombobox', textvariable=self.filler_mode_var, values=('character', 'token'), state='readonly', width=10)
        filler_combo.pack(side=tk.LEFT, padx=2)
        filler_combo.bind('<<ComboboxSelected>>', self._on_evaluation_config_change)
        ttk.Button(btn_bar, text='自定义词表', style='Secondary.TButton', command=self._edit_custom_fillers).pack(side=tk.LEFT, padx=2)
        ttk.Checkbutton(btn_bar, text='仅过滤语气词差异', variable=self.filter_filler_export,
                        command=self._on_filter_filler_change).pack(side=tk.LEFT, padx=4)
        ttk.Checkbutton(btn_bar, text='Excel 富文本高亮', variable=self.use_rich_text_export).pack(side=tk.LEFT, padx=2)

        # ========== 中部：文件列表（左右分块） ==========
        main_paned = ttk.PanedWindow(self.root, orient=tk.VERTICAL)
        main_paned.pack(fill=tk.BOTH, expand=True, padx=18, pady=(0, 8))

        list_frame = ttk.Frame(main_paned)
        main_paned.add(list_frame, weight=1)

        list_toolbar = ttk.Frame(list_frame, padding=(2, 0, 2, 7))
        list_toolbar.pack(fill=tk.X)
        ttk.Label(list_toolbar, text='文件定位', style='Section.TLabel').pack(side=tk.LEFT, padx=(0, 8))
        search_entry = ttk.Entry(list_toolbar, textvariable=self.file_search_var, width=34)
        search_entry.pack(side=tk.LEFT, fill=tk.X, expand=False)
        search_entry.bind('<Return>', self._on_file_search)
        ttk.Label(list_toolbar, text='状态：').pack(side=tk.LEFT, padx=(10, 2))
        filter_combo = ttk.Combobox(
            list_toolbar,
            style='Modern.TCombobox',
            textvariable=self.status_filter_label,
            values=tuple(lbl for lbl, _ in STATUS_FILTER_OPTIONS),
            state='readonly',
            width=10,
        )
        filter_combo.pack(side=tk.LEFT, padx=2)
        filter_combo.bind('<<ComboboxSelected>>', self._on_file_search)
        ttk.Label(list_toolbar, text='排序：').pack(side=tk.LEFT, padx=(10, 2))
        sort_combo = ttk.Combobox(
            list_toolbar,
            style='Modern.TCombobox',
            textvariable=self.sort_mode_label,
            values=tuple(lbl for lbl, _ in SORT_MODE_OPTIONS),
            state='readonly',
            width=11,
        )
        sort_combo.pack(side=tk.LEFT, padx=2)
        sort_combo.bind('<<ComboboxSelected>>', self._on_file_search)
        ttk.Button(list_toolbar, text='重置筛选', style='Secondary.TButton', command=self._reset_file_filters).pack(side=tk.RIGHT)
        self.file_search_var.trace_add('write', lambda *_: self._on_file_search())

        list_paned = ttk.PanedWindow(list_frame, orient=tk.HORIZONTAL)
        list_paned.pack(fill=tk.BOTH, expand=True)

        # 左：目录A 文件列表
        left_list_frame = ttk.LabelFrame(list_paned, text='目录 A 文件', padding=7, style='Card.TLabelframe')
        list_paned.add(left_list_frame, weight=1)
        self.list_a = tk.Listbox(left_list_frame, font=('Consolas', 10), selectmode=tk.SINGLE, height=12,
                                 highlightthickness=0, relief=tk.FLAT, bg='#ffffff', selectbackground='#dbeafe', selectforeground='#17324d', activestyle='none', bd=0)
        scroll_a = ttk.Scrollbar(left_list_frame, command=self.list_a.yview)
        self.list_a.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scroll_a.pack(side=tk.RIGHT, fill=tk.Y)
        self.list_a.config(yscrollcommand=scroll_a.set)
        self.list_a.bind('<Double-1>', lambda e: self._load_selected())

        # 右：目录B 文件列表
        right_list_frame = ttk.LabelFrame(list_paned, text='目录 B 文件', padding=7, style='Card.TLabelframe')
        list_paned.add(right_list_frame, weight=1)
        self.list_b = tk.Listbox(right_list_frame, font=('Consolas', 10), selectmode=tk.SINGLE, height=12,
                                 highlightthickness=0, relief=tk.FLAT, bg='#ffffff', selectbackground='#dbeafe', selectforeground='#17324d', activestyle='none', bd=0)
        scroll_b = ttk.Scrollbar(right_list_frame, command=self.list_b.yview)
        self.list_b.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scroll_b.pack(side=tk.RIGHT, fill=tk.Y)
        self.list_b.config(yscrollcommand=scroll_b.set)
        self.list_b.bind('<Double-1>', lambda e: self._load_selected())

        # ========== 底部：内容对比（左右分块） ==========
        content_frame = ttk.Frame(main_paned)
        main_paned.add(content_frame, weight=2)

        content_frame.columnconfigure(0, weight=1)
        content_frame.rowconfigure(2, weight=1)

        content_toolbar = ttk.Frame(content_frame, padding=2)
        content_toolbar.grid(row=0, column=0, sticky='ew')
        content_toolbar.columnconfigure(1, weight=1)
        left_tb = ttk.Frame(content_toolbar)
        left_tb.grid(row=0, column=0, sticky='w')
        ttk.Checkbutton(left_tb, text='显示归一化内容（忽略换行/标点）', variable=self.show_normalized, command=self._on_display_option_change).pack(side=tk.LEFT)
        ttk.Checkbutton(left_tb, text='空白对齐', variable=self.use_aligned, command=self._on_display_option_change).pack(side=tk.LEFT, padx=(8, 0))
        ttk.Checkbutton(left_tb, text='上下交错 (Unified Diff)', variable=self.use_unified_diff, command=self._on_unified_diff_change).pack(side=tk.LEFT, padx=(8, 0))
        ttk.Checkbutton(left_tb, text='忽略语气词（啊呢吧哦嗯等）', variable=self.ignore_filler, command=self._on_ignore_filler_change).pack(side=tk.LEFT, padx=(8, 0))
        right_tb = ttk.Frame(content_toolbar)
        right_tb.grid(row=0, column=2, sticky='e')
        ttk.Label(right_tb, text='图例:', font=('', 8)).pack(side=tk.LEFT, padx=(0, 4))
        for lbl, bg in [('删除', '#ffcdd2'), ('新增', '#c8e6c9'), ('修改', '#fff9c4')]:
            f = ttk.Frame(right_tb)
            f.pack(side=tk.LEFT, padx=2)
            tk.Label(f, text='  ', bg=bg, width=2).pack(side=tk.LEFT)
            ttk.Label(f, text=lbl, font=('', 8)).pack(side=tk.LEFT)
        ttk.Button(right_tb, text='上一差异', width=10, style='Secondary.TButton', command=self._prev_diff).pack(side=tk.LEFT, padx=(8, 3))
        ttk.Button(right_tb, text='下一差异', width=10, style='Secondary.TButton', command=self._next_diff).pack(side=tk.LEFT, padx=3)
        self.root.bind('<F3>', lambda e: self._next_diff())

        info_row = ttk.Frame(content_frame, padding=(0, 4))
        info_row.grid(row=1, column=0, sticky='ew')
        info_row.columnconfigure(1, weight=1)
        ttk.Label(info_row, text='对比文件:', font=('', 9)).grid(row=0, column=0, sticky='w', padx=(0, 4))
        self.file_hint_label = ttk.Label(info_row, text='双击文件查看内容对比', foreground='gray', font=('Consolas', 9))
        self.file_hint_label.grid(row=0, column=1, sticky='w')
        self.cer_label = ttk.Label(info_row, text='', foreground='#333', font=('Consolas', 9))
        self.cer_label.grid(row=0, column=2, sticky='e', padx=(16, 0))

        self.content_container = ttk.Frame(content_frame)
        self.content_container.grid(row=2, column=0, sticky='nsew')
        self.content_container.columnconfigure(0, weight=1)
        self.content_container.rowconfigure(0, weight=1)

        self.content_paned = ttk.PanedWindow(self.content_container, orient=tk.HORIZONTAL)
        self.content_paned.pack(fill=tk.BOTH, expand=True)

        left_content = ttk.LabelFrame(self.content_paned, text='内容 A · 参考文本', padding=7, style='Card.TLabelframe')
        self.content_paned.add(left_content, weight=1)
        self.text_a = tk.Text(left_content, wrap=tk.WORD, font=('Consolas', 10), padx=8, pady=8,
                              bg='#fafafa', relief=tk.FLAT, highlightthickness=0, insertbackground='#333')
        scroll_ta = ttk.Scrollbar(left_content, command=self.text_a.yview)
        self.text_a.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scroll_ta.pack(side=tk.RIGHT, fill=tk.Y)
        self.text_a.config(yscrollcommand=scroll_ta.set)

        right_content = ttk.LabelFrame(self.content_paned, text='内容 B · 识别结果', padding=7, style='Card.TLabelframe')
        self.content_paned.add(right_content, weight=1)
        self.text_b = tk.Text(right_content, wrap=tk.WORD, font=('Consolas', 10), padx=8, pady=8,
                              bg='#fafafa', relief=tk.FLAT, highlightthickness=0, insertbackground='#333')
        scroll_tb = ttk.Scrollbar(right_content, command=self.text_b.yview)
        self.text_b.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scroll_tb.pack(side=tk.RIGHT, fill=tk.Y)
        self.text_b.config(yscrollcommand=scroll_tb.set)

        for widget in (self.text_a, self.text_b):
            widget.tag_configure('add', background='#c8e6c9')
            widget.tag_configure('remove', background='#ffcdd2')
            widget.tag_configure('change', background='#fff9c4')
            widget.tag_configure('ignored', background='#eeeeee', foreground='#777777')

        self.unified_frame = ttk.LabelFrame(self.content_container, text='统一差异视图', padding=7, style='Card.TLabelframe')
        self.text_unified = tk.Text(self.unified_frame, wrap=tk.WORD, font=('Consolas', 10), padx=8, pady=8,
                                    bg='#fafafa', relief=tk.FLAT, highlightthickness=0, insertbackground='#333')
        scroll_unified = ttk.Scrollbar(self.unified_frame, command=self.text_unified.yview)
        self.text_unified.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scroll_unified.pack(side=tk.RIGHT, fill=tk.Y)
        self.text_unified.config(yscrollcommand=scroll_unified.set)
        self.text_unified.tag_configure('remove', background='#ffcdd2')
        self.text_unified.tag_configure('change', background='#fff9c4')
        self.text_unified.tag_configure('add', background='#c8e6c9')
        self.text_unified.tag_configure('sep', foreground='#999', font=('Consolas', 9))
        self.text_unified.tag_configure('prefix', foreground='#666')
        self.text_unified.tag_configure('ignored', background='#eeeeee', foreground='#777777')

        self._sync_scroll_bind()

        self._diff_positions: list = []
        self._content_cache: dict = {}
        self._dataset_snapshot = None
        self._dataset_by_name = {}

        status_frame = ttk.Frame(self.root)
        status_frame.pack(fill=tk.X, padx=8, pady=4)
        status_frame.columnconfigure(0, weight=1)
        self.status_label = ttk.Label(status_frame, text='请选择两个目录后点击「开始评测」', foreground='gray')
        self.status_label.grid(row=0, column=0, sticky='w')

    def _filler_mode(self, enabled):
        return self.filler_mode_var.get() if enabled else 'off'

    def _resolved_fillers(self, mode):
        if self.custom_fillers_text.strip():
            return parse_filler_words(self.custom_fillers_text, filler_mode=mode)
        return DEFAULT_TOKEN_FILLERS if mode == 'token' else DEFAULT_FILLERS

    def _current_evaluation_options(self):
        mode = self._filler_mode(self.ignore_filler.get())
        return make_evaluation_options(
            filler_mode=mode,
            fillers=self._resolved_fillers(mode),
            filter_filler_diffs=self.filter_filler_export.get(),
            encoding_a=self.encoding_a_var.get(),
            encoding_b=self.encoding_b_var.get(),
            raw_cer=False,
        )

    def _dataset_config_matches(self):
        return self._dataset_snapshot is not None and self._dataset_snapshot.options == self._current_evaluation_options()

    def _status_filter_code(self):
        label = self.status_filter_label.get()
        for lbl, code in STATUS_FILTER_OPTIONS:
            if lbl == label:
                return code
        return 'all'

    def _sort_mode_code(self):
        label = self.sort_mode_label.get()
        for lbl, code in SORT_MODE_OPTIONS:
            if lbl == label:
                return code
        return 'name'

    def _set_busy(self, busy: bool):
        if self._closing:
            return
        state = tk.DISABLED if busy else tk.NORMAL
        self.load_button.config(state=state)
        self.export_button.config(state=state)
        self.cancel_button.config(state=tk.NORMAL if busy else tk.DISABLED)

    def _run_background(self, worker, on_success, on_error):
        def target():
            try:
                result = worker()
            except Cancelled as exc:
                self._call_in_ui(self._on_task_cancelled, str(exc))
            except Exception as exc:
                self._call_in_ui(on_error, exc)
            else:
                self._call_in_ui(on_success, result)
        threading.Thread(target=target, daemon=True).start()

    def _call_in_ui(self, fn, *args):
        if self._closing:
            return
        try:
            self.root.after(0, lambda: None if self._closing else fn(*args))
        except tk.TclError:
            pass

    def _on_task_cancelled(self, message='操作已取消'):
        self._set_busy(False)
        self.status_label.config(text=message, foreground='#c60')

    def _cancel_current_task(self):
        self._cancel_event.set()
        self.status_label.config(text='正在取消...', foreground='#c60')

    def _on_close(self):
        self._closing = True
        self._cancel_event.set()
        try:
            self.root.destroy()
        except tk.TclError:
            pass

    def _setup_styles(self):
        style = ttk.Style()
        try:
            if 'clam' in style.theme_names():
                style.theme_use('clam')
        except Exception:
            pass
        bg = '#f4f7fb'
        card = '#ffffff'
        ink = '#17324d'
        muted = '#5c7085'
        primary = '#1d4ed8'
        primary_hover = '#1e40af'
        accent = '#0f766e'
        accent_hover = '#115e59'
        border = '#d9e3ee'
        self.root.configure(bg=bg)
        style.configure('.', background=bg, foreground=ink, font=('Microsoft YaHei UI', 9))
        style.configure('TFrame', background=bg)
        style.configure('Card.TFrame', background=card)
        style.configure('Title.TLabel', background=bg, foreground=ink, font=('Microsoft YaHei UI', 16, 'bold'))
        style.configure('Subtitle.TLabel', background=bg, foreground=muted, font=('Microsoft YaHei UI', 9))
        style.configure('Section.TLabel', background=bg, foreground=ink, font=('Microsoft YaHei UI', 10, 'bold'))
        style.configure('Hint.TLabel', background=bg, foreground=muted, font=('Microsoft YaHei UI', 8))
        style.configure('Card.TLabelframe', background=card, bordercolor=border, relief='solid', borderwidth=1)
        style.configure('Card.TLabelframe.Label', background=card, foreground=ink, font=('Microsoft YaHei UI', 9, 'bold'))
        style.configure('TCheckbutton', background=bg, foreground=ink)
        style.configure('TEntry', fieldbackground='#ffffff', bordercolor=border, padding=4)
        style.configure('Modern.TCombobox', fieldbackground='#ffffff', background='#ffffff', bordercolor=border, padding=3)
        style.configure('Primary.TButton', background=primary, foreground='#ffffff', borderwidth=0, padding=(14, 6), font=('Microsoft YaHei UI', 9, 'bold'))
        style.map('Primary.TButton', background=[('active', primary_hover), ('disabled', '#93c5fd')])
        style.configure('Accent.TButton', background=accent, foreground='#ffffff', borderwidth=0, padding=(14, 6), font=('Microsoft YaHei UI', 9, 'bold'))
        style.map('Accent.TButton', background=[('active', accent_hover), ('disabled', '#99f6e4')])
        style.configure('Secondary.TButton', background='#ffffff', foreground=ink, bordercolor=border, padding=(10, 5))
        style.map('Secondary.TButton', background=[('active', '#e8f0f9')])

    def _browse(self, var: tk.StringVar):
        path = filedialog.askdirectory(title='选择目录')
        if path:
            var.set(path)

    def _start_load_compare(self, restore_filename: str = None, silent_invalid: bool = False):
        """统一目录评测入口，供「开始评测」与配置变更复用。"""
        dir_a = Path(self.dir_a_var.get().strip())
        dir_b = Path(self.dir_b_var.get().strip())
        if not dir_a.is_dir():
            if not silent_invalid:
                messagebox.showerror('错误', f'目录 A 无效：{dir_a}')
            return
        if not dir_b.is_dir():
            if not silent_invalid:
                messagebox.showerror('错误', f'目录 B 无效：{dir_b}')
            return
        if same_directory(dir_a, dir_b):
            if not silent_invalid:
                messagebox.showwarning('提示', '请选择两个不同的目录')
            return

        self.list_a.delete(0, tk.END)
        self.list_b.delete(0, tk.END)
        self._content_cache.clear()
        self._dataset_snapshot = None
        self._dataset_by_name = {}
        self._clear_content()
        self._load_job_id += 1
        job_id = self._load_job_id
        self._cancel_event = threading.Event()
        cancel_event = self._cancel_event
        self._set_busy(True)
        self.status_label.config(text='评测中...', foreground='gray')

        opts = self._current_evaluation_options()

        def worker():
            return evaluate_dataset(dir_a, dir_b, opts, cancel=cancel_event)

        def on_success(dataset):
            if job_id != self._load_job_id:
                return
            self._set_busy(False)
            if dataset.counts.get('total_files', 0) >= LARGE_DATASET_FILE_THRESHOLD:
                self.status_label.config(text='数据集较大：已完成评测；详情和导出可能需要较长时间', foreground='#c60')
            self._dataset_snapshot = dataset
            self._dataset_by_name = {item.pair.name: item for item in dataset.summaries}
            data = [
                (item.pair.name if item.pair.status != 'scan_notice' else f'{item.pair.name} {item.pair.detail}',
                 item.pair.path_a, item.pair.path_b, item.pair.status)
                for item in dataset.summaries
            ]
            self._apply_file_list(data, restore_filename=restore_filename, corpus_stats=dataset.totals, dataset=dataset)

        def on_error(e):
            if job_id != self._load_job_id:
                return
            self._set_busy(False)
            self.status_label.config(text='加载失败', foreground='#c00')
            messagebox.showerror('错误', f'加载失败：{e}')

        self._run_background(worker, on_success, on_error)

    def _load_compare(self):
        self._start_load_compare(restore_filename=None, silent_invalid=False)

    def _batch_export_diff(self):
        """使用与界面相同的精确评测快照，流式写入并原子替换 Excel。"""
        if not HAS_OPENPYXL:
            messagebox.showerror('错误', '请先安装 openpyxl：python -m pip install openpyxl')
            return
        dir_a = Path(self.dir_a_var.get().strip())
        dir_b = Path(self.dir_b_var.get().strip())
        if not dir_a.is_dir() or not dir_b.is_dir():
            messagebox.showerror('错误', '两个目录都必须有效')
            return
        if same_directory(dir_a, dir_b):
            messagebox.showwarning('提示', '请选择两个不同的目录')
            return
        path = filedialog.asksaveasfilename(
            title='保存差异汇总',
            defaultextension='.xlsx',
            filetypes=[('Excel 文件', '*.xlsx'), ('所有文件', '*.*')],
        )
        if not path:
            return
        self._export_job_id += 1
        job_id = self._export_job_id
        opts = self._current_evaluation_options()
        self._cancel_event = threading.Event()
        cancel_event = self._cancel_event
        self._set_busy(True)
        self.status_label.config(text='导出中...', foreground='gray')
        rich_text = self.use_rich_text_export.get()
        snapshot = self._dataset_snapshot

        def worker():
            data = snapshot
            if data is None:
                data = evaluate_dataset(dir_a, dir_b, opts, cancel=cancel_event)
            else:
                if not self._dataset_config_matches():
                    raise ValueError('评测配置已变更，请等待重新评测完成后再导出')
                for item in data.summaries:
                    if item.evaluation is None:
                        continue
                    for current_path, expected in ((item.pair.path_a, item.digest_a),
                                                   (item.pair.path_b, item.digest_b)):
                        if current_path is None or not expected:
                            continue
                        try:
                            digest = sha256_file(current_path)
                        except OSError as exc:
                            raise ValueError(f'文件在评测后不可读：{item.pair.name}；请重新加载') from exc
                        if digest != expected:
                            raise ValueError(f'文件在评测后发生变化：{item.pair.name}；请重新加载后再导出')
            return export_workbook(data, path, rich=rich_text, cancel=cancel_event)

        def on_success(result):
            if job_id != self._export_job_id:
                return
            self._set_busy(False)
            self.status_label.config(
                text=f"已导出 {result['rows']} 条差异（显式截断 {result['truncated_cells']} 个单元格）到 {path}",
                foreground='',
            )
            messagebox.showinfo('完成', f"已导出到\n{path}")

        def on_error(e):
            if job_id != self._export_job_id:
                return
            self._set_busy(False)
            self.status_label.config(text='导出失败', foreground='#c00')
            messagebox.showerror('错误', f'导出失败：{e}')

        self._run_background(worker, on_success, on_error)

    def _edit_custom_fillers(self):
        """弹窗编辑自定义语气词 / 口头禅词表。"""
        win = tk.Toplevel(self.root)
        win.title('自定义语气词 / 口头禅词表')
        win.geometry('460x240')
        win.transient(self.root)
        win.grab_set()
        mode = self.filler_mode_var.get()
        default_words = DEFAULT_TOKEN_FILLERS if mode == 'token' else DEFAULT_FILLERS
        current = self.custom_fillers_text.strip() or ' '.join(default_words)

        frame = ttk.Frame(win, padding=14)
        frame.pack(fill=tk.BOTH, expand=True)
        tip = '单字模式用空格/逗号分隔单字；token 模式支持多字口头禅（如 那个 就是 然后）。'
        ttk.Label(frame, text=tip, wraplength=420).pack(anchor='w', pady=(0, 8))
        text_box = tk.Text(frame, height=5, font=('Consolas', 10))
        text_box.pack(fill=tk.BOTH, expand=True)
        text_box.insert('1.0', current)

        btn_row = ttk.Frame(frame)
        btn_row.pack(fill=tk.X, pady=(10, 0))

        def on_reset():
            self.custom_fillers_text = ''
            text_box.delete('1.0', tk.END)
            text_box.insert('1.0', ' '.join(default_words))

        def on_save():
            self.custom_fillers_text = text_box.get('1.0', tk.END).strip()
            win.destroy()
            if self._dataset_snapshot is not None:
                self._on_evaluation_config_change()

        ttk.Button(btn_row, text='恢复默认', style='Secondary.TButton', command=on_reset).pack(side=tk.LEFT)
        ttk.Button(btn_row, text='保存并应用', style='Primary.TButton', command=on_save).pack(side=tk.RIGHT)

    def _open_analysis_window(self):
        """打开高频混淆字对与文件 CER 排行分析面板。"""
        if self._dataset_snapshot is None:
            messagebox.showinfo('提示', '请先点击「开始评测」加载数据后再查看分析概览。')
            return
        if self._analysis_win is not None and self._analysis_win.winfo_exists():
            self._analysis_win.destroy()

        dataset = self._dataset_snapshot
        win = tk.Toplevel(self.root)
        win.title('ASR 评测分析概览（高频混淆 & 文件排行）')
        win.geometry('960x560')
        self._analysis_win = win

        notebook = ttk.Notebook(win)
        notebook.pack(fill=tk.BOTH, expand=True, padx=12, pady=12)

        # Tab 1: 高频混淆
        tab_conf = ttk.Frame(notebook, padding=8)
        notebook.add(tab_conf, text='高频混淆 Top 100')
        conf_cols = ('ref', 'hyp', 'count', 'examples')
        conf_tree = ttk.Treeview(tab_conf, columns=conf_cols, show='headings')
        for cid, title, w in (('ref', 'Ref 字符', 90), ('hyp', 'Hyp 字符', 90), ('count', '次数', 70), ('examples', '代表性上下文', 620)):
            conf_tree.heading(cid, text=title)
            conf_tree.column(cid, width=w, anchor='w' if cid == 'examples' else 'center')
        conf_scroll = ttk.Scrollbar(tab_conf, orient=tk.VERTICAL, command=conf_tree.yview)
        conf_tree.configure(yscrollcommand=conf_scroll.set)
        conf_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        conf_scroll.pack(side=tk.RIGHT, fill=tk.Y)
        for row in confusion_pairs(dataset, limit=100):
            sample = row.get('examples', '').replace('\n', '  ||  ')
            conf_tree.insert('', tk.END, values=(row['ref'], row['hyp'], row['count'], sample))

        # Tab 2: 文件 CER 排行
        tab_rank = ttk.Frame(notebook, padding=8)
        notebook.add(tab_rank, text='文件 CER 排行 Top 200（双击定位）')
        rank_cols = ('filename', 'cer', 'content_cer', 'errors', 'ref_len', 's', 'd', 'i', 'filtered')
        rank_tree = ttk.Treeview(tab_rank, columns=rank_cols, show='headings')
        for cid, title, w in (
            ('filename', '文件名', 280), ('cer', 'CER (%)', 85), ('content_cer', '内容CER (%)', 95),
            ('errors', '错误数', 70), ('ref_len', 'Ref字符', 75), ('s', '替换', 60),
            ('d', '删除', 60), ('i', '插入', 60), ('filtered', '被过滤', 70),
        ):
            rank_tree.heading(cid, text=title)
            rank_tree.column(cid, width=w, anchor='w' if cid == 'filename' else 'center')
        rank_scroll = ttk.Scrollbar(tab_rank, orient=tk.VERTICAL, command=rank_tree.yview)
        rank_tree.configure(yscrollcommand=rank_scroll.set)
        rank_tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        rank_scroll.pack(side=tk.RIGHT, fill=tk.Y)
        for row in file_rankings(dataset, limit=200):
            cer_str = f"{row['cer']:.2f}" if row['cer'] is not None else 'N/A'
            ccer_str = f"{row['content_cer']:.2f}" if row.get('content_cer') is not None else 'N/A'
            rank_tree.insert('', tk.END, values=(
                row['filename'], cer_str, ccer_str, row['errors'], row['ref_len'],
                row['substitutions'], row['deletions'], row['insertions'], row['filtered'],
            ))

        def on_rank_double_click(_event=None):
            sel = rank_tree.selection()
            if not sel:
                return
            filename = rank_tree.item(sel[0], 'values')[0]
            self._select_file_by_name(filename)
            self.root.lift()

        rank_tree.bind('<Double-1>', on_rank_double_click)

    def _select_file_by_name(self, filename: str):
        for i, row in enumerate(self.file_list_data):
            if row[0] == filename:
                self.list_a.selection_clear(0, tk.END)
                self.list_b.selection_clear(0, tk.END)
                self.list_a.selection_set(i)
                self.list_b.selection_set(i)
                self.list_a.see(i)
                self.list_b.see(i)
                self._load_selected()
                return
        # If filtered out, reset filter and re-select
        self._reset_file_filters()
        for i, row in enumerate(self.file_list_data):
            if row[0] == filename:
                self.list_a.selection_clear(0, tk.END)
                self.list_b.selection_clear(0, tk.END)
                self.list_a.selection_set(i)
                self.list_b.selection_set(i)
                self.list_a.see(i)
                self.list_b.see(i)
                self._load_selected()
                return

    def _reset_file_filters(self):
        self.file_search_var.set('')
        self.status_filter_label.set(STATUS_FILTER_OPTIONS[0][0])
        self.sort_mode_label.set(SORT_MODE_OPTIONS[0][0])
        self._on_file_search()

    def _format_corpus_status_text(self, total_rows: int, shown_rows: int) -> str:
        diff_count = sum(1 for _, _, _, s in self._all_file_list_data if s == 'diff')
        error_count = sum(1 for _, _, _, s in self._all_file_list_data if s == 'error')
        notice_count = sum(1 for _, _, _, s in self._all_file_list_data if s == 'scan_notice')
        error_text = f'，读取失败 {error_count} 个' if error_count else ''
        notice_text = f'，扫描提示 {notice_count} 条' if notice_count else ''
        corpus_stats = self._list_corpus_stats
        dataset = self._list_dataset
        total_text = ''
        if corpus_stats is not None:
            cer = corpus_stats['cer']
            effective_text = (f'CER: {cer:.2f}% ({corpus_stats["errors"]}/{corpus_stats["ref_len"]})'
                              if cer is not None else 'CER: N/A（无有效参考字符）')
            total_text = ' ' + effective_text
            if dataset is not None:
                content = dataset.totals.get('content_cer')
                total_text += f'，内容CER(S+D): {content:.2f}%' if content is not None else '，内容CER(S+D): N/A'
                filter_text = '（已过滤语气词差异）' if dataset.options.filter_filler_diffs else ''
                total_text += f'，有效文件 {dataset.counts.get("included", 0)}/{dataset.counts.get("total_files", 0)}{filter_text}'
                coverage = dataset.counts.get('evaluation_coverage_pct')
                pairing = dataset.counts.get('pairing_coverage_pct')
                if coverage is not None:
                    total_text += f'，评测覆盖率 {coverage:.1f}%'
                if pairing is not None:
                    total_text += f'，配对覆盖率 {pairing:.1f}%'
                ref_coverage = dataset.counts.get('ref_char_coverage_pct')
                if ref_coverage is not None:
                    total_text += f'，Ref字符覆盖率 {ref_coverage:.1f}%'
                if coverage is not None and coverage < 95:
                    total_text += ' ⚠ 覆盖率不足95%，结果需谨慎解读'
                if not dataset.counts.get('complete', True):
                    total_text += ' ⚠ 评测不完整（含缺失/读取失败/扫描提示），不建议直接用于模型比较'
                if dataset.counts.get('empty_reference_hallucinations', 0):
                    total_text += f'，空参考误识别 {dataset.counts["empty_reference_hallucinations"]} 个'
        prefix = f'显示 {shown_rows}/{total_rows} 条' if shown_rows != total_rows else f'共 {total_rows} 条记录'
        return f'{prefix}，有差异 {diff_count} 个{error_text}{notice_text}。{total_text} 双击文件查看内容对比。'

    def _render_file_list(self, visible: list, restore_filename: str = None, auto_load: bool = False):
        """统一渲染左右文件列表，始终先清空再插入，避免重复行。"""
        self.file_list_data = visible
        self.list_a.delete(0, tk.END)
        self.list_b.delete(0, tk.END)
        status_map = {'diff': '◆', 'same': '○', 'only_a': '仅A', 'only_b': '仅B', 'error': '✕', 'scan_notice': '提示'}
        bg_map = {'diff': '#fff8e1', 'error': '#ffebee', 'only_a': '#f5f5f5', 'only_b': '#f5f5f5', 'scan_notice': '#e3f2fd'}
        for name, pa, pb, status in visible:
            cer_suffix = ''
            item = self._dataset_by_name.get(name)
            if item is not None and item.stats is not None and status == 'diff':
                cer = item.stats.get('cer')
                cer_suffix = f'  ({cer:.1f}%)' if cer is not None else f'  (Ins:{item.stats.get("insertions", 0)})'
            if status == 'scan_notice':
                left_str = f"{name}  {status_map[status]}"
                right_str = '-'
            else:
                left_str = f"{name}  {status_map[status]}{cer_suffix}" if pa else '-'
                right_str = f"{name}  {status_map[status]}{cer_suffix}" if pb else '-'
            self.list_a.insert(tk.END, left_str)
            self.list_b.insert(tk.END, right_str)
            idx = self.list_a.size() - 1
            bg = bg_map.get(status)
            if bg:
                self.list_a.itemconfig(idx, bg=bg)
                self.list_b.itemconfig(idx, bg=bg)

        self.status_label.config(
            text=self._format_corpus_status_text(len(self._all_file_list_data), len(visible)),
            foreground='',
        )
        if visible:
            select_idx = None
            if restore_filename:
                for i, row in enumerate(visible):
                    if row[0] == restore_filename:
                        select_idx = i
                        break
            if select_idx is None and auto_load:
                select_idx = 0
            if select_idx is not None:
                self.list_a.selection_set(select_idx)
                self.list_b.selection_set(select_idx)
                if auto_load:
                    self._load_selected()

    def _on_file_search(self, _event=None):
        """按文件名/状态筛选并排序双侧列表，不重新评测。"""
        if not self._all_file_list_data:
            return
        selected_name = None
        sel = self.list_a.curselection() or self.list_b.curselection()
        if sel and 0 <= sel[0] < len(self.file_list_data):
            selected_name = self.file_list_data[sel[0]][0]
        visible = filter_and_sort_file_rows(
            self._all_file_list_data,
            self._dataset_by_name,
            query=self.file_search_var.get(),
            status_filter=self._status_filter_code(),
            sort_mode=self._sort_mode_code(),
        )
        self._render_file_list(visible, restore_filename=selected_name, auto_load=False)
        # 筛选交互增强：唯一命中直接打开，避免详情区残留上一次查询的文件；
        # 原选中项被过滤掉且不是唯一命中时，清空详情区而不是保留陈旧内容。
        # 搜索框有文本、或状态筛选离开「全部」都会改变可见成员集合，均需处理；
        # 仅切换排序不改变成员，原选中仍在列表中，故不在此触发。
        if self.file_search_var.get() or self._status_filter_code() != 'all':
            if len(visible) == 1:
                self.list_a.selection_clear(0, tk.END)
                self.list_b.selection_clear(0, tk.END)
                self.list_a.selection_set(0)
                self.list_b.selection_set(0)
                self._load_selected()
            elif selected_name is not None and not any(row[0] == selected_name for row in visible):
                self._clear_content()

    def _apply_file_list(self, file_list_data: list, restore_filename: str = None, corpus_stats: dict = None, dataset=None):
        """应用加载完成的文件列表。"""
        self._all_file_list_data = list(file_list_data)
        self._list_corpus_stats = corpus_stats
        self._list_dataset = dataset
        visible = filter_and_sort_file_rows(
            self._all_file_list_data,
            self._dataset_by_name,
            query=self.file_search_var.get(),
            status_filter=self._status_filter_code(),
            sort_mode=self._sort_mode_code(),
        )
        self._render_file_list(visible, restore_filename=restore_filename, auto_load=True)

    def _clear_content(self):
        self._content_job_id += 1
        self.text_a.delete('1.0', tk.END)
        self.text_b.delete('1.0', tk.END)
        self.text_unified.delete('1.0', tk.END)
        self.file_hint_label.config(text='双击文件查看内容对比', foreground='gray')
        self.cer_label.config(text='')
        self._diff_positions = []
        self._last_content = None

    def _content_from_evaluation(self, evaluation, use_aligned, show_norm):
        """从目录评测快照生成展示数据；展示切换不得重新读取或重新对齐。"""
        raw_a, raw_b = evaluation.ref.raw, evaluation.hyp.raw
        norm_a, norm_b = evaluation.ref.text, evaluation.hyp.text
        ops = evaluation.effective_operations
        if use_aligned and show_norm:
            view_a, view_b, h_a, h_b = compute_aligned_diff(norm_a, norm_b, ops)
        else:
            view_a, view_b = norm_a, norm_b
            h_a, h_b = compute_diff_highlights(norm_a, norm_b, ops)
        return (raw_a, raw_b, view_a, view_b, h_a, h_b, norm_a, norm_b,
                evaluation.stats, evaluation.strict_stats, evaluation.raw_stats,
                evaluation.operations, evaluation.effective_operations)

    def _snapshot_item_is_current(self, item):
        if item is None or item.evaluation is None:
            return False
        for current_path, expected in ((item.pair.path_a, item.digest_a), (item.pair.path_b, item.digest_b)):
            if current_path is None or not expected:
                continue
            try:
                actual = sha256_file(current_path)
            except OSError:
                return False
            if actual != expected:
                return False
        return True

    def _load_selected(self):
        """加载当前选中的文件对比（优先使用目录评测快照）。"""
        sel = self.list_a.curselection() or self.list_b.curselection()
        idx = sel[0] if sel else -1
        if idx < 0 or idx >= len(self.file_list_data):
            self._clear_content()
            return
        name, pa, pb, status = self.file_list_data[idx]
        self._content_job_id += 1
        selection_job_id = self._content_job_id
        self.list_a.selection_clear(0, tk.END)
        self.list_b.selection_clear(0, tk.END)
        self.list_a.selection_set(idx)
        self.list_b.selection_set(idx)
        self.list_a.see(idx)
        self.list_b.see(idx)

        if status == 'scan_notice':
            self._clear_content()
            self.file_hint_label.config(text=name, foreground='#06c')
            return
        if not pa or not pb:
            self._clear_content()
            self.file_hint_label.config(text=f'{name}（仅存在于一侧，无法对比）', foreground='gray')
            return

        use_alg = self.use_aligned.get()
        show_norm = self.show_normalized.get()
        if self._dataset_snapshot is not None:
            if not self._dataset_config_matches():
                self._clear_content()
                self.status_label.config(text='评测配置已变更，请重新加载对比', foreground='#c60')
                return
            snapshot_item = self._dataset_by_name.get(name)
            if snapshot_item is not None and not self._snapshot_item_is_current(snapshot_item):
                self._clear_content()
                self.status_label.config(text='当前文件已在评测后发生变化，请重新加载对比', foreground='#c00')
                return
            evaluation = snapshot_item.evaluation if snapshot_item is not None else None
            if evaluation is not None:
                content = self._content_from_evaluation(evaluation, use_alg, show_norm)
                self._content_cache[('snapshot', name, use_alg, show_norm)] = content
                self._apply_content(content[0], content[1], content[2], content[3], content[4], content[5],
                                    name, content[6], content[7], content[8], content[9], content[10], content[11], content[12])
                return
            if self._dataset_by_name:
                self._clear_content()
                self.status_label.config(text='当前文件没有可用评测快照，请重新加载对比', foreground='#c60')
                return

        eval_opts = self._current_evaluation_options()

        def _file_version(path):
            try:
                st = path.stat()
                return (st.st_mtime_ns, st.st_size)
            except OSError:
                return None

        cache_key = (str(pa), str(pb), _file_version(pa), _file_version(pb), eval_opts, use_alg, show_norm)
        if cache_key in self._content_cache:
            c = self._content_cache[cache_key]
            self._apply_content(c[0], c[1], c[2], c[3], c[4], c[5], name, c[6], c[7], c[8], c[9], c[10], c[11], c[12])
            return

        job_id = self._content_job_id
        self._last_content = None
        self.file_hint_label.config(text=f'加载中: {name}...', foreground='')
        self.cer_label.config(text='')

        def worker():
            evaluation = core_evaluate(Pair(name, pa, pb, 'paired'), eval_opts)
            return self._content_from_evaluation(evaluation, use_alg, show_norm)

        def on_success(content):
            if job_id != self._content_job_id or selection_job_id != self._content_job_id:
                return
            self._content_cache[cache_key] = content
            self._apply_content(content[0], content[1], content[2], content[3], content[4], content[5],
                                name, content[6], content[7], content[8], content[9], content[10], content[11], content[12])

        def on_error(e):
            if job_id != self._content_job_id or selection_job_id != self._content_job_id:
                return
            self._apply_content_error(str(e), name)

        self._run_background(worker, on_success, on_error)

    def _apply_content(self, raw_a, raw_b, norm_a, norm_b, h_a, h_b, name, orig_norm_a=None, orig_norm_b=None, stats=None, strict_stats=None, raw_stats=None, operations=None, effective_operations=None):
        """应用加载完成的内容。"""
        orig_a = orig_norm_a if orig_norm_a is not None else norm_a
        orig_b = orig_norm_b if orig_norm_b is not None else norm_b
        self._last_content = (raw_a, raw_b, norm_a, norm_b, h_a, h_b, orig_a, orig_b, operations, effective_operations, stats, strict_stats, raw_stats)
        hint = name
        if not self.show_normalized.get():
            hint += '（原始文本模式，已按归一化位置映射高亮）'
        self.file_hint_label.config(text=hint, foreground='')
        if stats is None:
            stats = compute_cer_stats(orig_a, orig_b)
        self._diff_idx = -1
        cer_text = f"{stats['cer']:.2f}%" if stats['cer'] is not None else 'N/A（参考文本为空）'
        content_text = f"{stats['content_cer']:.2f}%" if stats.get('content_cer') is not None else 'N/A'
        self.cer_label.config(
            text=(
                f"CER{'（Filter后）' if self.filter_filler_export.get() else ''}: {cer_text} | 内容CER(S+D){'（Filter后）' if self.filter_filler_export.get() else ''}: {content_text} "
                f"(替换:{stats['substitutions']} 删除:{stats['deletions']} 插入:{stats['insertions']} "
                f"错误:{stats['errors']}/{stats['ref_len']})"
            )
        )
        self._refresh_content()

    def _apply_content_error(self, err_msg: str, name: str):
        msg = f'读取失败: {err_msg}'
        self.text_a.delete('1.0', tk.END)
        self.text_a.insert('1.0', msg)
        self.text_b.delete('1.0', tk.END)
        self.text_b.insert('1.0', msg)
        self.text_unified.delete('1.0', tk.END)
        self.text_unified.insert('1.0', msg)
        self.file_hint_label.config(text=f'{name}（读取失败）', foreground='#c00')
        self.cer_label.config(text='')

    def _on_ignore_filler_change(self):
        """语气词或评测配置切换：重新评测并保持当前选中文件。"""
        restore_name = None
        sel = self.list_a.curselection() or self.list_b.curselection()
        if sel and 0 <= sel[0] < len(self.file_list_data):
            restore_name = self.file_list_data[sel[0]][0]
        if not self.dir_a_var.get().strip() or not self.dir_b_var.get().strip():
            self._refresh_content()
            return
        self._start_load_compare(restore_filename=restore_name, silent_invalid=True)

    def _on_evaluation_config_change(self, _event=None):
        if self._dataset_snapshot is None:
            return
        self.status_label.config(text='评测配置已变更，正在重新评测，请等待完成...', foreground='#c60')
        self._on_ignore_filler_change()

    def _on_filter_filler_change(self):
        self._on_ignore_filler_change()

    def _on_display_option_change(self):
        self._content_cache.clear()
        if self.file_list_data and (self.list_a.curselection() or self.list_b.curselection()):
            self._load_selected()
        else:
            self._refresh_content()

    def _on_unified_diff_change(self):
        self._toggle_content_layout()
        if getattr(self, '_last_content', None):
            self._refresh_content()
        elif self.file_list_data and (self.list_a.curselection() or self.list_b.curselection()):
            self._load_selected()

    def _toggle_content_layout(self):
        if self.use_unified_diff.get():
            self.content_paned.pack_forget()
            self.unified_frame.pack(fill=tk.BOTH, expand=True)
        else:
            self.unified_frame.pack_forget()
            self.content_paned.pack(fill=tk.BOTH, expand=True)

    def _refresh_content(self):
        if not getattr(self, '_last_content', None):
            return
        parts = self._last_content
        raw_a, raw_b, norm_a, norm_b, h_a, h_b = parts[:6]
        orig_a = parts[6] if len(parts) > 6 else norm_a
        orig_b = parts[7] if len(parts) > 7 else norm_b
        effective_operations = parts[9] if len(parts) > 9 else None
        if self.use_unified_diff.get():
            self._render_unified_diff(orig_a, orig_b, effective_operations)
        else:
            if self.show_normalized.get():
                aligned_view = self.use_aligned.get() and len(norm_a) == len(norm_b)
                self._diff_positions = build_diff_jump_positions(h_a, h_b, aligned=aligned_view)
                apply_highlights_to_text_widget(self.text_a, norm_a, h_a)
                apply_highlights_to_text_widget(self.text_b, norm_b, h_b)
            else:
                mode = self._filler_mode(self.ignore_filler.get())
                fillers = self._resolved_fillers(mode)
                raw_h_a, raw_h_b = compute_diff_highlights(orig_a, orig_b, effective_operations)
                raw_h_a = map_normalized_highlights_to_raw(raw_a, orig_a, raw_h_a, filler_mode=mode, fillers=fillers)
                raw_h_b = map_normalized_highlights_to_raw(raw_b, orig_b, raw_h_b, filler_mode=mode, fillers=fillers)
                self._diff_positions = build_diff_jump_positions(raw_h_a, raw_h_b, aligned=False)
                apply_highlights_to_text_widget(self.text_a, raw_a, raw_h_a)
                apply_highlights_to_text_widget(self.text_b, raw_b, raw_h_b)

    def _render_unified_diff(self, norm_a: str, norm_b: str, operations=None):
        chunks = compute_unified_diff_chunks(norm_a, norm_b, chunk_size=45, ops=operations)
        self.text_unified.config(state=tk.NORMAL)
        self.text_unified.delete('1.0', tk.END)
        line_start = 0
        self._diff_positions = []
        for i, (text_a, text_b, h_a, h_b) in enumerate(chunks, 1):
            sep = f'------ 识别片段 {i:02d} ------\n'
            self.text_unified.insert(tk.END, sep)
            self.text_unified.tag_add('sep', f'1.0+{line_start}c', f'1.0+{line_start + len(sep)}c')
            line_start += len(sep)
            prefix_a = '【标准】: '
            prefix_b = '【识别】: '
            self.text_unified.insert(tk.END, prefix_a)
            self.text_unified.tag_add('prefix', f'1.0+{line_start}c', f'1.0+{line_start + len(prefix_a)}c')
            line_start += len(prefix_a)
            pos_a = line_start
            self.text_unified.insert(tk.END, text_a + '\n')
            chunk_diffs = []
            for start, end, tag in h_a:
                if start < end:
                    self.text_unified.tag_add(tag, f'1.0+{pos_a + start}c', f'1.0+{pos_a + end}c')
                    if tag != 'ignored':
                        chunk_diffs.append(pos_a + start)
            line_start += len(text_a) + 1
            self.text_unified.insert(tk.END, prefix_b)
            self.text_unified.tag_add('prefix', f'1.0+{line_start}c', f'1.0+{line_start + len(prefix_b)}c')
            line_start += len(prefix_b)
            pos_b = line_start
            self.text_unified.insert(tk.END, text_b + '\n\n')
            for start, end, tag in h_b:
                if start < end:
                    self.text_unified.tag_add(tag, f'1.0+{pos_b + start}c', f'1.0+{pos_b + end}c')
                    if tag != 'ignored':
                        chunk_diffs.append(pos_b + start)
            if chunk_diffs:
                jump = min(chunk_diffs)
                self._diff_positions.append((jump, jump))
            line_start += len(text_b) + 2

    def _sync_scroll_bind(self):
        scrolls = []
        for w in (self.text_a.master, self.text_b.master):
            for c in w.winfo_children():
                if isinstance(c, ttk.Scrollbar):
                    scrolls.append(c)
                    break
        scroll_ta, scroll_tb = scrolls[0], scrolls[1] if len(scrolls) > 1 else scrolls[0]

        def on_scroll(*args):
            self.text_a.yview(*args)
            self.text_b.yview(*args)

        scroll_ta.config(command=on_scroll)
        scroll_tb.config(command=on_scroll)

        def set_scroll(first, last):
            scroll_ta.set(first, last)
            scroll_tb.set(first, last)
            if getattr(self, '_scroll_syncing', False):
                return
            self._scroll_syncing = True
            try:
                self.text_a.yview_moveto(first)
                self.text_b.yview_moveto(first)
            finally:
                self._scroll_syncing = False

        self.text_a.config(yscrollcommand=set_scroll)
        self.text_b.config(yscrollcommand=set_scroll)

    def _prev_diff(self):
        if not self._diff_positions:
            return
        idx = getattr(self, '_diff_idx', 0) - 1
        if idx < 0:
            idx = len(self._diff_positions) - 1
        self._diff_idx = idx
        self._scroll_to_diff(idx)

    def _next_diff(self):
        if not self._diff_positions:
            return
        idx = getattr(self, '_diff_idx', -1) + 1
        if idx >= len(self._diff_positions):
            idx = 0
        self._diff_idx = idx
        self._scroll_to_diff(idx)

    def _scroll_to_diff(self, idx: int):
        pos_a, pos_b = self._diff_positions[idx]
        if self.use_unified_diff.get():
            self.text_unified.see(f'1.0+{pos_a}c')
        else:
            self.text_a.see(f'1.0+{pos_a}c')
            self.text_b.see(f'1.0+{pos_b}c')


def main():
    import sys
    if not HAS_TK:
        raise RuntimeError('当前 Python 环境未安装 tkinter，无法启动图形界面')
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
        err = traceback.format_exc()
        print('启动失败:', e)
        print(err)
        if HAS_TK:
            try:
                root = tk.Tk()
                root.withdraw()
                messagebox.showerror('启动失败', f'{e}\n\n{err}')
                root.destroy()
            except Exception:
                pass
