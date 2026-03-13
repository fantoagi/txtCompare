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
    try:
        from openpyxl.cell.rich_text import CellRichText, TextBlock
        from openpyxl.cell.text import InlineFont
        HAS_RICH_TEXT = True
    except ImportError:
        HAS_RICH_TEXT = False
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False
    HAS_RICH_TEXT = False

# 中英文标点、空白字符（用于归一化时忽略）
PUNCT_AND_WHITESPACE = re.compile(
    r'[\s\u3000\u3001\u3002\u300a\u300b\u300c\u300d\u300e\u300f'
    r'\u3010\u3011\u2014\u2018\u2019\u201c\u201d\u2026'
    r'[\]\[\\\'".,;:!?()（）【】《》「」『』、。，；：！？—…\s]+'
)

# 语气词停用表（ASR 评测常忽略）
FILLER_WORDS = frozenset('啊呢吧哦嗯噢呃嘿喃嘛呀哎唉哈')


def normalize_for_compare(text: str, ignore_filler: bool = False) -> str:
    """归一化文本：换行直接拼接，标点替换为空格。ignore_filler 时移除语气词（按字符级）"""
    s = re.sub(r'[\r\n]+', '', text)
    s = PUNCT_AND_WHITESPACE.sub(' ', s)
    s = ' '.join(s.split())
    if ignore_filler:
        s = ''.join(c for c in s if c not in FILLER_WORDS)
        s = ' '.join(s.split())
    return s


def _trim_highlight_spaces(text: str, start: int, end: int) -> tuple:
    """去除高亮区间首尾的空格，避免将空格计入差异"""
    while start < end and text[start:start+1].isspace():
        start += 1
    while end > start and text[end-1:end].isspace():
        end -= 1
    return start, end


def _get_actual_diff_ranges(seg_a: str, seg_b: str) -> tuple:
    """
    对 replace 块做细粒度 diff，只返回实际不同的区间，避免高亮相同内容。
    返回: (ranges_a, ranges_b) 各自为 [(start, end), ...] 列表
    """
    if seg_a == seg_b:
        return [], []
    sm = difflib.SequenceMatcher(None, seg_a, seg_b)
    ranges_a, ranges_b = [], []
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == 'equal':
            continue
        if tag == 'replace':
            sa, ea = _trim_highlight_spaces(seg_a, i1, i2)
            sb, eb = _trim_highlight_spaces(seg_b, j1, j2)
            if sa < ea:
                ranges_a.append((sa, ea))
            if sb < eb:
                ranges_b.append((sb, eb))
        elif tag == 'delete':
            sa, ea = _trim_highlight_spaces(seg_a, i1, i2)
            if sa < ea:
                ranges_a.append((sa, ea))
        elif tag == 'insert':
            sb, eb = _trim_highlight_spaces(seg_b, j1, j2)
            if sb < eb:
                ranges_b.append((sb, eb))
    return ranges_a, ranges_b


def compute_diff_highlights(norm_a: str, norm_b: str):
    """基于归一化文本计算差异区间（字符级 diff），首尾空格不计入差异。replace 块仅高亮实际不同部分"""
    sm = difflib.SequenceMatcher(None, norm_a, norm_b)
    highlights_a, highlights_b = [], []
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == 'equal':
            continue
        if tag == 'replace':
            seg_a, seg_b = norm_a[i1:i2], norm_b[j1:j2]
            ranges_a, ranges_b = _get_actual_diff_ranges(seg_a, seg_b)
            for ra_start, ra_end in ranges_a:
                highlights_a.append((i1 + ra_start, i1 + ra_end, 'change'))
            for rb_start, rb_end in ranges_b:
                highlights_b.append((j1 + rb_start, j1 + rb_end, 'change'))
        elif tag == 'delete':
            sa, ea = _trim_highlight_spaces(norm_a, i1, i2)
            if sa < ea:
                highlights_a.append((sa, ea, 'remove'))
        elif tag == 'insert':
            sb, eb = _trim_highlight_spaces(norm_b, j1, j2)
            if sb < eb:
                highlights_b.append((sb, eb, 'add'))
    return highlights_a, highlights_b


def compute_aligned_diff(norm_a: str, norm_b: str):
    """
    空白对齐：构建等长对齐文本，删除/插入处在另一侧补空格，使相同内容保持同一水平线。
    返回: (aligned_a, aligned_b, highlights_a, highlights_b)
    """
    sm = difflib.SequenceMatcher(None, norm_a, norm_b)
    buf_a, buf_b = [], []
    highlights_a, highlights_b = [], []
    pos_a, pos_b = 0, 0
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == 'equal':
            seg = norm_a[i1:i2]
            buf_a.append(seg)
            buf_b.append(seg)
            pos_a += len(seg)
            pos_b += len(seg)
        elif tag == 'replace':
            seg_a = norm_a[i1:i2]
            seg_b = norm_b[j1:j2]
            ranges_a, ranges_b = _get_actual_diff_ranges(seg_a, seg_b)
            max_len = max(len(seg_a), len(seg_b))
            pad_a = seg_a + ' ' * (max_len - len(seg_a))
            pad_b = seg_b + ' ' * (max_len - len(seg_b))
            buf_a.append(pad_a)
            buf_b.append(pad_b)
            for ra_start, ra_end in ranges_a:
                highlights_a.append((pos_a + ra_start, pos_a + ra_end, 'change'))
            for rb_start, rb_end in ranges_b:
                highlights_b.append((pos_b + rb_start, pos_b + rb_end, 'change'))
            pos_a += max_len
            pos_b += max_len
        elif tag == 'delete':
            seg = norm_a[i1:i2]
            sa, ea = _trim_highlight_spaces(norm_a, i1, i2)
            buf_a.append(seg)
            buf_b.append(' ' * len(seg))
            if sa < ea:
                highlights_a.append((pos_a + (sa - i1), pos_a + (ea - i1), 'remove'))
            pos_a += len(seg)
            pos_b += len(seg)
        elif tag == 'insert':
            seg = norm_b[j1:j2]
            sb, eb = _trim_highlight_spaces(norm_b, j1, j2)
            buf_a.append(' ' * len(seg))
            buf_b.append(seg)
            if sb < eb:
                highlights_b.append((pos_b + (sb - j1), pos_b + (eb - j1), 'add'))
            pos_a += len(seg)
            pos_b += len(seg)
    aligned_a = ''.join(buf_a)
    aligned_b = ''.join(buf_b)
    return aligned_a, aligned_b, highlights_a, highlights_b


# 全角空格，用于 Unified Diff 垂直对齐
FULLWIDTH_SPACE = '\u3000'


def compute_unified_diff_chunks(norm_a: str, norm_b: str, chunk_size: int = 45) -> list:
    """
    四阶段处理：opcode → 智能切块（仅在 Equal 处断）→ 垂直补位 → 返回可渲染的片段对。
    每个 chunk: (text_a, text_b, highlights_a, highlights_b)
    highlights 为 (start, end, tag) 列表，tag 为 'remove'|'change'|'add'
    """
    sm = difflib.SequenceMatcher(None, norm_a, norm_b)
    opcodes = list(sm.get_opcodes())

    # 第一阶段：动作序列 (tag, seg_a, seg_b, i1, i2, j1, j2)
    blocks = []
    for tag, i1, i2, j1, j2 in opcodes:
        seg_a = norm_a[i1:i2] if i2 > i1 else ''
        seg_b = norm_b[j1:j2] if j2 > j1 else ''
        sa, ea = _trim_highlight_spaces(norm_a, i1, i2) if seg_a else (i1, i1)
        sb, eb = _trim_highlight_spaces(norm_b, j1, j2) if seg_b else (j1, j1)
        blocks.append((tag, seg_a, seg_b, i1, i2, j1, j2, sa, ea, sb, eb))

    # 第二阶段：智能切块（仅在 Equal 处断）
    chunk_blocks = []
    current = []
    current_len = 0
    for blk in blocks:
        tag, seg_a, seg_b = blk[0], blk[1], blk[2]
        blen = max(len(seg_a), len(seg_b)) if tag != 'equal' else len(seg_a)
        current.append(blk)
        current_len += blen

        if tag == 'equal' and current_len >= chunk_size:
            chunk_blocks.append(current)
            current = []
            current_len = 0
        elif current_len >= chunk_size * 2:
            chunk_blocks.append(current)
            current = []
            current_len = 0
    if current:
        chunk_blocks.append(current)

    # 第三阶段：垂直补位 + 构建高亮
    result = []
    for blocks_in_chunk in chunk_blocks:
        buf_a, buf_b = [], []
        h_a, h_b = [], []
        pos_a, pos_b = 0, 0
        for blk in blocks_in_chunk:
            tag, seg_a, seg_b, i1, i2, j1, j2, sa, ea, sb, eb = blk
            if tag == 'equal':
                buf_a.append(seg_a)
                buf_b.append(seg_b)
                pos_a += len(seg_a)
                pos_b += len(seg_b)
            elif tag == 'replace':
                ranges_a, ranges_b = _get_actual_diff_ranges(seg_a, seg_b)
                max_len = max(len(seg_a), len(seg_b))
                pad_a = seg_a + FULLWIDTH_SPACE * (max_len - len(seg_a))
                pad_b = seg_b + FULLWIDTH_SPACE * (max_len - len(seg_b))
                buf_a.append(pad_a)
                buf_b.append(pad_b)
                for ra_start, ra_end in ranges_a:
                    h_a.append((pos_a + ra_start, pos_a + ra_end, 'change'))
                for rb_start, rb_end in ranges_b:
                    h_b.append((pos_b + rb_start, pos_b + rb_end, 'change'))
                pos_a += max_len
                pos_b += max_len
            elif tag == 'delete':
                buf_a.append(seg_a)
                buf_b.append(FULLWIDTH_SPACE * len(seg_a))
                if sa < ea:
                    h_a.append((pos_a + (sa - i1), pos_a + (ea - i1), 'remove'))
                pos_a += len(seg_a)
                pos_b += len(seg_a)
            elif tag == 'insert':
                buf_a.append(FULLWIDTH_SPACE * len(seg_b))
                buf_b.append(seg_b)
                if sb < eb:
                    h_b.append((pos_b + (sb - j1), pos_b + (eb - j1), 'add'))
                pos_a += len(seg_b)
                pos_b += len(seg_b)
        text_a = ''.join(buf_a)
        text_b = ''.join(buf_b)
        result.append((text_a, text_b, h_a, h_b))
    return result


def apply_highlights_to_text_widget(widget: tk.Text, text: str, highlights: list):
    """在 Text 控件中插入文本并应用高亮"""
    widget.config(state=tk.NORMAL)
    widget.delete('1.0', tk.END)
    widget.insert('1.0', text)
    for start, end, tag in highlights:
        if start < end:
            widget.tag_add(tag, f'1.0+{start}c', f'1.0+{end}c')


def has_content_diff(path_a: Path, path_b: Path, ignore_filler: bool = False) -> bool:
    """判断两个文件内容是否有差异（归一化后比较）"""
    try:
        raw_a = path_a.read_text(encoding='utf-8', errors='replace')
        raw_b = path_b.read_text(encoding='utf-8', errors='replace')
        return normalize_for_compare(raw_a, ignore_filler) != normalize_for_compare(raw_b, ignore_filler)
    except Exception:
        return True


# 标点、空格分隔符（用于按短语提取上下文）
PHRASE_DELIM = re.compile(r'[\s，。！？,;:、；：\n]+')


def _split_phrases(text: str) -> list:
    """按标点或空格分割，得到短语列表"""
    parts = PHRASE_DELIM.split(text)
    return [p.strip() for p in parts if p.strip()]


def _build_phrase_positions(raw: str, norm: str, ignore_filler: bool = False) -> list:
    """
    构建短语在归一化文本中的位置映射。
    在 norm 中按顺序查找每个短语的归一化形式，得到 (start, end, phrase)。
    返回: [(norm_start, norm_end, phrase), ...]
    """
    phrases = _split_phrases(raw)
    result = []
    search_start = 0
    for p in phrases:
        norm_p = normalize_for_compare(p, ignore_filler)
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


def extract_diff_segments(raw_a: str, raw_b: str, norm_a: str, norm_b: str, ignore_filler: bool = False) -> list:
    """
    从归一化文本中提取差异片段，按差异位置提取对应短语作为上下文。
    返回: [(差异类型, 内容A, 内容B), ...]
    """
    pos_a = _build_phrase_positions(raw_a, norm_a, ignore_filler)
    pos_b = _build_phrase_positions(raw_b, norm_b, ignore_filler)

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


def _should_filter_filler_only(ref: str, hyp: str) -> bool:
    """若差异仅为语气词（Ref/Hyp 去掉语气词后无实质差异），返回 True 表示应过滤"""
    ref_clean = ''.join(c for c in ref if c not in FILLER_WORDS and not c.isspace())
    hyp_clean = ''.join(c for c in hyp if c not in FILLER_WORDS and not c.isspace())
    return ref_clean == hyp_clean


def _get_context_phrases(phrase_positions: list, norm_pos: int) -> tuple:
    """
    根据归一化位置获取前文、当前句、后文。
    返回: (prev_phrase, current_phrase, next_phrase)
    """
    prev_phrase = '(当前句开头)'
    current_phrase = ''
    next_phrase = '(当前句结尾)'
    idx = -1
    for i, (start, end, phrase) in enumerate(phrase_positions):
        if start <= norm_pos < end:
            idx = i
            current_phrase = phrase
            break
    if idx < 0 and phrase_positions:
        for i, (start, end, phrase) in enumerate(phrase_positions):
            if norm_pos < end:
                idx = i
                current_phrase = phrase
                break
    if idx >= 0:
        prev_phrase = phrase_positions[idx - 1][2] if idx > 0 else '(当前句开头)'
        next_phrase = phrase_positions[idx + 1][2] if idx + 1 < len(phrase_positions) else '(当前句结尾)'
    return prev_phrase, current_phrase, next_phrase


def extract_export_rows(
    filename: str,
    raw_a: str,
    raw_b: str,
    norm_a: str,
    norm_b: str,
    ignore_filler: bool = False,
    filter_filler_only: bool = True,
) -> list:
    """
    按 opcode 提取导出行，用于新表结构。
    返回: [{
        'filename': str,
        'error_type': '替换 (Sub)' | '插入 (Ins)' | '删除 (Del)',
        'error_pair': 'Ref -> Hyp',
        'prev_context': str,
        'error_sentence_marked': str,  # 纯文本，带 [] 标记
        'next_context': str,
        'ref_seg': str,   # 用于富文本
        'hyp_seg': str,
        'phrase_ref': str,
        'phrase_hyp': str,
    }, ...]
    """
    pos_a = _build_phrase_positions(raw_a, norm_a, ignore_filler)
    pos_b = _build_phrase_positions(raw_b, norm_b, ignore_filler)
    rows = []
    sm = difflib.SequenceMatcher(None, norm_a, norm_b)
    opcodes = list(sm.get_opcodes())

    for k, (tag, i1, i2, j1, j2) in enumerate(opcodes):
        if tag == 'equal':
            continue
        ref_seg = norm_a[i1:i2].strip() if i2 > i1 else ''
        hyp_seg = norm_b[j1:j2].strip() if j2 > j1 else ''
        if not ref_seg and not hyp_seg:
            continue
        # 勾选「过滤」→ 跳过仅语气词差异；不勾选→ 不过滤
        if filter_filler_only and _should_filter_filler_only(ref_seg, hyp_seg):
            continue

        mid_a = (i1 + i2) // 2 if i2 > i1 else i1
        mid_b = (j1 + j2) // 2 if j2 > j1 else j1
        prev_a, curr_a, next_a = _get_context_phrases(pos_a, mid_a)
        prev_b, curr_b, next_b = _get_context_phrases(pos_b, mid_b)
        prev_ctx = prev_a or prev_b or '(当前句开头)'
        next_ctx = next_a or next_b or '(当前句结尾)'
        phrase_ref = curr_a or ref_seg
        phrase_hyp = curr_b or hyp_seg

        if tag == 'replace':
            error_type = '替换 (Sub)'
            error_pair = f'{ref_seg} -> {hyp_seg}'
            err_sent = _build_marked_sentence(phrase_ref, phrase_hyp, ref_seg, hyp_seg, 'replace')
        elif tag == 'delete':
            error_type = '删除 (Del)'
            error_pair = f'{ref_seg} -> 空'
            err_sent = _build_marked_sentence(phrase_ref, phrase_hyp, ref_seg, '', 'delete')
        else:
            error_type = '插入 (Ins)'
            error_pair = f'空 -> {hyp_seg}'
            err_sent = _build_marked_sentence(phrase_ref, phrase_hyp, '', hyp_seg, 'insert')

        rows.append({
            'filename': filename,
            'error_type': error_type,
            'error_pair': error_pair,
            'prev_context': prev_ctx,
            'error_sentence_marked': err_sent,
            'next_context': next_ctx,
            'ref_seg': ref_seg,
            'hyp_seg': hyp_seg,
            'phrase_ref': phrase_ref,
            'phrase_hyp': phrase_hyp,
            'tag': tag,
        })
    return rows


def _build_marked_sentence(phrase_ref: str, phrase_hyp: str, ref_seg: str, hyp_seg: str, tag: str) -> str:
    """
    构建带 [] 标记的错误发生句。
    - replace: 在 Ref 句中用 [ref] 标出被替换部分
    - delete: 在 Ref 句中用 [ref] 标出被删部分
    - insert: 在 Hyp 句中用 [hyp] 标出新增部分
    """
    if tag == 'replace' or tag == 'delete':
        if ref_seg and ref_seg in phrase_ref:
            return phrase_ref.replace(ref_seg, f'[{ref_seg}]', 1)
        return f'[{ref_seg}]' + (phrase_ref or '')
    else:
        if hyp_seg and hyp_seg in phrase_hyp:
            return phrase_hyp.replace(hyp_seg, f'[{hyp_seg}]', 1)
        return (phrase_hyp or '') + f'[{hyp_seg}]'


def _build_rich_text_for_row(r: dict):
    """
    根据导出行构建 Excel 富文本：错误发生句中差异部分着色（红=删除/Ref，绿=新增/Hyp）。
    """
    if not HAS_OPENPYXL or not HAS_RICH_TEXT:
        return None
    red = InlineFont(color='00CC0000')
    green = InlineFont(color='00008000')
    default = InlineFont()
    tag = r.get('tag', '')
    phrase_ref = r.get('phrase_ref', '')
    phrase_hyp = r.get('phrase_hyp', '')
    ref_seg = r.get('ref_seg', '')
    hyp_seg = r.get('hyp_seg', '')
    if tag == 'replace':
        phrase = phrase_ref or phrase_hyp
        diff_seg = ref_seg
        is_deleted = True
    elif tag == 'delete':
        phrase = phrase_ref
        diff_seg = ref_seg
        is_deleted = True
    elif tag == 'insert':
        phrase = phrase_hyp
        diff_seg = hyp_seg
        is_deleted = False
    else:
        return None
    if not phrase:
        return None
    font_diff = red if is_deleted else green
    if not diff_seg or diff_seg not in phrase:
        return CellRichText(TextBlock(default, phrase))
    idx = phrase.find(diff_seg)
    parts = []
    if idx > 0:
        parts.append(TextBlock(default, phrase[:idx]))
    parts.append(TextBlock(font_diff, diff_seg))
    if idx + len(diff_seg) < len(phrase):
        parts.append(TextBlock(default, phrase[idx + len(diff_seg):]))
    return CellRichText(*parts)


def build_file_list(dir_a: Path, dir_b: Path, ignore_filler: bool = False) -> list:
    """
    构建全量文件列表，同名对齐。
    返回: [(name, path_a|None, path_b|None, status)]
    """
    files_a = {f.name: f for f in dir_a.glob('*.txt')}
    files_b = {f.name: f for f in dir_b.glob('*.txt')}
    all_names = sorted(set(files_a) | set(files_b))
    result = []
    for name in all_names:
        pa = files_a.get(name)
        pb = files_b.get(name)
        if pa and pb:
            status = 'diff' if has_content_diff(pa, pb, ignore_filler) else 'same'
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
        self.use_aligned = tk.BooleanVar(value=True)
        self.use_unified_diff = tk.BooleanVar(value=False)
        self.ignore_filler = tk.BooleanVar(value=False)
        self.filter_filler_export = tk.BooleanVar(value=False)  # 默认不勾选=不过滤；勾选=过滤仅语气词差异
        self.use_rich_text_export = tk.BooleanVar(value=True)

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
        ttk.Checkbutton(btn_bar, text='过滤语气词差异', variable=self.filter_filler_export).pack(side=tk.LEFT, padx=4)
        ttk.Checkbutton(btn_bar, text='富文本高亮', variable=self.use_rich_text_export).pack(side=tk.LEFT, padx=2)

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
        main_paned.add(content_frame, weight=2)  # 内容区权重更大，确保对比内容有足够显示空间

        content_frame.columnconfigure(0, weight=1)
        content_frame.rowconfigure(2, weight=1)

        content_toolbar = ttk.Frame(content_frame, padding=2)
        content_toolbar.grid(row=0, column=0, sticky='ew')
        content_toolbar.columnconfigure(1, weight=1)
        # 左侧：选项
        left_tb = ttk.Frame(content_toolbar)
        left_tb.grid(row=0, column=0, sticky='w')
        ttk.Checkbutton(left_tb, text='显示归一化内容（忽略换行/标点）', variable=self.show_normalized, command=self._refresh_content).pack(side=tk.LEFT)
        ttk.Checkbutton(left_tb, text='空白对齐', variable=self.use_aligned, command=self._on_display_option_change).pack(side=tk.LEFT, padx=(8, 0))
        ttk.Checkbutton(left_tb, text='上下交错 (Unified Diff)', variable=self.use_unified_diff, command=self._on_unified_diff_change).pack(side=tk.LEFT, padx=(8, 0))
        ttk.Checkbutton(left_tb, text='忽略语气词（啊呢吧哦嗯等）', variable=self.ignore_filler, command=self._on_ignore_filler_change).pack(side=tk.LEFT, padx=(8, 0))
        # 右侧：图例 + 按钮
        right_tb = ttk.Frame(content_toolbar)
        right_tb.grid(row=0, column=2, sticky='e')
        ttk.Label(right_tb, text='图例:', font=('', 8)).pack(side=tk.LEFT, padx=(0, 4))
        for lbl, bg in [('删除', '#ffcdd2'), ('新增', '#c8e6c9'), ('修改', '#fff9c4')]:
            f = ttk.Frame(right_tb)
            f.pack(side=tk.LEFT, padx=2)
            tk.Label(f, text='  ', bg=bg, width=2).pack(side=tk.LEFT)
            ttk.Label(f, text=lbl, font=('', 8)).pack(side=tk.LEFT)
        ttk.Button(right_tb, text='◀ 上一差异', width=10, command=self._prev_diff).pack(side=tk.LEFT, padx=2)
        ttk.Button(right_tb, text='下一差异 ▶', width=10, command=self._next_diff).pack(side=tk.LEFT, padx=2)
        self.root.bind('<F3>', lambda e: self._next_diff())

        # 第二行：对比文件 + CER（单独一行，完整显示）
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

        # 左：文件内容
        left_content = ttk.LabelFrame(self.content_paned, text='内容 A', padding=4)
        self.content_paned.add(left_content, weight=1)
        self.text_a = tk.Text(left_content, wrap=tk.WORD, font=('Consolas', 10), padx=8, pady=8,
                              bg='#fafafa', relief=tk.FLAT, highlightthickness=0, insertbackground='#333')
        scroll_ta = ttk.Scrollbar(left_content, command=self.text_a.yview)
        self.text_a.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scroll_ta.pack(side=tk.RIGHT, fill=tk.Y)
        self.text_a.config(yscrollcommand=scroll_ta.set)

        # 右：文件内容
        right_content = ttk.LabelFrame(self.content_paned, text='内容 B', padding=4)
        self.content_paned.add(right_content, weight=1)
        self.text_b = tk.Text(right_content, wrap=tk.WORD, font=('Consolas', 10), padx=8, pady=8,
                              bg='#fafafa', relief=tk.FLAT, highlightthickness=0, insertbackground='#333')
        scroll_tb = ttk.Scrollbar(right_content, command=self.text_b.yview)
        self.text_b.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scroll_tb.pack(side=tk.RIGHT, fill=tk.Y)
        self.text_b.config(yscrollcommand=scroll_tb.set)

        self.text_a.tag_configure('add', background='#c8e6c9')
        self.text_a.tag_configure('remove', background='#ffcdd2')
        self.text_a.tag_configure('change', background='#fff9c4')
        self.text_b.tag_configure('add', background='#c8e6c9')
        self.text_b.tag_configure('remove', background='#ffcdd2')
        self.text_b.tag_configure('change', background='#fff9c4')

        # Unified Diff 单文本框（上下交错）
        self.unified_frame = ttk.LabelFrame(self.content_container, text='内容对比', padding=4)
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

        self._sync_scroll_bind()

        self._diff_positions: list = []
        self._content_cache: dict = {}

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
        self._content_cache.clear()
        self._clear_content()
        self.status_label.config(text='加载中...', foreground='gray')
        self.root.update_idletasks()
        data = build_file_list(dir_a, dir_b, self.ignore_filler.get())
        self._apply_file_list(data)

    def _batch_export_diff(self):
        """批量对比选中目录下所有有差异的同名文件，按新表结构导出到 Excel"""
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
            ignore_f = self.ignore_filler.get()
            filter_filler = self.filter_filler_export.get()
            use_rich = self.use_rich_text_export.get()
            data = build_file_list(dir_a, dir_b, ignore_f)
            diff_pairs = [(n, pa, pb) for n, pa, pb, s in data if s == 'diff' and pa and pb]

            # 导出 diff 始终基于完整文本（ignore_filler=False），否则无法检测仅语气词差异
            all_rows = []
            for name, pa, pb in diff_pairs:
                try:
                    raw_a = pa.read_text(encoding='utf-8', errors='replace')
                    raw_b = pb.read_text(encoding='utf-8', errors='replace')
                    norm_a = normalize_for_compare(raw_a, False)
                    norm_b = normalize_for_compare(raw_b, False)
                    rows = extract_export_rows(
                        name, raw_a, raw_b, norm_a, norm_b,
                        ignore_filler=False,
                        filter_filler_only=filter_filler,
                    )
                    all_rows.extend(rows)
                except Exception as e:
                    all_rows.append({
                        'filename': name,
                        'error_type': '读取失败',
                        'error_pair': str(e),
                        'prev_context': '',
                        'error_sentence_marked': '',
                        'next_context': '',
                        'ref_seg': '',
                        'hyp_seg': '',
                        'phrase_ref': '',
                        'phrase_hyp': '',
                        'tag': 'equal',
                    })

            headers = ['文件名', '错误类型', '差异字词对 (Ref -> Hyp)', '前文语境', '错误发生句 (带标记)', '后文语境']
            wb = Workbook()
            ws = wb.active
            ws.title = '差异汇总'
            for c, h in enumerate(headers, 1):
                cell = ws.cell(row=1, column=c, value=h)
                cell.font = Font(bold=True)
                cell.alignment = Alignment(wrap_text=True)

            for row_num, r in enumerate(all_rows, start=2):
                ws.cell(row=row_num, column=1, value=r['filename'])
                ws.cell(row=row_num, column=2, value=r['error_type'])
                ws.cell(row=row_num, column=3, value=r['error_pair'])
                ws.cell(row=row_num, column=4, value=r['prev_context'])
                if use_rich and r['tag'] in ('replace', 'delete', 'insert'):
                    rt = _build_rich_text_for_row(r)
                    if rt is not None:
                        ws.cell(row=row_num, column=5).value = rt
                    else:
                        ws.cell(row=row_num, column=5, value=r['error_sentence_marked'])
                else:
                    ws.cell(row=row_num, column=5, value=r['error_sentence_marked'])
                ws.cell(row=row_num, column=6, value=r['next_context'])
                for c in range(1, 7):
                    ws.cell(row=row_num, column=c).alignment = Alignment(wrap_text=True, vertical='top')

            ws.column_dimensions['A'].width = 18
            ws.column_dimensions['B'].width = 14
            ws.column_dimensions['C'].width = 28
            ws.column_dimensions['D'].width = 25
            ws.column_dimensions['E'].width = 45
            ws.column_dimensions['F'].width = 25
            wb.save(path)
            self.status_label.config(text=f'已导出 {len(all_rows)} 条差异到 {path}', foreground='')
            messagebox.showinfo('完成', f'已导出 {len(all_rows)} 条差异到\n{path}')
        except Exception as e:
            self.status_label.config(text='导出失败', foreground='#c00')
            messagebox.showerror('错误', f'导出失败：{e}')

    def _apply_file_list(self, file_list_data: list, restore_filename: str = None):
        """应用加载完成的文件列表。restore_filename 为要恢复选中的文件名"""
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
            select_idx = 0
            if restore_filename:
                for i, (name, _, _, _) in enumerate(self.file_list_data):
                    if name == restore_filename:
                        select_idx = i
                        break
            self.list_a.selection_set(select_idx)
            self.list_b.selection_set(select_idx)
            self._load_selected()

    def _clear_content(self):
        self.text_a.delete('1.0', tk.END)
        self.text_b.delete('1.0', tk.END)
        self.text_unified.delete('1.0', tk.END)
        self.file_hint_label.config(text='双击文件查看内容对比', foreground='gray')
        self.cer_label.config(text='')
        self._diff_positions = []

    def _load_selected(self):
        """加载当前选中的文件对比（带缓存）"""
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
            self.file_hint_label.config(text=f'{name}（仅存在于一侧，无法对比）', foreground='gray')
            return

        ignore_f = self.ignore_filler.get()
        use_alg = self.use_aligned.get()
        cache_key = (str(pa), str(pb), ignore_f, use_alg)
        if cache_key in self._content_cache:
            c = self._content_cache[cache_key]
            self._apply_content(c[0], c[1], c[2], c[3], c[4], c[5], name, c[6] if len(c) > 6 else None, c[7] if len(c) > 7 else None)
            return

        self.file_hint_label.config(text=f'加载中: {name}...', foreground='')
        self.root.update_idletasks()
        try:
            raw_a = pa.read_text(encoding='utf-8', errors='replace')
            raw_b = pb.read_text(encoding='utf-8', errors='replace')
            norm_a = normalize_for_compare(raw_a, ignore_f)
            norm_b = normalize_for_compare(raw_b, ignore_f)
            if use_alg and self.show_normalized.get():
                aligned_a, aligned_b, h_a, h_b = compute_aligned_diff(norm_a, norm_b)
                self._content_cache[cache_key] = (raw_a, raw_b, aligned_a, aligned_b, h_a, h_b, norm_a, norm_b)
                self._apply_content(raw_a, raw_b, aligned_a, aligned_b, h_a, h_b, name, norm_a, norm_b)
            else:
                h_a, h_b = compute_diff_highlights(norm_a, norm_b)
                self._content_cache[cache_key] = (raw_a, raw_b, norm_a, norm_b, h_a, h_b, norm_a, norm_b)
                self._apply_content(raw_a, raw_b, norm_a, norm_b, h_a, h_b, name, norm_a, norm_b)
        except Exception as e:
            self._apply_content_error(str(e), name)

    def _apply_content(self, raw_a, raw_b, norm_a, norm_b, h_a, h_b, name, orig_norm_a=None, orig_norm_b=None):
        """应用加载完成的内容。norm_a/norm_b 为展示用（可能为对齐后），orig_norm 用于 CER 计算"""
        self._last_content = (raw_a, raw_b, norm_a, norm_b, h_a, h_b)
        self.file_hint_label.config(text=name, foreground='')
        orig_a = orig_norm_a if orig_norm_a is not None else norm_a
        orig_b = orig_norm_b if orig_norm_b is not None else norm_b
        self._diff_positions = [(h[0], h[0]) for h in h_a] + [(h[0], h[0]) for h in h_b]
        sm = difflib.SequenceMatcher(None, orig_a, orig_b)
        ins, dlt, rpl = 0, 0, 0
        for tag, i1, i2, j1, j2 in sm.get_opcodes():
            if tag == 'replace':
                sa, ea = _trim_highlight_spaces(orig_a, i1, i2)
                sb, eb = _trim_highlight_spaces(orig_b, j1, j2)
                rpl += max(ea - sa, eb - sb)
            elif tag == 'delete':
                sa, ea = _trim_highlight_spaces(orig_a, i1, i2)
                dlt += ea - sa
            elif tag == 'insert':
                sb, eb = _trim_highlight_spaces(orig_b, j1, j2)
                ins += eb - sb
        self._diff_idx = -1
        ref_len = max(len(orig_a.replace(' ', '')), 1)
        cer = (ins + dlt + rpl) / ref_len * 100
        self.cer_label.config(text=f'CER: {cer:.1f}% (漏字:{dlt} 多字:{ins} 错字:{rpl})')
        self._refresh_content()

    def _apply_content_error(self, err_msg: str, name: str):
        """加载失败"""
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
        """忽略语气词切换：重新加载文件列表，保持当前选中文件"""
        self._content_cache.clear()
        if not self.dir_a_var.get().strip() or not self.dir_b_var.get().strip():
            self._refresh_content()
            return
        # 保存当前选中文件名
        restore_name = None
        sel = self.list_a.curselection() or self.list_b.curselection()
        if sel and self.file_list_data:
            idx = sel[0]
            if 0 <= idx < len(self.file_list_data):
                restore_name = self.file_list_data[idx][0]
        # 重建文件列表并恢复选中
        dir_a = Path(self.dir_a_var.get().strip())
        dir_b = Path(self.dir_b_var.get().strip())
        if not dir_a.is_dir() or not dir_b.is_dir() or dir_a == dir_b:
            self._refresh_content()
            return
        self.list_a.delete(0, tk.END)
        self.list_b.delete(0, tk.END)
        self._clear_content()
        self.status_label.config(text='加载中...', foreground='gray')
        self.root.update_idletasks()
        data = build_file_list(dir_a, dir_b, self.ignore_filler.get())
        self._apply_file_list(data, restore_filename=restore_name)

    def _on_display_option_change(self):
        """空白对齐切换：清除缓存并重新加载当前文件"""
        self._content_cache.clear()
        if self.file_list_data and (self.list_a.curselection() or self.list_b.curselection()):
            self._load_selected()
        else:
            self._refresh_content()

    def _on_unified_diff_change(self):
        """上下交错切换：切换布局并刷新内容"""
        self._toggle_content_layout()
        if hasattr(self, '_last_content'):
            self._refresh_content()
        elif self.file_list_data and (self.list_a.curselection() or self.list_b.curselection()):
            self._load_selected()

    def _toggle_content_layout(self):
        """切换左右对照 / 上下交错布局"""
        if self.use_unified_diff.get():
            self.content_paned.pack_forget()
            self.unified_frame.pack(fill=tk.BOTH, expand=True)
        else:
            self.unified_frame.pack_forget()
            self.content_paned.pack(fill=tk.BOTH, expand=True)

    def _refresh_content(self):
        if not hasattr(self, '_last_content'):
            return
        raw_a, raw_b, norm_a, norm_b, h_a, h_b = self._last_content
        if self.use_unified_diff.get():
            self._render_unified_diff(norm_a, norm_b)
        else:
            if self.show_normalized.get():
                apply_highlights_to_text_widget(self.text_a, norm_a, h_a)
                apply_highlights_to_text_widget(self.text_b, norm_b, h_b)
            else:
                apply_highlights_to_text_widget(self.text_a, raw_a, [])
                apply_highlights_to_text_widget(self.text_b, raw_b, [])

    def _render_unified_diff(self, norm_a: str, norm_b: str):
        """第四阶段：将片段对渲染到单文本框"""
        chunks = compute_unified_diff_chunks(norm_a, norm_b, chunk_size=45)
        self.text_unified.config(state=tk.NORMAL)
        self.text_unified.delete('1.0', tk.END)
        line_start = 0
        self._diff_positions = []
        for i, (text_a, text_b, h_a, h_b) in enumerate(chunks, 1):
            sep = f'------ 识别片段 {i:02d} ------\n'
            self._diff_positions.append((line_start, line_start))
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
            for start, end, tag in h_a:
                if start < end:
                    self.text_unified.tag_add(tag, f'1.0+{pos_a + start}c', f'1.0+{pos_a + end}c')
            line_start += len(text_a) + 1
            self.text_unified.insert(tk.END, prefix_b)
            self.text_unified.tag_add('prefix', f'1.0+{line_start}c', f'1.0+{line_start + len(prefix_b)}c')
            line_start += len(prefix_b)
            pos_b = line_start
            self.text_unified.insert(tk.END, text_b + '\n\n')
            for start, end, tag in h_b:
                if start < end:
                    self.text_unified.tag_add(tag, f'1.0+{pos_b + start}c', f'1.0+{pos_b + end}c')
            line_start += len(text_b) + 2

    def _sync_scroll_bind(self):
        """绑定两侧文本框同步滚动"""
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
        """滚动到上一个差异"""
        if not self._diff_positions:
            return
        idx = getattr(self, '_diff_idx', 0) - 1
        if idx < 0:
            idx = len(self._diff_positions) - 1
        self._diff_idx = idx
        self._scroll_to_diff(idx)

    def _next_diff(self):
        """滚动到下一个差异"""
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
