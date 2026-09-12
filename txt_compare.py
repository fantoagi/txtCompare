#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
批量对比两个目录下同名 txt 文件的可视化工具
- 左右分块布局：目录及文件列表左右对照，选中文件后内容对比直接展示在下方
- 归一化文本后对比（忽略换行、标点），解决换行不一致导致无法直观看出差异
"""

import difflib
import hashlib
import os
import re
import threading
import unicodedata
import tkinter as tk
import tkinter.font as tkfont
from array import array
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from asr_core import (Options as CoreOptions, make_evaluation_options, sha256_file, align as core_align,
                     normalize as core_normalize, read_text as core_read_text, same_directory,
                     evaluate_dataset, Cancelled, filter_ops as core_filter_ops, statistics as core_statistics)
from asr_export import export_workbook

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

# 中英文标点、空白字符（用于归一化时忽略）——单一字符类
PUNCT_AND_WHITESPACE = re.compile(
    r'[\s\ufeff\u3000\u3001\u3002\u300a\u300b\u300c\u300d\u300e\u300f'
    r'\u3010\u3011\u2014\u2018\u2019\u201c\u201d\u2026'
    r'\[\]\\\'".,;:!?()'
    r'\uFF08\uFF09\u3010\u3011\u300A\u300B\u300C\u300D\u300E\u300F'
    r'\u3001\u3002\uFF0C\uFF1B\uFF1A\uFF01\uFF1F\u2014\u2026]+'
)

# 语气词停用表（ASR 评测常忽略）
FILLER_WORDS = frozenset('啊呢吧哦嗯噢呃嘿喃嘛呀哎唉哈')
# 只有独立出现的口语填充词才会被忽略，避免误删“吧台”“哈哈”等正常词语。
FILLER_PHRASES = ('那个', '就是', '然后', '你知道')
MAX_EXACT_DIFF_CELLS = 8_000_000
TXT_ENCODINGS = ('utf-8', 'gb18030', 'gbk', 'big5')
LARGE_DATASET_FILE_THRESHOLD = 5000
FULLWIDTH_SPACE = '\u3000'


def _is_filler_at(text: str, index: int) -> bool:
    """按当前产品定义，以单字 filler 表过滤。"""
    return text[index] in FILLER_WORDS


def normalize_for_compare(text: str, ignore_filler: bool = False) -> str:
    """统一归一化入口，保留旧 API。"""
    options = CoreOptions(filler_mode='character' if ignore_filler else 'off', unicode_form='NFKC')
    return core_normalize(text, options).text


def read_text_auto(path: Path, encoding: str = 'auto') -> str:
    """严格读取文本；编码歧义直接报错，不将乱码当成 ASR 内容。"""
    return core_read_text(path, encoding).text


def _cer_char_sequences(ref: str, hyp: str) -> tuple:
    """CER 计数字符序列：去掉归一化空格，按 Unicode 字符计。"""
    return ref.replace(' ', ''), hyp.replace(' ', '')


def _make_dp_array(length: int, max_value: int):
    return array('I' if max_value > 65535 else 'H', [0]) * length


def compute_cer_stats(ref: str, hyp: str) -> dict:
    """精确 Levenshtein CER；最短路径相同优先替换。"""
    ref_c, hyp_c = _cer_char_sequences(ref, hyp)
    ops = core_align(ref_c, hyp_c)
    stats = {'substitutions': 0, 'deletions': 0, 'insertions': 0}
    for op in ops:
        if op.tag == 'replace': stats['substitutions'] += op.a2 - op.a1
        elif op.tag == 'delete': stats['deletions'] += op.a2 - op.a1
        elif op.tag == 'insert': stats['insertions'] += op.b2 - op.b1
    stats['errors'] = sum(stats.values())
    stats['ref_len'] = len(ref_c)
    stats['cer'] = (stats['errors'] / len(ref_c) * 100 if ref_c else (0.0 if not stats['errors'] else None))
    return stats


def compute_corpus_cer(file_list: list, ignore_filler: bool = False, filter_filler_only: bool = False, encoding_a: str = 'auto', encoding_b: str = 'auto') -> dict:
    """汇总 corpus-level CER，沿用统一核心对齐口径。"""
    core = __import__('asr_core')
    vals = []
    skipped = 0
    for name, pa, pb, status in file_list:
        if not pa or not pb or status not in ('same', 'diff', 'error'):
            continue
        try:
            pair = __import__('asr_core').Pair(name, pa, pb, 'paired')
            opts = CoreOptions(filler_mode='character' if ignore_filler else 'off', filter_filler_diffs=filter_filler_only, unicode_form='NFKC', encoding_a=encoding_a, encoding_b=encoding_b)
            vals.append(__import__('asr_core').evaluate(pair, opts).stats)
        except Exception:
            skipped += 1
    result = core.sum_stats(vals)
    result.update(compared_files=len(vals), skipped_files=skipped)
    return result


def _norm_diff_only_filler(norm_a: str, norm_b: str) -> bool:
    """归一化文本差异是否仅由语气词引起。"""
    if norm_a == norm_b:
        return False
    return normalize_for_compare(norm_a, True) == normalize_for_compare(norm_b, True)


def _trim_highlight_spaces(text: str, start: int, end: int) -> tuple:
    """去除高亮区间首尾的空格，避免将空格计入差异"""
    while start < end and text[start:start+1].isspace():
        start += 1
    while end > start and text[end-1:end].isspace():
        end -= 1
    return start, end


def _get_actual_diff_ranges(seg_a: str, seg_b: str) -> tuple:
    """从统一精确编辑路径提取 replace 块中的实际不同区间。"""
    ra, rb = [], []
    for op in core_align(seg_a, seg_b):
        if op.tag == 'equal': continue
        if op.a1 < op.a2: ra.append((op.a1, op.a2))
        if op.b1 < op.b2: rb.append((op.b1, op.b2))
    return ra, rb


def map_normalized_highlights_to_raw(raw: str, normalized: str, highlights: list, ignore_filler: bool = False) -> list:
    """兼容 API：按归一化字符到原文字符的顺序映射高亮区间。"""
    doc = core_normalize(raw, CoreOptions(filler_mode='character' if ignore_filler else 'off', unicode_form='NFKC'))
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
        if op.tag in ('equal', 'ignored'): continue
        if op.tag == 'replace':
            ha.append((op.a1, op.a2, 'change')); hb.append((op.b1, op.b2, 'change'))
        elif op.tag == 'delete': ha.append((op.a1, op.a2, 'remove'))
        elif op.tag == 'insert': hb.append((op.b1, op.b2, 'add'))
    return ha, hb


def compute_aligned_diff(norm_a: str, norm_b: str, ops=None):
    """按统一编辑路径补全角空格，保证左右可视宽度一致。"""
    buf_a, buf_b, ha, hb = [], [], [], []; pa = pb = 0
    for op in (ops if ops is not None else core_align(norm_a, norm_b)):
        x, y = norm_a[op.a1:op.a2], norm_b[op.b1:op.b2]
        if op.tag == 'equal':
            buf_a.append(x); buf_b.append(y); pa += len(x); pb += len(y)
        elif op.tag == 'ignored':
            width = max(len(x), len(y)); buf_a.append(x + FULLWIDTH_SPACE*(width-len(x))); buf_b.append(y + FULLWIDTH_SPACE*(width-len(y)))
            if x: ha.append((pa, pa+len(x), 'ignored'))
            if y: hb.append((pb, pb+len(y), 'ignored'))
            pa += width; pb += width
        elif op.tag == 'replace':
            width = max(len(x), len(y)); buf_a.append(x + FULLWIDTH_SPACE*(width-len(x))); buf_b.append(y + FULLWIDTH_SPACE*(width-len(y)))
            if x: ha.append((pa, pa+len(x), 'change'))
            if y: hb.append((pb, pb+len(y), 'change'))
            pa += width; pb += width
        elif op.tag == 'delete':
            buf_a.append(x); buf_b.append(FULLWIDTH_SPACE*len(x)); ha.append((pa, pa+len(x), 'remove')); pa += len(x); pb += len(x)
        elif op.tag == 'insert':
            buf_a.append(FULLWIDTH_SPACE*len(y)); buf_b.append(y); hb.append((pb, pb+len(y), 'add')); pa += len(y); pb += len(y)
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
        # replace：按较短侧步进切片，保持对齐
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
    """
    四阶段处理：opcode → 智能切块（仅在 Equal 处断）→ 垂直补位 → 返回可渲染的片段对。
    每个 chunk: (text_a, text_b, highlights_a, highlights_b)
    highlights 为 (start, end, tag) 列表，tag 为 'remove'|'change'|'add'
    """
    opcodes = [(op.tag, op.a1, op.a2, op.b1, op.b2) for op in (ops if ops is not None else core_align(norm_a, norm_b))]

    # 第一阶段：动作序列 (tag, seg_a, seg_b, i1, i2, j1, j2)
    blocks = []
    for tag, i1, i2, j1, j2 in opcodes:
        seg_a = norm_a[i1:i2] if i2 > i1 else ''
        seg_b = norm_b[j1:j2] if j2 > j1 else ''
        sa, ea = _trim_highlight_spaces(norm_a, i1, i2) if seg_a else (i1, i1)
        sb, eb = _trim_highlight_spaces(norm_b, j1, j2) if seg_b else (j1, j1)
        blocks.append((tag, seg_a, seg_b, i1, i2, j1, j2, sa, ea, sb, eb))

    blocks = _split_oversized_blocks(blocks, chunk_size)

    # 第二阶段：智能切块（优先在 Equal 处断，否则按累计长度强制断）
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
            elif tag == 'ignored':
                width = max(len(seg_a), len(seg_b))
                buf_a.append(seg_a + FULLWIDTH_SPACE * (width - len(seg_a)))
                buf_b.append(seg_b + FULLWIDTH_SPACE * (width - len(seg_b)))
                if seg_a: h_a.append((pos_a, pos_a + len(seg_a), 'ignored'))
                if seg_b: h_b.append((pos_b, pos_b + len(seg_b), 'ignored'))
                pos_a += width
                pos_b += width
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


def get_pair_compare_status(
    path_a: Path,
    path_b: Path,
    ignore_filler: bool = False,
    filter_filler_only: bool = False,
    encoding_a: str = 'auto', encoding_b: str = 'auto',
) -> str:
    """
    判断同名文件对状态：same | diff | error。
    filter_filler_only 为 True 时，仅语气词差异视为 same（与导出过滤一致）。
    """
    try:
        raw_a = read_text_auto(path_a, encoding_a)
        raw_b = read_text_auto(path_b, encoding_b)
        norm_a = normalize_for_compare(raw_a, ignore_filler)
        norm_b = normalize_for_compare(raw_b, ignore_filler)
        if norm_a == norm_b:
            return 'same'
        if filter_filler_only and _norm_diff_only_filler(norm_a, norm_b):
            return 'same'
        return 'diff'
    except Exception:
        return 'error'


def has_content_diff(
    path_a: Path,
    path_b: Path,
    ignore_filler: bool = False,
    filter_filler_only: bool = False,
    encoding_a: str = 'auto', encoding_b: str = 'auto',
) -> bool:
    """判断两个文件内容是否有差异（归一化后比较）"""
    return get_pair_compare_status(path_a, path_b, ignore_filler, filter_filler_only, encoding_a, encoding_b) == 'diff'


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
        if idx < 0:
            idx = norm.find(norm_p, 0)
        if idx >= 0:
            result.append((idx, idx + len(norm_p), p))
            search_start = idx + len(norm_p)
        else:
            est = min(search_start, max(0, len(norm) - len(norm_p)))
            result.append((est, est + len(norm_p), p))
            search_start = est + len(norm_p)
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

    sm = difflib.SequenceMatcher(None, norm_a, norm_b, autojunk=False)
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
    ref_clean = normalize_for_compare(ref, True)
    hyp_clean = normalize_for_compare(hyp, True)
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


def iter_fine_grained_diffs(norm_a: str, norm_b: str):
    """按统一精确编辑路径迭代细粒度差异。"""
    for op in core_align(norm_a, norm_b):
        if op.tag == 'equal': continue
        ref = norm_a[op.a1:op.a2]
        hyp = norm_b[op.b1:op.b2]
        if ref or hyp:
            yield op.tag, ref, hyp, op.a1, op.a2, op.b1, op.b2


def _merge_adjacent_ops(ops):
    """合并连续同类型编辑操作，减少导出行碎片。"""
    current = None
    for op in ops:
        tag, i1, i2, j1, j2 = op
        if current is None:
            current = [tag, i1, i2, j1, j2]
            continue
        if (
            tag == current[0]
            and i1 == current[2]
            and j1 == current[4]
        ):
            current[2] = i2
            current[4] = j2
        else:
            yield tuple(current)
            current = [tag, i1, i2, j1, j2]
    if current is not None:
        yield tuple(current)


def _iter_sequence_matcher_diffs(norm_a: str, norm_b: str):
    """超长文本的低内存 diff 兜底。"""
    sm = difflib.SequenceMatcher(None, norm_a, norm_b, autojunk=False)
    for tag, i1, i2, j1, j2 in sm.get_opcodes():
        if tag == 'equal':
            continue
        ref = norm_a[i1:i2].strip() if i2 > i1 else ''
        hyp = norm_b[j1:j2].strip() if j2 > j1 else ''
        if ref or hyp:
            yield tag, ref, hyp, i1, i2, j1, j2


def uses_estimated_export_diff(norm_a: str, norm_b: str) -> bool:
    """导出细粒度差异是否会使用低内存兜底算法。"""
    return len(norm_a) * len(norm_b) > MAX_EXACT_DIFF_CELLS


def build_diff_jump_positions(highlights_a: list, highlights_b: list, aligned: bool = False) -> list:
    """合并左右差异高亮为跳转点 (pos_a, pos_b)。"""
    positions = []
    used_b = set()
    for sa, ea, tag in sorted(highlights_a, key=lambda x: x[0]):
        if tag == 'ignored' or sa >= ea:
            continue
        sb = sa
        if not aligned:
            best_i, best_d = None, 10 ** 9
            for i, (sb2, eb2, _) in enumerate(highlights_b):
                if i in used_b or sb2 >= eb2:
                    continue
                d = abs(sb2 - sa)
                if d < best_d:
                    best_d, best_i, sb = d, i, sb2
            if best_i is not None:
                used_b.add(best_i)
        positions.append((sa, sb))
    for i, (sb, eb, tag) in enumerate(sorted(highlights_b, key=lambda x: x[0])):
        if tag == 'ignored' or i in used_b or sb >= eb:
            continue
        positions.append((sb, sb) if aligned else (0, sb))
    return sorted(set(positions), key=lambda x: (x[0], x[1]))


def _map_norm_span_to_raw(phrase: str, norm_start: int, norm_end: int, ignore_filler: bool) -> tuple:
    """将 norm(phrase) 中的区间映射到 raw phrase 的字索引区间。"""
    norm_chars = []
    raw_indexes = []
    for raw_idx, ch in enumerate(phrase):
        norm_ch = normalize_for_compare(ch, ignore_filler)
        if not norm_ch:
            continue
        for c in norm_ch:
            norm_chars.append(c)
            raw_indexes.append(raw_idx)
    if not norm_chars:
        return 0, len(phrase)
    norm_start = max(0, min(norm_start, len(norm_chars)))
    norm_end = max(norm_start, min(norm_end, len(norm_chars)))
    if norm_start >= norm_end:
        raw_pos = raw_indexes[min(norm_start, len(raw_indexes) - 1)]
        return raw_pos, min(raw_pos + 1, len(phrase))
    raw_start = raw_indexes[norm_start]
    raw_end = raw_indexes[norm_end - 1] + 1
    return raw_start, min(raw_end, len(phrase))


def _locate_norm_span_in_phrase(
    phrase: str,
    norm_seg: str,
    norm_mid: int,
    ignore_filler: bool,
) -> tuple:
    """根据全局 norm 位置定位短语内的 norm 差异区间，避免重复片段总是命中第一个。"""
    norm_p = normalize_for_compare(phrase, ignore_filler)
    if not phrase or not norm_seg or not norm_p:
        return 0, len(norm_seg)
    candidates = []
    start = norm_p.find(norm_seg)
    while start >= 0:
        end = start + len(norm_seg)
        center = (start + end) // 2
        candidates.append((abs(center - norm_mid), start, end))
        start = norm_p.find(norm_seg, start + 1)
    if candidates:
        _, start, end = min(candidates)
        return start, end
    start = max(0, min(norm_mid - len(norm_seg) // 2, max(0, len(norm_p) - len(norm_seg))))
    return start, min(start + len(norm_seg), len(norm_p))


def _raw_seg_in_phrase(phrase: str, norm_seg: str, norm_mid: int, ignore_filler: bool) -> str:
    """在原文短语中定位 norm 差异段对应的 raw 子串。"""
    if not phrase or not norm_seg:
        return norm_seg
    ns, ne = _locate_norm_span_in_phrase(phrase, norm_seg, norm_mid, ignore_filler)
    rs, re = _map_norm_span_to_raw(phrase, ns, ne, ignore_filler)
    if rs < re:
        return phrase[rs:re]
    return norm_seg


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

    for tag, ref_seg, hyp_seg, i1, i2, j1, j2 in iter_fine_grained_diffs(norm_a, norm_b):
        if not ref_seg and not hyp_seg:
            continue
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

        mark_kw = dict(ignore_filler=ignore_filler, norm_mid_a=mid_a, norm_mid_b=mid_b)
        if tag == 'replace':
            error_type = '替换 (Sub)'
            error_pair = f'{ref_seg} -> {hyp_seg}'
            err_sent = _build_marked_sentence(phrase_ref, phrase_hyp, ref_seg, hyp_seg, 'replace', **mark_kw)
        elif tag == 'delete':
            error_type = '删除 (Del)'
            error_pair = f'{ref_seg} -> 空'
            err_sent = _build_marked_sentence(phrase_ref, phrase_hyp, ref_seg, '', 'delete', **mark_kw)
        else:
            error_type = '插入 (Ins)'
            error_pair = f'空 -> {hyp_seg}'
            err_sent = _build_marked_sentence(phrase_ref, phrase_hyp, '', hyp_seg, 'insert', **mark_kw)

        mark_ref = _raw_seg_in_phrase(phrase_ref, ref_seg, mid_a, ignore_filler) if ref_seg else ''
        mark_hyp = _raw_seg_in_phrase(phrase_hyp, hyp_seg, mid_b, ignore_filler) if hyp_seg else ''

        rows.append({
            'filename': filename,
            'error_type': error_type,
            'error_pair': error_pair,
            'prev_context': prev_ctx,
            'error_sentence_marked': err_sent,
            'next_context': next_ctx,
            'ref_seg': mark_ref or ref_seg,
            'hyp_seg': mark_hyp or hyp_seg,
            'phrase_ref': phrase_ref,
            'phrase_hyp': phrase_hyp,
            'tag': tag,
            'norm_mid_a': mid_a,
            'norm_mid_b': mid_b,
            'ignore_filler': ignore_filler,
        })
    return rows


def make_export_error_row(filename: str, error_pair: str) -> dict:
    """构建导出报告中的读取/处理失败行，避免错误文件被静默跳过。"""
    return make_export_notice_row(filename, '读取失败', error_pair, 'error')


def make_export_notice_row(filename: str, notice_type: str, detail: str, tag: str = 'notice') -> dict:
    """构建导出报告中的提示/异常行。"""
    return {
        'filename': filename,
        'error_type': notice_type,
        'error_pair': detail,
        'prev_context': '',
        'error_sentence_marked': '',
        'next_context': '',
        'ref_seg': '',
        'hyp_seg': '',
        'phrase_ref': '',
        'phrase_hyp': '',
        'tag': tag,
        'norm_mid_a': 0,
        'norm_mid_b': 0,
        'ignore_filler': False,
    }


def _build_marked_sentence(
    phrase_ref: str,
    phrase_hyp: str,
    ref_seg: str,
    hyp_seg: str,
    tag: str,
    ignore_filler: bool = False,
    norm_mid_a: int = 0,
    norm_mid_b: int = 0,
) -> str:
    """
    构建带 [] 标记的错误发生句（在原文短语上定位 norm 差异段）。
    """
    if tag == 'replace' or tag == 'delete':
        phrase = phrase_ref or phrase_hyp
        seg = ref_seg
        if not phrase or not seg:
            return f'[{seg}]' if seg else (phrase or '')
        ns, ne = _locate_norm_span_in_phrase(phrase, seg, norm_mid_a, ignore_filler)
        rs, re = _map_norm_span_to_raw(phrase, ns, ne, ignore_filler)
        raw_seg = phrase[rs:re] if rs < re else seg
        return phrase[:rs] + f'[{raw_seg}]' + phrase[re:]
    phrase = phrase_hyp or phrase_ref
    seg = hyp_seg
    if not phrase or not seg:
        return (phrase or '') + (f'[{seg}]' if seg else '')
    ns, ne = _locate_norm_span_in_phrase(phrase, seg, norm_mid_b, ignore_filler)
    rs, re = _map_norm_span_to_raw(phrase, ns, ne, ignore_filler)
    raw_seg = phrase[rs:re] if rs < re else seg
    return phrase[:rs] + f'[{raw_seg}]' + phrase[re:]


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
    if not diff_seg:
        return CellRichText(TextBlock(default, phrase))
    if tag == 'insert':
        norm_mid = r.get('norm_mid_b', 0)
    else:
        norm_mid = r.get('norm_mid_a', 0)
    ns, ne = _locate_norm_span_in_phrase(phrase, diff_seg, norm_mid, r.get('ignore_filler', False))
    idx, end = _map_norm_span_to_raw(phrase, ns, ne, r.get('ignore_filler', False))
    if idx >= end:
        return CellRichText(TextBlock(default, phrase))
    parts = []
    if idx > 0:
        parts.append(TextBlock(default, phrase[:idx]))
    parts.append(TextBlock(font_diff, phrase[idx:end]))
    if end < len(phrase):
        parts.append(TextBlock(default, phrase[end:]))
    return CellRichText(*parts)


def build_file_list(
    dir_a: Path,
    dir_b: Path,
    ignore_filler: bool = False,
    filter_filler_only: bool = False,
    encoding_a: str = 'auto', encoding_b: str = 'auto',
) -> list:
    """
    构建全量文件列表，按相对路径对齐。
    返回: [(name, path_a|None, path_b|None, status)]，status: same|diff|error|only_a|only_b|scan_notice
    """
    files_a, notices_a = _collect_txt_files(dir_a, 'A')
    files_b, notices_b = _collect_txt_files(dir_b, 'B')
    all_names = sorted(set(files_a) | set(files_b))
    result = []
    for name in all_names:
        pa = files_a.get(name)
        pb = files_b.get(name)
        if pa and pb:
            status = get_pair_compare_status(pa, pb, ignore_filler, filter_filler_only, encoding_a, encoding_b)
        elif pa:
            status = 'only_a'
        else:
            status = 'only_b'
        result.append((name, pa, pb, status))
    for notice in notices_a + notices_b:
        result.append((notice, None, None, 'scan_notice'))
    return result


def _collect_txt_files(root: Path, side_label: str = '') -> tuple:
    """按相对路径收集 txt 文件，支持递归子目录；权限问题返回提示。"""
    result = {}
    notices = []
    for f in _iter_txt_files(root, notices, side_label):
        if not f.is_file():
            continue
        key = _display_relative(f, root)
        result[key] = f
    return result, notices


def _display_relative(path: Path, root: Path) -> str:
    try:
        return path.relative_to(root).as_posix()
    except ValueError:
        return str(path)


def _iter_txt_files(root: Path, notices: list = None, side_label: str = '', visited=None):
    """递归遍历 txt；跳过链接目录并记录扫描异常，防止 junction 循环。"""
    if visited is None: visited = set()
    try:
        real = os.path.normcase(os.path.realpath(root))
        if real in visited:
            if notices is not None: notices.append(f'[扫描提示] 目录 {side_label} 跳过循环：{root}')
            return
        visited.add(real)
        entries = list(root.iterdir())
    except OSError as e:
        if notices is not None: notices.append(f'[扫描提示] 目录 {side_label} 无法访问：{root} ({e})')
        return
    for entry in entries:
        try:
            if entry.is_dir():
                if entry.is_symlink() or (hasattr(entry, 'is_junction') and entry.is_junction()):
                    if notices is not None: notices.append(f'[扫描提示] 目录 {side_label} 跳过链接目录：{entry}')
                else:
                    yield from _iter_txt_files(entry, notices, side_label, visited)
            elif entry.is_file() and entry.suffix.lower() == '.txt':
                yield entry
        except OSError as e:
            if notices is not None: notices.append(f'[扫描提示] 目录 {side_label} 跳过：{entry} ({e})')
            continue


# --- 主窗口：左右分块 + 内容对比内嵌 ---
class MainWindow:
    def __init__(self, root: tk.Tk):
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
        self._list_corpus_stats = None
        self._list_dataset = None
        self.show_normalized = tk.BooleanVar(value=True)
        self.use_aligned = tk.BooleanVar(value=True)
        self.use_unified_diff = tk.BooleanVar(value=False)
        self.ignore_filler = tk.BooleanVar(value=False)
        self.filter_filler_export = tk.BooleanVar(value=False)  # 默认不勾选=不过滤；勾选=过滤仅语气词差异
        self.filler_mode_var = tk.StringVar(value='character')
        self.use_rich_text_export = tk.BooleanVar(value=True)
        self._load_job_id = 0
        self._export_job_id = 0
        self._content_job_id = 0
        self._cancel_event = threading.Event()
        self._closing = False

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
        encoding_a_combo = ttk.Combobox(row_a, style='Modern.TCombobox', textvariable=self.encoding_a_var, values=('auto','utf-8','utf-16-le','utf-16-be','gb18030','gbk','big5'), state='readonly', width=10)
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
        encoding_b_combo = ttk.Combobox(row_b, style='Modern.TCombobox', textvariable=self.encoding_b_var, values=('auto','utf-8','utf-16-le','utf-16-be','gb18030','gbk','big5'), state='readonly', width=10)
        encoding_b_combo.grid(row=0, column=3)
        encoding_b_combo.bind('<<ComboboxSelected>>', self._on_evaluation_config_change)

        ttk.Separator(top_frame, orient=tk.HORIZONTAL).grid(row=1, column=0, columnspan=2, sticky='ew', pady=(14, 0))
        btn_bar = ttk.Frame(top_frame)
        btn_bar.grid(row=2, column=0, columnspan=2, pady=(12, 0), sticky='ew')
        self.load_button = ttk.Button(btn_bar, text='开始评测', command=self._load_compare, style='Primary.TButton')
        self.load_button.pack(side=tk.LEFT, padx=2)
        self.export_button = ttk.Button(btn_bar, text='导出评测报告', command=self._batch_export_diff, style='Accent.TButton')
        self.export_button.pack(side=tk.LEFT, padx=2)
        self.cancel_button = ttk.Button(btn_bar, text='取消任务', style='Secondary.TButton', command=self._cancel_current_task, state=tk.DISABLED)
        self.cancel_button.pack(side=tk.LEFT, padx=2)
        ttk.Label(btn_bar, text='语气词处理：').pack(side=tk.LEFT, padx=(6, 2))
        filler_combo = ttk.Combobox(btn_bar, style='Modern.TCombobox', textvariable=self.filler_mode_var, values=('character', 'token'), state='readonly', width=10)
        filler_combo.pack(side=tk.LEFT, padx=2)
        filler_combo.bind('<<ComboboxSelected>>', self._on_evaluation_config_change)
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
        search_entry = ttk.Entry(list_toolbar, textvariable=self.file_search_var, width=42)
        search_entry.pack(side=tk.LEFT, fill=tk.X, expand=False)
        search_entry.insert(0, '')
        search_entry.bind('<KeyRelease>', self._on_file_search)
        search_entry.bind('<Return>', self._on_file_search)
        ttk.Label(list_toolbar, text='输入文件名或相对路径，实时筛选', style='Hint.TLabel').pack(side=tk.LEFT, padx=(9, 0))
        ttk.Button(list_toolbar, text='清除', style='Secondary.TButton', command=lambda: self.file_search_var.set('')).pack(side=tk.RIGHT)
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
        main_paned.add(content_frame, weight=2)  # 内容区权重更大，确保对比内容有足够显示空间

        content_frame.columnconfigure(0, weight=1)
        content_frame.rowconfigure(2, weight=1)

        content_toolbar = ttk.Frame(content_frame, padding=2)
        content_toolbar.grid(row=0, column=0, sticky='ew')
        content_toolbar.columnconfigure(1, weight=1)
        # 左侧：选项
        left_tb = ttk.Frame(content_toolbar)
        left_tb.grid(row=0, column=0, sticky='w')
        ttk.Checkbutton(left_tb, text='显示归一化内容（忽略换行/标点）', variable=self.show_normalized, command=self._on_display_option_change).pack(side=tk.LEFT)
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
        ttk.Button(right_tb, text='上一差异', width=10, style='Secondary.TButton', command=self._prev_diff).pack(side=tk.LEFT, padx=(8, 3))
        ttk.Button(right_tb, text='下一差异', width=10, style='Secondary.TButton', command=self._next_diff).pack(side=tk.LEFT, padx=3)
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
        left_content = ttk.LabelFrame(self.content_paned, text='内容 A · 参考文本', padding=7, style='Card.TLabelframe')
        self.content_paned.add(left_content, weight=1)
        self.text_a = tk.Text(left_content, wrap=tk.WORD, font=('Consolas', 10), padx=8, pady=8,
                              bg='#fafafa', relief=tk.FLAT, highlightthickness=0, insertbackground='#333')
        scroll_ta = ttk.Scrollbar(left_content, command=self.text_a.yview)
        self.text_a.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        scroll_ta.pack(side=tk.RIGHT, fill=tk.Y)
        self.text_a.config(yscrollcommand=scroll_ta.set)

        # 右：文件内容
        right_content = ttk.LabelFrame(self.content_paned, text='内容 B · 识别结果', padding=7, style='Card.TLabelframe')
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
        self.text_a.tag_configure('ignored', background='#eeeeee', foreground='#777777')
        self.text_b.tag_configure('ignored', background='#eeeeee', foreground='#777777')
        self.text_unified.tag_configure('ignored', background='#eeeeee', foreground='#777777')

        self._sync_scroll_bind()

        self._diff_positions: list = []
        self._content_cache: dict = {}
        self._dataset_snapshot = None
        self._dataset_by_name = {}

        # 状态栏
        status_frame = ttk.Frame(self.root)
        status_frame.pack(fill=tk.X, padx=8, pady=4)
        status_frame.columnconfigure(0, weight=1)
        self.status_label = ttk.Label(status_frame, text='请选择两个目录后点击「加载对比」', foreground='gray')
        self.status_label.grid(row=0, column=0, sticky='w')

    def _filler_mode(self, enabled):
        return self.filler_mode_var.get() if enabled else 'off'

    def _set_busy(self, busy: bool):
        if self._closing:
            return
        state = tk.DISABLED if busy else tk.NORMAL
        self.load_button.config(state=state)
        self.export_button.config(state=state)
        self.cancel_button.config(state=(tk.NORMAL if busy else tk.DISABLED))

    def _run_background(self, worker, on_success, on_error=None):
        def task():
            try:
                result = worker()
            except Cancelled:
                self._call_in_ui(lambda: self._on_task_cancelled())
                return
            except Exception as e:
                self._call_in_ui(lambda exc=e: (on_error or self._show_background_error)(exc))
                return
            self._call_in_ui(lambda: on_success(result))

        threading.Thread(target=task, daemon=True).start()

    def _call_in_ui(self, callback):
        if self._closing:
            return
        try:
            def runner():
                if self._closing:
                    return
                try:
                    callback()
                except Exception as e:
                    self._show_background_error(e)

            self.root.after(0, runner)
        except tk.TclError:
            self._closing = True

    def _on_task_cancelled(self):
        if self._closing:
            return
        self._set_busy(False)
        self.status_label.config(text='已取消当前任务', foreground='#c60')

    def _show_background_error(self, e: Exception):
        self._set_busy(False)
        self.status_label.config(text='操作失败', foreground='#c00')
        messagebox.showerror('错误', str(e))

    def _cancel_current_task(self):
        self._cancel_event.set()
        self.status_label.config(text='正在取消当前任务...', foreground='#c60')
        self.cancel_button.config(state=tk.DISABLED)

    def _on_close(self):
        self._cancel_event.set()
        self._closing = True
        self._load_job_id += 1
        self._export_job_id += 1
        self._content_job_id += 1
        self.root.destroy()

    def _setup_styles(self):
        """配置 ttk 样式，提升视觉效果"""
        style = ttk.Style()
        style.theme_use('clam')
        families = tkfont.families()
        font_name = next((f for f in ('Microsoft YaHei UI', 'Microsoft YaHei', '微软雅黑') if f in families), 'TkDefaultFont')
        style.configure('TFrame', background='#f5f7fb')
        style.configure('Title.TLabel', background='#f5f7fb', foreground='#17324d', font=(font_name, 20, 'bold'))
        style.configure('Subtitle.TLabel', background='#f5f7fb', foreground='#718096', font=(font_name, 9))
        style.configure('Section.TLabel', background='#f5f7fb', foreground='#17324d', font=(font_name, 10, 'bold'))
        style.configure('Hint.TLabel', background='#f5f7fb', foreground='#94a3b8', font=(font_name, 9))
        style.configure('TLabel', background='#f5f7fb', foreground='#334155', font=(font_name, 9))
        style.configure('TButton', font=(font_name, 9), padding=(13, 7), relief='flat', borderwidth=0)
        style.map('TButton', background=[('active', '#e8eef8'), ('pressed', '#dbeafe')], foreground=[('disabled', '#9aa4b2')])
        style.configure('TLabelframe', background='#f5f7fb', bordercolor='#dbe4ef', relief='solid', padding=8)
        style.configure('Card.TLabelframe', background='#ffffff', bordercolor='#dbe4ef', relief='solid', padding=8)
        style.configure('Card.TFrame', background='#ffffff')
        style.configure('TLabelframe.Label', background='#f5f7fb', foreground='#1f3b5b', font=(font_name, 10, 'bold'))
        style.configure('Card.TLabelframe.Label', background='#ffffff', foreground='#1f3b5b', font=(font_name, 10, 'bold'))
        style.configure('Primary.TButton', font=(font_name, 9, 'bold'), padding=(17, 8), foreground='#ffffff', background='#2563eb')
        style.map('Primary.TButton', background=[('active', '#1d4ed8'), ('disabled', '#a7b5c7')])
        style.configure('Accent.TButton', font=(font_name, 9, 'bold'), padding=(17, 8), foreground='#ffffff', background='#0f766e')
        style.map('Accent.TButton', background=[('active', '#115e59'), ('disabled', '#a7b5c7')])
        style.configure('Secondary.TButton', font=(font_name, 9), padding=(11, 7), foreground='#334155', background='#e8eef6', borderwidth=0)
        style.map('Secondary.TButton', background=[('active', '#dbe7f5'), ('pressed', '#cbdaf0'), ('disabled', '#edf1f5')], foreground=[('disabled', '#a3adba')])
        style.configure('TScrollbar', gripcount=0, width=10, background='#cbd5e1', troughcolor='#f1f5f9', bordercolor='#f1f5f9', arrowcolor='#64748b')
        style.map('TScrollbar', background=[('active', '#94a3b8'), ('pressed', '#64748b')])
        style.configure('TCheckbutton', background='#f5f7fb', foreground='#475569', font=(font_name, 9), padding=(3, 3))
        style.map('TCheckbutton', foreground=[('active', '#17324d')])
        style.configure('TCombobox', padding=5, fieldbackground='#ffffff', background='#ffffff')
        style.configure('Modern.TCombobox', padding=(8, 5), fieldbackground='#ffffff', background='#ffffff', foreground='#334155', bordercolor='#cbd5e1', lightcolor='#cbd5e1', darkcolor='#cbd5e1', arrowcolor='#475569', borderwidth=1)
        style.map('Modern.TCombobox', fieldbackground=[('readonly', '#ffffff'), ('focus', '#ffffff')], foreground=[('readonly', '#334155'), ('disabled', '#94a3b8')], bordercolor=[('focus', '#2563eb'), ('active', '#94a3b8')], lightcolor=[('focus', '#2563eb')], darkcolor=[('focus', '#2563eb')])
        self.root.configure(bg='#f5f7fb')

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
        if same_directory(dir_a, dir_b):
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
        ignore_f = self.ignore_filler.get()
        filter_filler = self.filter_filler_export.get()
        encoding_a = self.encoding_a_var.get(); encoding_b = self.encoding_b_var.get()
        self._cancel_event = threading.Event()
        cancel_event = self._cancel_event
        self._set_busy(True)
        self.status_label.config(text='加载中...', foreground='gray')

        opts = make_evaluation_options(filler_mode=self._filler_mode(ignore_f),
                                filter_filler_diffs=filter_filler, encoding_a=encoding_a, encoding_b=encoding_b)

        def worker():
            return evaluate_dataset(dir_a, dir_b, opts, cancel=cancel_event)

        def on_success(dataset):
            if job_id != self._load_job_id:
                return
            self._set_busy(False)
            if dataset.counts.get('total_files', 0) >= 5000:
                self.status_label.config(text='数据集较大：已完成评测；详情和导出可能需要较长时间', foreground='#c60')
            self._dataset_snapshot = dataset
            self._dataset_by_name = {item.pair.name: item for item in dataset.summaries}
            data = [(item.pair.name, item.pair.path_a, item.pair.path_b, item.pair.status)
                    for item in dataset.summaries]
            self._apply_file_list(data, corpus_stats=dataset.totals, dataset=dataset)

        def on_error(e):
            if job_id != self._load_job_id:
                return
            self._set_busy(False)
            self.status_label.config(text='加载失败', foreground='#c00')
            messagebox.showerror('错误', f'加载失败：{e}')

        self._run_background(worker, on_success, on_error)

    def _batch_export_diff(self):
        """使用与界面相同的精确评测快照，流式写入并原子替换 Excel。"""
        if not HAS_OPENPYXL:
            messagebox.showerror('错误', '请先安装 openpyxl：python -m pip install openpyxl')
            return
        dir_a = Path(self.dir_a_var.get().strip()); dir_b = Path(self.dir_b_var.get().strip())
        if not dir_a.is_dir() or not dir_b.is_dir():
            messagebox.showerror('错误', '两个目录都必须有效'); return
        if same_directory(dir_a, dir_b):
            messagebox.showwarning('提示', '请选择两个不同的目录'); return
        path = filedialog.asksaveasfilename(title='保存差异汇总', defaultextension='.xlsx', filetypes=[('Excel 文件','*.xlsx'),('所有文件','*.*')])
        if not path: return
        self._export_job_id += 1; job_id = self._export_job_id
        ignore_f = self.ignore_filler.get(); filter_filler = self.filter_filler_export.get()
        encoding_a, encoding_b = self.encoding_a_var.get(), self.encoding_b_var.get()
        opts = make_evaluation_options(filler_mode=self._filler_mode(ignore_f), filter_filler_diffs=filter_filler, encoding_a=encoding_a, encoding_b=encoding_b)
        self._cancel_event = threading.Event(); cancel_event = self._cancel_event
        self._set_busy(True); self.status_label.config(text='导出中...', foreground='gray')
        rich_text = self.use_rich_text_export.get()
        snapshot = self._dataset_snapshot
        def worker():
            data = snapshot
            if data is None:
                data = evaluate_dataset(dir_a, dir_b, opts, cancel=cancel_event)
            else:
                if not self._dataset_config_matches():
                    raise ValueError('评测配置已变更，请等待重新评测完成后再导出')
                # A report must never silently describe an outdated snapshot.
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
            if job_id != self._export_job_id: return
            self._set_busy(False)
            self.status_label.config(text=f"已导出 {result['rows']} 条差异（显式截断 {result['truncated_cells']} 个单元格）到 {path}", foreground='')
            messagebox.showinfo('完成', f"已导出到\n{path}")
        def on_error(e):
            if job_id != self._export_job_id: return
            self._set_busy(False); self.status_label.config(text='导出失败', foreground='#c00'); messagebox.showerror('错误', f'导出失败：{e}')
        self._run_background(worker, on_success, on_error)

    def _on_file_search(self, _event=None):
        """按文件名/相对路径筛选双侧列表，不重新评测。"""
        if not self._all_file_list_data:
            return
        query = self.file_search_var.get().strip().casefold()
        visible = [row for row in self._all_file_list_data if not query or query in row[0].casefold()]
        selected_name = None
        sel = self.list_a.curselection() or self.list_b.curselection()
        if sel and 0 <= sel[0] < len(self.file_list_data):
            selected_name = self.file_list_data[sel[0]][0]
        self.file_list_data = visible
        self.list_a.delete(0, tk.END); self.list_b.delete(0, tk.END)
        status_map = {'diff': '◆', 'same': '○', 'only_a': '仅A', 'only_b': '仅B', 'error': '✕', 'scan_notice': '提示'}
        for name, pa, pb, status in visible:
            left_str = f"{name}  {status_map[status]}" if pa or status == 'scan_notice' else '-'
            right_str = f"{name}  {status_map[status]}" if pb else '-'
            self.list_a.insert(tk.END, left_str); self.list_b.insert(tk.END, right_str)
            idx = self.list_a.size() - 1
            bg = {'diff':'#fff8e1','error':'#ffebee','only_a':'#e3f2fd','only_b':'#f3e8ff','scan_notice':'#e3f2fd'}.get(status)
            if bg:
                self.list_a.itemconfig(idx, bg=bg); self.list_b.itemconfig(idx, bg=bg)
        if selected_name:
            for i, row in enumerate(visible):
                if row[0] == selected_name:
                    self.list_a.selection_set(i); self.list_b.selection_set(i); break
        total = len(self._all_file_list_data); shown = len(visible)
        if query:
            self.status_label.config(text=f'已筛选 {shown}/{total} 条记录：{query}。双击文件查看内容对比。')
        elif self._list_corpus_stats is not None:
            self._apply_file_list(self._all_file_list_data, selected_name, self._list_corpus_stats, self._list_dataset)

    def _apply_file_list(self, file_list_data: list, restore_filename: str = None, corpus_stats: dict = None, dataset=None):
        """应用加载完成的文件列表。restore_filename 为要恢复选中的文件名"""
        self._all_file_list_data = list(file_list_data)
        self._list_corpus_stats = corpus_stats
        self._list_dataset = dataset
        self.file_list_data = file_list_data
        status_map = {'diff': '◆', 'same': '○', 'only_a': '仅A', 'only_b': '仅B', 'error': '✕', 'scan_notice': '提示'}

        for name, pa, pb, status in self.file_list_data:
            if status == 'scan_notice':
                left_str = f"{name}  {status_map[status]}"
                right_str = '-'
            else:
                left_str = f"{name}  {status_map[status]}" if pa else '-'
                right_str = f"{name}  {status_map[status]}" if pb else '-'
            self.list_a.insert(tk.END, left_str)
            self.list_b.insert(tk.END, right_str)
            idx = self.list_a.size() - 1
            if status == 'diff':
                self.list_a.itemconfig(idx, bg='#fff8e1')
                self.list_b.itemconfig(idx, bg='#fff8e1')
            elif status == 'error':
                self.list_a.itemconfig(idx, bg='#ffebee')
                self.list_b.itemconfig(idx, bg='#ffebee')
            elif status == 'only_a':
                self.list_a.itemconfig(idx, bg='#f5f5f5')
            elif status == 'only_b':
                self.list_b.itemconfig(idx, bg='#f5f5f5')
            elif status == 'scan_notice':
                self.list_a.itemconfig(idx, bg='#e3f2fd')

        diff_count = sum(1 for _, _, _, s in self.file_list_data if s == 'diff')
        error_count = sum(1 for _, _, _, s in self.file_list_data if s == 'error')
        notice_count = sum(1 for _, _, _, s in self.file_list_data if s == 'scan_notice')
        error_text = f'，读取失败 {error_count} 个' if error_count else ''
        notice_text = f'，扫描提示 {notice_count} 条' if notice_count else ''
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
        self.status_label.config(
            text=f'共 {len(self.file_list_data)} 条记录，有差异 {diff_count} 个{error_text}{notice_text}。{total_text} 双击文件查看内容对比。',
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
        """加载当前选中的文件对比（优先使用目录评测快照）"""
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

        ignore_f = self.ignore_filler.get()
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
                self._content_cache[('snapshot', idx, use_alg, show_norm)] = content
                self._apply_content(content[0], content[1], content[2], content[3], content[4], content[5],
                                    name, content[6], content[7], content[8], content[9], content[10], content[11], content[12])
                return
            if self._dataset_by_name:
                self._clear_content()
                self.status_label.config(text='当前文件没有可用评测快照，请重新加载对比', foreground='#c60')
                return

        use_alg = self.use_aligned.get()
        show_norm = self.show_normalized.get()
        encoding_a, encoding_b = self.encoding_a_var.get(), self.encoding_b_var.get()
        filter_filler = self.filter_filler_export.get()
        def _file_version(path):
            try:
                st = path.stat()
                return (st.st_mtime_ns, st.st_size)
            except OSError:
                return None
        cache_key = (str(pa), str(pb), _file_version(pa), _file_version(pb),
                     ignore_f, filter_filler, use_alg, show_norm, encoding_a, encoding_b)
        if cache_key in self._content_cache:
            c = self._content_cache[cache_key]
            self._apply_content(c[0], c[1], c[2], c[3], c[4], c[5], name, c[6] if len(c) > 6 else None, c[7] if len(c) > 7 else None, c[8] if len(c) > 8 else None, c[9] if len(c) > 9 else None, c[10] if len(c) > 10 else None, c[11] if len(c) > 11 else None, c[12] if len(c) > 12 else None)
            return

        job_id = self._content_job_id
        self._last_content = None
        self.file_hint_label.config(text=f'加载中: {name}...', foreground='')
        self.cer_label.config(text='')

        def worker():
            raw_a = read_text_auto(pa, encoding_a)
            raw_b = read_text_auto(pb, encoding_b)
            norm_a = normalize_for_compare(raw_a, ignore_f)
            norm_b = normalize_for_compare(raw_b, ignore_f)
            eval_opts = make_evaluation_options(filler_mode=self._filler_mode(ignore_f),
                                         filter_filler_diffs=filter_filler, encoding_a=encoding_a, encoding_b=encoding_b,
                                         raw_cer=False)
            norm_obj_a = core_normalize(raw_a, eval_opts)
            norm_obj_b = core_normalize(raw_b, eval_opts)
            ops = core_align(norm_obj_a.text, norm_obj_b.text)
            effective_ops = core_filter_ops(ops, norm_obj_a, norm_obj_b, eval_opts)
            stats = core_statistics(effective_ops, len(norm_obj_a.text))
            strict_stats = core_statistics(ops, len(norm_obj_a.text))
            raw_ops = core_align(raw_a, raw_b)
            raw_stats = core_statistics(raw_ops, len(raw_a))
            if use_alg and show_norm:
                aligned_a, aligned_b, h_a, h_b = compute_aligned_diff(norm_a, norm_b, effective_ops)
                return raw_a, raw_b, aligned_a, aligned_b, h_a, h_b, norm_a, norm_b, stats, strict_stats, raw_stats, ops, effective_ops
            h_a, h_b = compute_diff_highlights(norm_a, norm_b, effective_ops)
            return raw_a, raw_b, norm_a, norm_b, h_a, h_b, norm_a, norm_b, stats, strict_stats, raw_stats, ops, effective_ops

        def on_success(content):
            if job_id != self._content_job_id or selection_job_id != self._content_job_id:
                return
            self._content_cache[cache_key] = content
            self._apply_content(content[0], content[1], content[2], content[3], content[4], content[5], name, content[6], content[7], content[8], content[9], content[10], content[11], content[12])

        def on_error(e):
            if job_id != self._content_job_id or selection_job_id != self._content_job_id:
                return
            self._apply_content_error(str(e), name)

        self._run_background(worker, on_success, on_error)

    def _apply_content(self, raw_a, raw_b, norm_a, norm_b, h_a, h_b, name, orig_norm_a=None, orig_norm_b=None, stats=None, strict_stats=None, raw_stats=None, operations=None, effective_operations=None):
        """应用加载完成的内容。norm_a/norm_b 为展示用（可能为对齐后），orig_norm 用于 CER/Unified 切块"""
        orig_a = orig_norm_a if orig_norm_a is not None else norm_a
        orig_b = orig_norm_b if orig_norm_b is not None else norm_b
        self._last_content = (raw_a, raw_b, norm_a, norm_b, h_a, h_b, orig_a, orig_b, operations, effective_operations, stats, strict_stats, raw_stats)
        hint = name
        if not self.show_normalized.get():
            hint += '（原始文本无高亮，请勾选归一化显示）'
        self.file_hint_label.config(text=hint, foreground='')
        aligned_view = (
            self.use_aligned.get()
            and self.show_normalized.get()
            and len(norm_a) == len(norm_b)
        )
        if stats is None:
            stats = compute_cer_stats(orig_a, orig_b)
        if strict_stats is None:
            strict_stats = stats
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
        self._dataset_snapshot = None
        self._dataset_by_name = {}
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
        if not dir_a.is_dir() or not dir_b.is_dir() or same_directory(dir_a, dir_b):
            self._refresh_content()
            return
        self.list_a.delete(0, tk.END)
        self.list_b.delete(0, tk.END)
        self._clear_content()
        self._load_job_id += 1
        job_id = self._load_job_id
        ignore_f = self.ignore_filler.get()
        filter_filler = self.filter_filler_export.get()
        encoding_a = self.encoding_a_var.get(); encoding_b = self.encoding_b_var.get()
        self._cancel_event = threading.Event()
        cancel_event = self._cancel_event
        self._set_busy(True)
        self.status_label.config(text='加载中...', foreground='gray')

        opts = make_evaluation_options(filler_mode=self._filler_mode(ignore_f),
                                filter_filler_diffs=filter_filler, encoding_a=encoding_a, encoding_b=encoding_b)

        def worker():
            return evaluate_dataset(dir_a, dir_b, opts, cancel=cancel_event)

        def on_success(dataset):
            if job_id != self._load_job_id:
                return
            self._set_busy(False)
            if dataset.counts.get('total_files', 0) >= 5000:
                self.status_label.config(text='数据集较大：已完成评测；详情和导出可能需要较长时间', foreground='#c60')
            self._dataset_snapshot = dataset
            self._dataset_by_name = {item.pair.name: item for item in dataset.summaries}
            data = [(item.pair.name, item.pair.path_a, item.pair.path_b, item.pair.status)
                    for item in dataset.summaries]
            self._apply_file_list(data, restore_filename=restore_name, corpus_stats=dataset.totals, dataset=dataset)

        def on_error(e):
            if job_id != self._load_job_id:
                return
            self._set_busy(False)
            self.status_label.config(text='加载失败', foreground='#c00')
            messagebox.showerror('错误', f'加载失败：{e}')

        self._run_background(worker, on_success, on_error)

    def _current_evaluation_options(self):
        return make_evaluation_options(filler_mode=self._filler_mode(self.ignore_filler.get()),
                                        filter_filler_diffs=self.filter_filler_export.get(),
                                        encoding_a=self.encoding_a_var.get(), encoding_b=self.encoding_b_var.get())

    def _dataset_config_matches(self):
        return self._dataset_snapshot is not None and self._dataset_snapshot.options == self._current_evaluation_options()

    def _on_evaluation_config_change(self, _event=None):
        if self._dataset_snapshot is None:
            return
        self.status_label.config(text='评测配置已变更，正在重新评测，请等待完成...', foreground='#c60')
        self._on_ignore_filler_change()

    def _on_filter_filler_change(self):
        """过滤语气词差异：与导出/列表一致，重建文件列表"""
        self._on_ignore_filler_change()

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
        if getattr(self, '_last_content', None):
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
                raw_h_a, raw_h_b = compute_diff_highlights(orig_a, orig_b, effective_operations)
                raw_h_a = map_normalized_highlights_to_raw(raw_a, orig_a, raw_h_a, self.ignore_filler.get())
                raw_h_b = map_normalized_highlights_to_raw(raw_b, orig_b, raw_h_b, self.ignore_filler.get())
                self._diff_positions = build_diff_jump_positions(raw_h_a, raw_h_b, aligned=False)
                apply_highlights_to_text_widget(self.text_a, raw_a, raw_h_a)
                apply_highlights_to_text_widget(self.text_b, raw_b, raw_h_b)

    def _render_unified_diff(self, norm_a: str, norm_b: str, operations=None):
        """第四阶段：将片段对渲染到单文本框"""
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
                    if tag != 'ignored': chunk_diffs.append(pos_a + start)
            line_start += len(text_a) + 1
            self.text_unified.insert(tk.END, prefix_b)
            self.text_unified.tag_add('prefix', f'1.0+{line_start}c', f'1.0+{line_start + len(prefix_b)}c')
            line_start += len(prefix_b)
            pos_b = line_start
            self.text_unified.insert(tk.END, text_b + '\n\n')
            for start, end, tag in h_b:
                if start < end:
                    self.text_unified.tag_add(tag, f'1.0+{pos_b + start}c', f'1.0+{pos_b + end}c')
                    if tag != 'ignored': chunk_diffs.append(pos_b + start)
            if chunk_diffs:
                jump = min(chunk_diffs)
                self._diff_positions.append((jump, jump))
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
        err = traceback.format_exc()
        print('启动失败:', e)
        print(err)
        try:
            root = tk.Tk()
            root.withdraw()
            messagebox.showerror('启动失败', f'{e}\n\n{err}')
            root.destroy()
        except Exception:
            pass
