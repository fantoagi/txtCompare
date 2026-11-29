"""Deterministic ASR evaluation engine. GUI and exports consume the same edit path."""
from dataclasses import dataclass, field, asdict
from datetime import datetime
from pathlib import Path
from collections import Counter
import codecs
import hashlib
import os
import re
import threading
import unicodedata

DEFAULT_FILLERS = tuple('啊呢吧哦嗯噢呃嘿喃嘛呀哎唉哈')
DEFAULT_TOKEN_FILLERS = DEFAULT_FILLERS + ('那个', '就是', '然后', '你知道')
SMALL_MATRIX_CELLS = 250_000
# directions 是每格 1 字节的 bytearray，该预算同时等于带状对齐的峰值内存（约 57MB）。
# 放宽到 6000 万可让十万字级近相似转写在 k<=256（约 5100 万格）内命中，避免无谓
# 回退 O(n^2) Hirschberg；真正强分歧（k 需趋近 max_k）超预算才回退，那时 O(n^2)
# 是数据固有的计算下界，且会在较小带宽档快速判定，不会白跑完整大矩阵。
MAX_BANDED_CELLS = 60_000_000


class Cancelled(Exception):
    pass


def checkpoint(cancel=None):
    if cancel is not None and cancel.is_set():
        raise Cancelled('操作已取消')


def parse_filler_words(raw_text, filler_mode='character'):
    """Parse user-provided filler list (separated by whitespace or commas)."""
    if raw_text is None:
        return DEFAULT_TOKEN_FILLERS if filler_mode == 'token' else DEFAULT_FILLERS
    if isinstance(raw_text, (list, tuple, set, frozenset)):
        items = [str(x).strip() for x in raw_text if str(x).strip()]
    else:
        items = [x.strip() for x in re.split(r'[\s,，、;；]+', str(raw_text).strip()) if x.strip()]
    if not items:
        return DEFAULT_TOKEN_FILLERS if filler_mode == 'token' else DEFAULT_FILLERS
    # Deduplicate while preserving order
    seen = set()
    ordered = []
    for item in items:
        if filler_mode == 'character' and len(item) > 1:
            for ch in item:
                if ch not in seen:
                    seen.add(ch)
                    ordered.append(ch)
        elif item not in seen:
            seen.add(item)
            ordered.append(item)
    return tuple(ordered)


@dataclass(frozen=True)
class Options:
    ignore_whitespace: bool = True
    ignore_punctuation: bool = True
    unicode_form: str = 'none'
    ignore_case: bool = False
    filler_mode: str = 'off'  # off / character (legacy) / token
    fillers: tuple = DEFAULT_FILLERS
    filter_filler_diffs: bool = False
    include_missing: bool = False
    raw_cer: bool = False
    encoding_a: str = 'auto'
    encoding_b: str = 'auto'

    def __post_init__(self):
        if self.unicode_form not in ('none', 'NFC', 'NFKC'):
            raise ValueError('Unicode 规则应为 none/NFC/NFKC')
        if self.filler_mode not in ('off', 'character', 'token'):
            raise ValueError('无效的 filler 模式')
        if self.filler_mode == 'character' and any(len(x) != 1 for x in self.fillers):
            raise ValueError('单字模式只接受单字；多字词典请使用独立词模式')
        for name in ('encoding_a', 'encoding_b'):
            value = getattr(self, name)
            if not isinstance(value, str) or not value.strip():
                raise ValueError(f'{name} 必须是有效编码名称或 auto')


@dataclass(frozen=True)
class Normalized:
    raw: str
    text: str
    spans: tuple

    def raw_span(self, start, end):
        if not 0 <= start <= end <= len(self.text):
            raise ValueError('归一化位置越界')
        if start == end:
            pos = self.spans[start][0] if start < len(self.spans) else len(self.raw)
            return pos, pos
        return self.spans[start][0], self.spans[end - 1][1]


def make_evaluation_options(*, filler_mode='off', filter_filler_diffs=False,
                            encoding_a='utf-8', encoding_b='utf-8', raw_cer=False,
                            include_missing=False, fillers=None):
    """统一产品评测口径；GUI、命令行和测试应复用此入口。"""
    if fillers is None:
        resolved_fillers = DEFAULT_TOKEN_FILLERS if filler_mode == 'token' else DEFAULT_FILLERS
    else:
        resolved_fillers = parse_filler_words(fillers, filler_mode=filler_mode)
    return Options(ignore_whitespace=True, ignore_punctuation=True,
                   unicode_form='NFKC', ignore_case=False,
                   filler_mode=filler_mode, fillers=resolved_fillers,
                   filter_filler_diffs=filter_filler_diffs,
                   include_missing=include_missing, raw_cer=raw_cer,
                   encoding_a=encoding_a, encoding_b=encoding_b)


def sha256_file(path, chunk_size=1024 * 1024):
    """分块计算文件摘要，避免详情/导出校验一次性读入大文件。"""
    digest = hashlib.sha256()
    with Path(path).open('rb') as stream:
        while True:
            chunk = stream.read(chunk_size)
            if not chunk:
                break
            digest.update(chunk)
    return digest.hexdigest()


def boundary(ch):
    return not ch or ch.isspace() or unicodedata.category(ch).startswith('P')


def normalize(text, options=None):
    """Normalize Unicode clusters once and retain exact original spans (no reverse find)."""
    options = options or Options()
    chars, spans = [], []
    i = 0
    while i < len(text):
        end = i + 1
        while end < len(text) and (unicodedata.combining(text[end]) or
                ('\u1100' <= text[i] <= '\u11ff' and '\u1100' <= text[end] <= '\u11ff')):
            end += 1
        piece = text[i:end]
        if options.unicode_form != 'none':
            piece = unicodedata.normalize(options.unicode_form, piece)
        if options.ignore_case:
            piece = piece.casefold()
        chars.extend(piece)
        spans.extend([(i, end)] * len(piece))
        i = end
    intermediate = ''.join(chars)
    ignored = set()
    if options.filler_mode == 'character':
        ignored.update(i for i, ch in enumerate(intermediate) if ch in options.fillers)
    elif options.filler_mode == 'token':
        words = sorted((w for w in options.fillers if w), key=lambda w: (-len(w), w))
        i = 0
        while i < len(intermediate):
            matched = False
            for word in words:
                end = i + len(word)
                if (intermediate.startswith(word, i) and
                    boundary(intermediate[i - 1] if i else '') and
                    boundary(intermediate[end] if end < len(intermediate) else '')):
                    ignored.update(range(i, end))
                    i = end
                    matched = True
                    break
            if not matched:
                i += 1
    kept_chars, kept_spans = [], []
    for i, ch in enumerate(intermediate):
        if i in ignored or ch == '\ufeff':
            continue
        if options.ignore_whitespace and ch.isspace():
            continue
        if options.ignore_punctuation and unicodedata.category(ch).startswith('P'):
            continue
        kept_chars.append(ch)
        kept_spans.append(spans[i])
    return Normalized(text, ''.join(kept_chars), tuple(kept_spans))


@dataclass(frozen=True)
class Decoded:
    text: str
    encoding: str
    digest: str


def _validate_text(text):
    if any((ord(c) < 32 and c not in '\t\r\n') or c == '\ufffd' for c in text):
        raise UnicodeError('含 NUL、非法控制字符或替换字符，可能是二进制文件/错误编码')
    return text


def read_text(path, encoding='auto'):
    data = Path(path).read_bytes()
    digest = hashlib.sha256(data).hexdigest()
    if encoding != 'auto':
        text = _validate_text(data.decode(encoding, errors='strict'))
        return Decoded(text.lstrip('\ufeff'), codecs.lookup(encoding).name, digest)
    for bom, name in ((codecs.BOM_UTF32_LE, 'utf-32'), (codecs.BOM_UTF32_BE, 'utf-32'),
                      (codecs.BOM_UTF8, 'utf-8-sig'), (codecs.BOM_UTF16_LE, 'utf-16'),
                      (codecs.BOM_UTF16_BE, 'utf-16')):
        if data.startswith(bom):
            return Decoded(_validate_text(data.decode(name)), name, digest)
    if not data:
        return Decoded('', 'utf-8', digest)
    # No-BOM UTF-16 is only inferred from a strong alternating-NUL pattern.
    if len(data) % 2 == 0 and b'\0' in data:
        pairs = len(data) // 2
        for name, lane in (('utf-16-le', data[1::2]), ('utf-16-be', data[::2])):
            if lane.count(0) / pairs >= 0.6:
                return Decoded(_validate_text(data.decode(name)), name, digest)
        raise UnicodeError('无 BOM 且含 NUL，请手动选择 UTF-16 LE/BE；不会将乱码计入 CER')
    try:
        utf8_text = _validate_text(data.decode('utf-8'))
    except UnicodeDecodeError:
        utf8_text = None
    # A BOM-less UTF-16 Chinese file can be valid UTF-8 bytes (e.g. 你好
    # encoded as UTF-16-LE). Prefer a safe manual-choice error over silently
    # scoring mojibake as ASR output.
    if utf8_text is not None and len(data) % 2 == 0:
        utf16_candidates = []
        for name in ('utf-16-le', 'utf-16-be'):
            try:
                candidate = _validate_text(data.decode(name, errors='strict'))
            except (UnicodeDecodeError, UnicodeError):
                continue
            cjk = sum('\u3400' <= ch <= '\u9fff' for ch in candidate)
            if cjk >= 1 and not any('\u3400' <= ch <= '\u9fff' for ch in utf8_text):
                utf16_candidates.append(name)
        if utf16_candidates:
            raise UnicodeError('文件可能是无 BOM 的 UTF-16（检测到中文候选：%s），请手动选择 UTF-16 LE/BE，避免将乱码计入 CER' % '/'.join(utf16_candidates))
    if utf8_text is not None:
        return Decoded(utf8_text, 'utf-8', digest)
    candidates = {}
    for name in ('gb18030', 'big5'):
        try:
            text = _validate_text(data.decode(name))
            candidates.setdefault(text, name)
        except UnicodeError:
            continue
    if len(candidates) == 1:
        text, name = next(iter(candidates.items()))
        return Decoded(text, name, digest)
    if len(candidates) > 1:
        raise UnicodeError('编码有歧义：GB18030 与 Big5 都能解码但内容不同。请在对应目录的编码选项中手动选择；不自动猜测')
    raise UnicodeError('无法严格解码：请手动选择编码，或将文件转成 UTF-8')


@dataclass(frozen=True)
class Op:
    tag: str
    a1: int
    a2: int
    b1: int
    b2: int


def merge_ops(ops):
    result = []
    for op in ops:
        if result and result[-1].tag == op.tag and result[-1].a2 == op.a1 and result[-1].b2 == op.b1:
            old = result[-1]
            result[-1] = Op(op.tag, old.a1, op.a2, old.b1, op.b2)
        else:
            result.append(op)
    return tuple(result)


def _score_row(a, b, base, cancel):
    gap = base + 1
    prev = [j * gap for j in range(len(b) + 1)]
    for i, ca in enumerate(a, 1):
        checkpoint(cancel)
        cur = [i * gap] + [0] * len(b)
        for j, cb in enumerate(b, 1):
            diag = prev[j - 1] + (0 if ca == cb else base)
            delete = prev[j] + gap
            insert = cur[j - 1] + gap
            cur[j] = min(diag, delete, insert)
        prev = cur
    return prev


def _small_align(a, b, ao, bo, base, cancel):
    n, m = len(a), len(b)
    gap = base + 1
    directions = bytearray(n * m)
    prev = [j * gap for j in range(m + 1)]
    for i, ca in enumerate(a, 1):
        checkpoint(cancel)
        cur = [i * gap] + [0] * m
        for j, cb in enumerate(b, 1):
            best = prev[j - 1] + (0 if ca == cb else base)
            action = 0  # equal or replacement wins ties, then deletion, then insertion
            if prev[j] + gap < best:
                best, action = prev[j] + gap, 1
            if cur[j - 1] + gap < best:
                best, action = cur[j - 1] + gap, 2
            cur[j] = best
            directions[(i - 1) * m + j - 1] = action
        prev = cur
    ops = []
    i, j = n, m
    while i or j:
        action = directions[(i - 1) * m + j - 1] if i and j else (1 if i else 2)
        if action == 0:
            ops.append(Op('equal' if a[i-1] == b[j-1] else 'replace', ao+i-1, ao+i, bo+j-1, bo+j))
            i -= 1; j -= 1
        elif action == 1:
            ops.append(Op('delete', ao+i-1, ao+i, bo+j, bo+j))
            i -= 1
        else:
            ops.append(Op('insert', ao+i, ao+i, bo+j-1, bo+j))
            j -= 1
    return list(reversed(ops))


def _banded_align(a, b, ao, bo, base, cancel):
    """Exact banded Levenshtein with doubling band width.

    Any path stepping outside |j - i| <= k performs at least k + 1 indels, so its
    cost is >= (k + 1) * gap. Whenever the best banded cost is strictly below
    (k + 1) * gap, the banded path is mathematically guaranteed globally optimal
    under both primary edit distance and secondary minimum-indel tie-breaking.
    Returns None if the texts diverge too much for the banded memory budget,
    signaling the caller to fall back to linear-space Hirschberg.
    """
    n, m = len(a), len(b)
    gap = base + 1
    diff = abs(n - m)
    k = max(32, diff * 2 + 16)
    max_k = min(n, m)
    while True:
        width = 2 * k + 1
        if k >= max_k or n * width > MAX_BANDED_CELLS:
            return None
        # 滚动数组只开 width 列：格 (i, j) 映射到列索引 p = j - i + k（范围 0..2k）。
        # 对角/删除/插入前驱分别落在 prev[p] / prev[p+1] / cur[p-1]，带外恒为 inf。
        directions = bytearray(n * width)
        inf = (n + m + 2) * gap
        prev = [inf] * width
        for j in range(min(m, k) + 1):
            prev[j + k] = j * gap
        for i in range(1, n + 1):
            checkpoint(cancel)
            ca = a[i - 1]
            j_min = max(1, i - k)
            j_max = min(m, i + k)
            cur = [inf] * width
            if i <= k:
                cur[k - i] = i * gap
            row_offset = (i - 1) * width
            for j in range(j_min, j_max + 1):
                p = j - i + k
                best = prev[p] + (0 if ca == b[j - 1] else base)
                action = 0
                if p + 1 < width:
                    del_cost = prev[p + 1] + gap
                    if del_cost < best:
                        best, action = del_cost, 1
                if p - 1 >= 0:
                    ins_cost = cur[p - 1] + gap
                    if ins_cost < best:
                        best, action = ins_cost, 2
                cur[p] = best
                directions[row_offset + p] = action
            prev = cur
        end = m - n + k
        if prev[end] < (k + 1) * gap:
            ops = []
            i, j = n, m
            while i or j:
                if i and j:
                    action = directions[(i - 1) * width + (j - i + k)]
                else:
                    action = 1 if i else 2
                if action == 0:
                    ops.append(Op('equal' if a[i - 1] == b[j - 1] else 'replace',
                                  ao + i - 1, ao + i, bo + j - 1, bo + j))
                    i -= 1
                    j -= 1
                elif action == 1:
                    ops.append(Op('delete', ao + i - 1, ao + i, bo + j, bo + j))
                    i -= 1
                else:
                    ops.append(Op('insert', ao + i, ao + i, bo + j - 1, bo + j))
                    j -= 1
            ops.reverse()
            return ops
        k *= 2


def _hirschberg(a, b, ao, bo, base, cancel):
    checkpoint(cancel)
    n, m = len(a), len(b)
    if not n:
        return [Op('insert', ao, ao, bo, bo+m)] if m else []
    if not m:
        return [Op('delete', ao, ao+n, bo, bo)]
    if a == b:
        return [Op('equal', ao, ao+n, bo, bo+m)]
    if n == 1 or m == 1 or n*m <= SMALL_MATRIX_CELLS:
        return _small_align(a, b, ao, bo, base, cancel)
    mid = n // 2
    forward = _score_row(a[:mid], b, base, cancel)
    backward = _score_row(a[mid:][::-1], b[::-1], base, cancel)
    cut = min(range(m + 1), key=lambda j: (forward[j] + backward[m-j], abs(j*n-mid*m), j))
    del forward, backward
    return (_hirschberg(a[:mid], b[:cut], ao, bo, base, cancel) +
            _hirschberg(a[mid:], b[cut:], ao+mid, bo+cut, base, cancel))


def align(ref, hyp, cancel=None):
    """Exact Levenshtein with a secondary minimum-indel objective; never approximate.

    Common edges are trimmed first. Medium/large near-identical ASR transcripts use
    exact doubling-band DP; strongly divergent long blocks fall back to linear-space
    Hirschberg.
    """
    checkpoint(cancel)
    n, m = len(ref), len(hyp)
    prefix = 0
    while prefix < min(n, m) and ref[prefix] == hyp[prefix]:
        prefix += 1
        if prefix % 4096 == 0: checkpoint(cancel)
    suffix = 0
    while suffix < min(n, m)-prefix and ref[n-1-suffix] == hyp[m-1-suffix]:
        suffix += 1
        if suffix % 4096 == 0: checkpoint(cancel)
    ops = [Op('equal', 0, prefix, 0, prefix)] if prefix else []
    a, b = ref[prefix:n-suffix], hyp[prefix:m-suffix]
    base = n + m + 1
    if a and b and len(a) * len(b) > 40_000:
        banded = _banded_align(a, b, prefix, prefix, base, cancel)
        if banded is not None:
            ops.extend(banded)
            if suffix:
                ops.append(Op('equal', n-suffix, n, m-suffix, m))
            return merge_ops(ops)
    if len(b) > len(a):
        transposed = _hirschberg(b, a, prefix, prefix, base, cancel)
        tags = {'equal':'equal', 'replace':'replace', 'insert':'delete', 'delete':'insert'}
        ops.extend(Op(tags[x.tag], x.b1, x.b2, x.a1, x.a2) for x in transposed)
    else:
        ops.extend(_hirschberg(a, b, prefix, prefix, base, cancel))
    if suffix:
        ops.append(Op('equal', n-suffix, n, m-suffix, m))
    return merge_ops(ops)


def statistics(ops, ref_len):
    counts = {'substitutions': 0, 'deletions': 0, 'insertions': 0}
    for op in ops:
        if op.tag == 'replace': counts['substitutions'] += op.a2-op.a1
        elif op.tag == 'delete': counts['deletions'] += op.a2-op.a1
        elif op.tag == 'insert': counts['insertions'] += op.b2-op.b1
    errors = sum(counts.values())
    content_errors = counts['substitutions'] + counts['deletions']
    return dict(counts, errors=errors, content_errors=content_errors, ref_len=ref_len,
                cer=errors/ref_len*100 if ref_len else None,
                content_cer=content_errors/ref_len*100 if ref_len else None)


def _token_filler_mask(doc, fillers):
    mask = set()
    for word in sorted((x for x in fillers if x), key=lambda x: -len(x)):
        for match in re.finditer(re.escape(word), doc.text):
            lo, hi = doc.raw_span(match.start(), match.end())
            if boundary(doc.raw[lo-1] if lo else '') and boundary(doc.raw[hi] if hi < len(doc.raw) else ''):
                mask.update(range(match.start(), match.end()))
    return mask


def filter_ops(ops, a, b, options):
    """Filter elementary edits, not merged rows; retain original reference denominator."""
    if not options.filter_filler_diffs:
        return tuple(ops)
    if options.filler_mode == 'token':
        ma, mb = _token_filler_mask(a, options.fillers), _token_filler_mask(b, options.fillers)
    else:
        ma = {i for i,c in enumerate(a.text) if c in options.fillers}
        mb = {i for i,c in enumerate(b.text) if c in options.fillers}
    result = []
    for op in ops:
        if op.tag == 'equal':
            result.append(op); continue
        length = max(op.a2-op.a1, op.b2-op.b1)
        for i in range(length):
            a1 = op.a1 + (i if op.a2 > op.a1 else 0)
            b1 = op.b1 + (i if op.b2 > op.b1 else 0)
            a2, b2 = a1 + (op.a2 > op.a1), b1 + (op.b2 > op.b1)
            af = a1 == a2 or a1 in ma
            bf = b1 == b2 or b1 in mb
            result.append(Op('ignored' if af and bf else op.tag, a1, a2, b1, b2))
    return merge_ops(result)


@dataclass
class Pair:
    name: str
    path_a: object
    path_b: object
    status: str
    detail: str = ''


def same_directory(a, b):
    return os.path.normcase(os.path.realpath(a)) == os.path.normcase(os.path.realpath(b))


def scan(root, cancel=None):
    root = Path(root)
    found, notices, visited = {}, [], set()
    stack = [root]
    while stack:
        checkpoint(cancel)
        folder = stack.pop()
        try:
            real = os.path.normcase(os.path.realpath(folder))
            if real in visited:
                notices.append(f'跳过重复/循环目录：{folder}'); continue
            visited.add(real)
            for entry in folder.iterdir():
                checkpoint(cancel)
                try:
                    if entry.is_dir():
                        if entry.is_symlink() or (hasattr(entry, 'is_junction') and entry.is_junction()):
                            notices.append(f'跳过链接目录：{entry}')
                        else: stack.append(entry)
                    elif entry.is_file() and entry.suffix.lower() == '.txt':
                        name = entry.relative_to(root).as_posix()
                        key = name.casefold() if os.name == 'nt' else name
                        if key in found:
                            raise ValueError(f'相对路径大小写冲突：{name}')
                        found[key] = (name, entry)
                except OSError as exc:
                    notices.append(f'{entry}：{exc}')
        except OSError as exc:
            notices.append(f'{folder}：{exc}')
    return found, notices


def scan_pairs(a, b, cancel=None):
    if not Path(a).is_dir() or not Path(b).is_dir():
        raise ValueError('请选择有效目录')
    if same_directory(a, b):
        raise ValueError('请选择两个不同的目录（路径解析后相同）')
    aa, na = scan(a, cancel); bb, nb = scan(b, cancel)
    pairs = []
    for key in sorted(set(aa) | set(bb)):
        left, right = aa.get(key), bb.get(key)
        name = (left or right)[0]
        pairs.append(Pair(name, left[1] if left else None, right[1] if right else None,
                          'paired' if left and right else 'only_a' if left else 'only_b'))
    pairs.extend(Pair('[扫描提示]', None, None, 'scan_notice', f'{side}：{msg}')
                 for side, notices in [('A', na), ('B', nb)] for msg in notices)
    return pairs


@dataclass
class Evaluation:
    pair: Pair
    ref: Normalized
    hyp: Normalized
    operations: tuple
    effective_operations: tuple
    stats: dict
    strict_stats: dict
    raw_stats: object
    encoding_a: str
    encoding_b: str
    digest_a: str
    digest_b: str
    status: str


def evaluate(pair, options=None, cancel=None):
    options = options or Options()
    checkpoint(cancel)
    da = read_text(pair.path_a, options.encoding_a) if pair.path_a else Decoded('', '(缺失)', '')
    db = read_text(pair.path_b, options.encoding_b) if pair.path_b else Decoded('', '(缺失)', '')
    a, b = normalize(da.text, options), normalize(db.text, options)
    ops = align(a.text, b.text, cancel)
    effective = filter_ops(ops, a, b, options)
    stats, strict = statistics(effective, len(a.text)), statistics(ops, len(a.text))
    raw_stats = None
    if options.raw_cer:
        raw_ops = ops if (a.text == da.text and b.text == db.text) else align(da.text, db.text, cancel)
        raw_stats = statistics(raw_ops, len(da.text))
    status = pair.status if pair.status in ('only_a', 'only_b') else ('diff' if stats['errors'] else 'same')
    return Evaluation(pair, a, b, ops, effective, stats, strict, raw_stats,
                      da.encoding, db.encoding, da.digest, db.digest, status)


@dataclass
class Summary:
    pair: Pair
    stats: object = None
    strict_stats: object = None
    raw_stats: object = None
    digest_a: str = ''
    digest_b: str = ''
    encoding_a: str = ''
    encoding_b: str = ''
    included: bool = False
    error: str = ''
    evaluation: object = field(default=None, repr=False)


@dataclass
class Dataset:
    options: Options
    summaries: list
    totals: dict
    strict_totals: dict
    raw_totals: object
    counts: dict
    created_at: str = field(default_factory=lambda: datetime.now().astimezone().isoformat(timespec='seconds'))
    ref_directory: str = ''
    hyp_directory: str = ''
    evaluator_version: str = 'snapshot-2'


def sum_stats(values):
    total = {k: 0 for k in ('substitutions', 'deletions', 'insertions', 'errors', 'content_errors', 'ref_len')}
    for stats in values:
        if stats:
            for k in total:
                if k == 'content_errors':
                    total[k] += stats.get(k, stats.get('substitutions', 0) + stats.get('deletions', 0))
                else:
                    total[k] += stats.get(k, 0)
    total['cer'] = total['errors']/total['ref_len']*100 if total['ref_len'] else None
    total['content_cer'] = total['content_errors']/total['ref_len']*100 if total['ref_len'] else None
    return total


def evaluate_dataset(a, b, options=None, cancel=None, progress=None):
    options = options or Options()
    created_at = datetime.now().astimezone().isoformat(timespec='seconds')
    if progress: progress(0, 0, '扫描文件')
    pairs = scan_pairs(a, b, cancel)
    summaries = []
    for index, pair in enumerate(pairs):
        checkpoint(cancel)
        if progress: progress(index, len(pairs), f'精确对齐：{pair.name}')
        if pair.status == 'scan_notice':
            summaries.append(Summary(pair)); continue
        try:
            result = evaluate(pair, options, cancel)
            evaluated_pair = Pair(pair.name, pair.path_a, pair.path_b, result.status, pair.detail)
            summaries.append(Summary(evaluated_pair, result.stats, result.strict_stats, result.raw_stats,
                                     result.digest_a, result.digest_b, result.encoding_a, result.encoding_b,
                                     pair.status == 'paired' or options.include_missing, evaluation=result))
        except Cancelled:
            raise
        except Exception as exc:
            summaries.append(Summary(Pair(pair.name, pair.path_a, pair.path_b, 'error'), error=str(exc)))
    included = [x for x in summaries if x.included]
    counts = dict(Counter(x.pair.status for x in summaries))
    counts['files_a'] = sum(x.pair.path_a is not None for x in summaries if x.pair.status != 'scan_notice')
    counts['files_b'] = sum(x.pair.path_b is not None for x in summaries if x.pair.status != 'scan_notice')
    counts['total_files'] = len([x for x in summaries if x.pair.status != 'scan_notice'])
    counts['included'] = len(included)
    counts['paired'] = sum(x.pair.path_a is not None and x.pair.path_b is not None for x in summaries)
    counts['evaluated_paired'] = sum(x.stats is not None and x.pair.path_a is not None and x.pair.path_b is not None for x in summaries)
    counts['ref_readable_files'] = sum(x.stats is not None and x.pair.path_a is not None for x in summaries)
    counts['ref_chars_readable'] = sum((x.stats or {}).get('ref_len', 0) for x in summaries if x.stats is not None and x.pair.path_a is not None)
    counts['ref_chars_evaluated'] = sum((x.stats or {}).get('ref_len', 0) for x in included)
    counts['ref_char_coverage_pct'] = (counts['ref_chars_evaluated'] / counts['ref_chars_readable'] * 100
                                       if counts['ref_chars_readable'] else None)
    counts['pairing_coverage_pct'] = (counts['paired'] / counts['total_files'] * 100
                                      if counts['total_files'] else None)
    counts['evaluation_coverage_pct'] = (counts['included'] / counts['total_files'] * 100
                                         if counts['total_files'] else None)
    counts['empty_reference'] = sum(x.stats is not None and x.stats['ref_len'] == 0 for x in included)
    counts['empty_reference_hallucinations'] = sum(x.stats is not None and x.stats['ref_len'] == 0 and x.stats['insertions'] > 0 for x in included)
    counts['empty_reference_insertions'] = sum(x.stats['insertions'] for x in included if x.stats is not None and x.stats['ref_len'] == 0)
    counts['excluded'] = sum(not x.included and x.pair.status != 'scan_notice' for x in summaries)
    counts['scan_notice'] = sum(x.pair.status == 'scan_notice' for x in summaries)
    counts['complete'] = not any(x.pair.status in ('only_a', 'only_b', 'error', 'scan_notice') for x in summaries)
    counts['incomplete_reasons'] = tuple(x.pair.status for x in summaries if x.pair.status in ('only_a', 'only_b', 'error', 'scan_notice'))
    if progress: progress(len(pairs), len(pairs), '完成')
    return Dataset(options, summaries, sum_stats(x.stats for x in included),
                   sum_stats(x.strict_stats for x in included),
                   sum_stats(x.raw_stats for x in included) if options.raw_cer else None, counts,
                   created_at, str(Path(a).resolve()), str(Path(b).resolve()))


def evaluate_summary(summary, options, cancel=None):
    # Snapshots retain the decoded text and edit path: viewing/exporting must not
    # observe subsequent filesystem changes or perform alignment again.
    checkpoint(cancel)
    if summary.evaluation is not None:
        return summary.evaluation
    # Compatibility for callers constructing a metadata-only Summary.
    result = evaluate(summary.pair, options, cancel)
    if (result.digest_a, result.digest_b) != (summary.digest_a, summary.digest_b):
        raise ValueError(f'文件在加载后发生变化：{summary.pair.name}；请重新加载，避免报告与 CER 使用不同数据')
    return result


def sentence_context(doc, start, end):
    """Context window spanning *all* touched phrases; insertion uses a zero-width marker."""
    lo, hi = doc.raw_span(start, end)
    raw = doc.raw
    separators = list(re.finditer(r'[。！？!?；;\r\n]+', raw))
    left = max((m.end() for m in separators if m.end() <= lo), default=0)
    right = min((m.start() for m in separators if m.start() >= hi), default=len(raw))
    # Bound each context to avoid copying entire long unpunctuated transcripts per error.
    left = max(left, lo - 80)
    right = min(right, hi + 80)
    before, segment, after = raw[left:lo], raw[lo:hi], raw[hi:right]
    return {
        'sentence': before + '[' + segment + ']' + after,
        'plain': before + segment + after,
        'highlight_start': len(before), 'highlight_end': len(before)+len(segment),
        'prev': raw[max(0, left-80):left], 'next': raw[right:right+80],
        'raw_start': lo, 'raw_end': hi,
    }


def export_rows(result, include_ignored=False):
    for op in result.effective_operations:
        if op.tag == 'equal' or (op.tag == 'ignored' and not include_ignored): continue
        ca = sentence_context(result.ref, op.a1, op.a2)
        cb = sentence_context(result.hyp, op.b1, op.b2)
        yield {'filename': result.pair.name, 'tag': op.tag,
               'error_type': {'replace':'替换 (Sub)', 'delete':'删除 (Del)', 'insert':'插入 (Ins)', 'ignored':'忽略 (Ignored)'}[op.tag],
               'ref_seg': result.ref.text[op.a1:op.a2], 'hyp_seg': result.hyp.text[op.b1:op.b2],
               'ref': ca, 'hyp': cb, 'op': op}
