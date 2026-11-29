"""Aggregations used by ASR accuracy analysis and reports."""
from collections import Counter
from asr_core import Op


def _iter_included(dataset):
    for summary in dataset.summaries:
        if summary.included and summary.evaluation is not None:
            yield summary.evaluation


def confusion_pairs(dataset, limit=None):
    """Return frequent Ref->Hyp substitutions with representative contexts."""
    counts = Counter()
    examples = {}
    for result in _iter_included(dataset):
        for op in result.effective_operations:
            if op.tag != 'replace':
                continue
            for offset, (ref, hyp) in enumerate(zip(result.ref.text[op.a1:op.a2], result.hyp.text[op.b1:op.b2])):
                key = (ref, hyp)
                counts[key] += 1
                samples = examples.setdefault(key, [])
                if len(samples) < 3:
                    ra = result.ref.raw_span(op.a1 + offset, op.a1 + offset + 1)
                    rb = result.hyp.raw_span(op.b1 + offset, op.b1 + offset + 1)
                    rleft = result.ref.raw[max(0, ra[0]-20):ra[0]]
                    rseg = result.ref.raw[ra[0]:ra[1]]
                    rright = result.ref.raw[ra[1]:min(len(result.ref.raw), ra[1]+20)]
                    hleft = result.hyp.raw[max(0, rb[0]-20):rb[0]]
                    hseg = result.hyp.raw[rb[0]:rb[1]]
                    hright = result.hyp.raw[rb[1]:min(len(result.hyp.raw), rb[1]+20)]
                    samples.append(f"{result.pair.name}: Ref {rleft}[{rseg}]{rright} | Hyp {hleft}[{hseg}]{hright}")
    rows = [{'ref': a, 'hyp': b, 'count': n,
             'examples': '\n'.join(examples.get((a, b), []))}
            for (a, b), n in counts.most_common(limit)]
    return rows


def file_rankings(dataset, limit=None):
    """Rank included files by effective CER/errors without recomputing alignment."""
    rows = []
    for summary in dataset.summaries:
        if not summary.included or not summary.stats:
            continue
        stats = summary.stats
        evaluation = summary.evaluation
        rows.append({'filename': summary.pair.name, 'status': summary.pair.status,
                     'cer': stats['cer'], 'content_cer': stats.get('content_cer'), 'errors': stats['errors'],
                     'ref_len': stats['ref_len'],
                     'ref_len_raw': len(evaluation.ref.raw) if evaluation is not None else None,
                     'hyp_len': len(evaluation.hyp.text) if evaluation is not None else None,
                     'hyp_len_raw': len(evaluation.hyp.raw) if evaluation is not None else None,
                     'substitutions': stats['substitutions'], 'deletions': stats['deletions'],
                     'insertions': stats['insertions'],
                     'filtered': max(0, (summary.strict_stats or {}).get('errors', 0)-stats['errors'])})
    # None CER (例如空参考) 排在最后；不能用 `cer or inf`，否则 CER=0 会被当成无值。
    return sorted(rows, key=lambda x: (x['cer'] is not None,
                                       x['cer'] if x['cer'] is not None else -1,
                                       x['errors']), reverse=True)[:limit]


def error_type_totals(dataset):
    stats = dataset.totals
    return {'substitutions': stats['substitutions'], 'deletions': stats['deletions'],
            'insertions': stats['insertions'], 'errors': stats['errors'],
            'filtered': max(0, dataset.strict_totals['errors'] - stats['errors'])}
