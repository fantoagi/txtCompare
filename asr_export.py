"""Streaming, atomic XLSX reports with a reproducible dataset summary."""
from dataclasses import asdict
from datetime import datetime
from pathlib import Path
import os
import tempfile

from asr_core import Cancelled, checkpoint, evaluate_summary, export_rows
from asr_analysis import confusion_pairs, file_rankings

TAG_COLORS = {
    'replace': ('B45F06', 'B45F06'),
    'delete': ('C00000', None),
    'insert': (None, '008000'),
    'ignored': ('777777', '777777'),
}


def export_workbook(dataset, path, rich=True, cancel=None, progress=None):
    from openpyxl import Workbook
    from openpyxl.cell import WriteOnlyCell
    from openpyxl.styles import Font, Alignment, PatternFill
    from openpyxl.utils import get_column_letter
    try:
        from openpyxl.cell.rich_text import CellRichText, TextBlock
        from openpyxl.cell.text import InlineFont
    except ImportError:
        CellRichText = None
    path = Path(path)
    wb = Workbook(write_only=True)
    written, truncated = 0, 0
    fd, temp = tempfile.mkstemp(prefix='.txtcompare-', suffix='.xlsx', dir=path.parent)
    os.close(fd)

    def _excel_value(value):
        # openpyxl only accepts scalar cell values (or CellRichText); serialize metadata containers.
        if CellRichText is not None and isinstance(value, CellRichText):
            return value
        if isinstance(value, (list, tuple, set)):
            return ', '.join(str(x) for x in value)
        if isinstance(value, dict):
            return '; '.join(f'{k}={v}' for k, v in value.items())
        return value

    def append(ws, values, header=False):
        nonlocal truncated
        cells = []
        for value in values:
            value = _excel_value(value)
            if value is None:
                value = 'N/A'
            if isinstance(value, str) and len(value) > 32000:
                value = value[:32000] + '…[超过 Excel 单元格上限，完整内容请查原文件]'
                truncated += 1
            cell = WriteOnlyCell(ws, value=value)
            # File names / transcript text must never be interpreted as formulas.
            if isinstance(value, str):
                cell.data_type = 's'
            cell.alignment = Alignment(wrap_text=True, vertical='top')
            if header:
                cell.font = Font(bold=True, color='FFFFFF')
                cell.fill = PatternFill('solid', fgColor='294B69')
            cells.append(cell)
        ws.append(cells)

    def sheet(name, headers, widths=None):
        ws = wb.create_sheet(name)
        ws.freeze_panes = 'A2'
        for i, width in enumerate(widths or [], 1):
            ws.column_dimensions[get_column_letter(i)].width = width
        append(ws, headers, True)
        return ws

    def sentence(context, color):
        plain = context['plain']
        start, end = context['highlight_start'], context['highlight_end']
        if not rich or CellRichText is None or not color or len(plain) > 32000 or start == end:
            return context['sentence']
        parts = []
        if start > 0:
            parts.append(plain[:start])
        parts.append(TextBlock(InlineFont(color=color, b=True), '[' + plain[start:end] + ']'))
        if end < len(plain):
            parts.append(plain[end:])
        return CellRichText(*parts)

    completed = False
    try:
        summary = sheet('评测汇总', ['指标', '值'], [36, 95])
        append(summary, ['生成时间（本机）', datetime.now().isoformat(timespec='seconds')])
        append(summary, ['评测快照生成时间', dataset.created_at])
        append(summary, ['Ref目录', dataset.ref_directory])
        append(summary, ['Hyp目录', dataset.hyp_directory])
        append(summary, ['评测器版本', dataset.evaluator_version])
        append(summary, ['算法', '精确 Levenshtein；最短路径相同优先替换；带状精确 DP / 线性空间 Hirschberg，无近似降级'])
        append(summary, ['分母约定', '普通CER=(S+D+I)/Ref；内容CER=(S+D)/Ref，内容CER不计入插入错误'])
        append(summary, ['文件排行口径', '全量纳入评测的文件均参与排行，按CER从高到低排序；Ref字符（归一化）和S/D/I均来自同一份评测快照：NFKC、忽略空白和标点，并按当前Filter配置统计；Ref字符（原文）仅用于核对展示'])
        append(summary, ['Filter口径', '已勾选时，主CER和内容CER均基于过滤语气词差异后的有效编辑操作重新计算；未勾选时统计全部编辑操作'])
        stat_groups = [('CER', dataset.totals)]
        if dataset.raw_totals is not None:
            stat_groups.append(('RawCER', dataset.raw_totals))
        for prefix, stats in stat_groups:
            if stats is None:
                continue
            for key, value in stats.items():
                append(summary, [prefix + '.' + key + (' (%)' if key in ('cer', 'content_cer') else ''), value])
        for key, count in dataset.counts.items():
            append(summary, ['文件数.' + key, count])
        append(summary, ['覆盖率说明', '文件覆盖率=实际纳入评测文件数/两目录文件并集；配对覆盖率=两侧均存在文件数/文件并集；Ref字符覆盖率=纳入评测Ref字符数/可读取Ref字符数'])
        append(summary, ['评测完整性', '完整' if dataset.counts.get('complete') else '不完整（存在缺失文件、读取失败或扫描提示）'])
        for key, value in asdict(dataset.options).items():
            append(summary, ['配置.' + key, str(value)])
        append(summary, ['空参考约定', 'Ref 长度=0且存在插入：CER=N/A；插入数照常汇总。全部无字文件另显示无有效参考'])

        confusion = sheet('高频混淆', ['Ref字符', 'Hyp字符', '次数', '代表性上下文（最多3条）'], [18, 18, 12, 90])
        for row in confusion_pairs(dataset, limit=200):
            append(confusion, [row['ref'], row['hyp'], row['count'], row.get('examples', '')])

        ranking_headers = ['文件名', 'CER (%)', '内容CER (%)', '错误数', 'Ref字符（归一化）', 'Ref字符（原文）', 'Hyp字符（归一化）', 'Hyp字符（原文）', '替换(S)', '删除(D)', '插入(I)', '被过滤']
        ranking_widths = [40, 14, 14, 12, 16, 14, 16, 14, 10, 10, 10, 12]
        rankings = sheet('文件排行', ranking_headers, ranking_widths)
        ranking_count, ranking_sheet_no, ranking_written = 0, 1, 0
        for row in file_rankings(dataset):
            # Excel单表最多约104万行；全量排行超过安全阈值时自动拆分。
            if ranking_count >= 1_000_000:
                ranking_sheet_no += 1
                rankings = sheet('文件排行'+str(ranking_sheet_no), ranking_headers, ranking_widths)
                ranking_count = 0
            append(rankings, [row['filename'], row['cer'], row.get('content_cer'), row['errors'], row['ref_len'], row.get('ref_len_raw'), row.get('hyp_len'), row.get('hyp_len_raw'), row['substitutions'], row['deletions'], row['insertions'], row['filtered']])
            ranking_count += 1
            ranking_written += 1

        file_headers = [
            '文件', '状态', '计入总CER', 'CER (%)', '内容CER（不含插入） (%)',
            'S', 'D', 'I', '错误', 'N_ref', '编码A', '编码B', 'SHA256 A', 'SHA256 B', '异常',
        ]
        file_widths = [35, 14, 12, 12, 20, 8, 8, 8, 10, 10, 12, 12, 28, 28, 45]
        files = sheet('文件统计', file_headers, file_widths)

        detail_headers = [
            '文件名', '错误类型', 'Ref差异', 'Hyp差异',
            'Ref上下文（[]标记差异）', 'Hyp上下文（[]标记差异）',
            'Ref前文', 'Ref后文', 'Hyp前文', 'Hyp后文',
            'Ref原文起点', 'Ref原文终点', 'Hyp原文起点', 'Hyp原文终点',
        ]
        detail_widths = [30, 15, 24, 24, 50, 50, 24, 24, 24, 24, 14, 14, 14, 14]
        details = sheet('差异明细', detail_headers, detail_widths)
        detail_count, sheet_no = 1, 1

        for index, item in enumerate(dataset.summaries):
            checkpoint(cancel)
            if progress:
                progress(index, len(dataset.summaries), '导出：' + item.pair.name)
            stats = item.stats or {}
            append(files, [
                item.pair.name, item.pair.status, item.included, stats.get('cer'), stats.get('content_cer'),
                stats.get('substitutions'), stats.get('deletions'), stats.get('insertions'),
                stats.get('errors'), stats.get('ref_len'),
                item.encoding_a, item.encoding_b, item.digest_a, item.digest_b, item.error or item.pair.detail,
            ])
            if item.pair.status in ('error', 'scan_notice'):
                append(details, [item.pair.name, item.pair.status, item.error or item.pair.detail])
                detail_count += 1
                continue
            # Use the evaluation retained in the loaded snapshot; no second alignment.
            result = evaluate_summary(item, dataset.options, cancel)
            if item.pair.status in ('only_a', 'only_b'):
                append(details, [item.pair.name, '缺失文件', '已计入总CER' if item.included else '未计入总CER'])
                detail_count += 1
            for row in export_rows(result):
                checkpoint(cancel)
                if detail_count >= 1_000_000:
                    sheet_no += 1
                    details = sheet('差异明细' + str(sheet_no), detail_headers, detail_widths)
                    detail_count = 1
                ra, rb = row['ref'], row['hyp']
                color_a, color_b = TAG_COLORS.get(row['tag'], (None, None))
                append(details, [
                    row['filename'], row['error_type'], row['ref_seg'], row['hyp_seg'],
                    sentence(ra, color_a), sentence(rb, color_b),
                    ra['prev'], ra['next'], rb['prev'], rb['next'],
                    ra['raw_start'], ra['raw_end'], rb['raw_start'], rb['raw_end'],
                ])
                written += 1
                detail_count += 1

        append(summary, ['文件排行导出条数（全量）', ranking_written])
        append(summary, ['导出差异块数（不是错误字符数）', written])
        append(summary, ['超长单元格显式截断数', truncated])
        checkpoint(cancel)
        wb.save(temp)
        checkpoint(cancel)
        os.replace(temp, path)
        completed = True
        if progress:
            progress(len(dataset.summaries), len(dataset.summaries), '导出完成')
        return {'rows': written, 'truncated_cells': truncated, 'path': str(path)}
    finally:
        if not completed:
            for ws in wb.worksheets:
                try:
                    if not ws.closed:
                        ws.close()
                    if ws._writer is not None:
                        ws._writer.cleanup()
                except (OSError, ValueError):
                    pass
        wb.close()
        if os.path.exists(temp):
            os.unlink(temp)
