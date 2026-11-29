import shutil
import unittest
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.cell.rich_text import CellRichText

from asr_core import evaluate_dataset, make_evaluation_options
from asr_export import export_workbook

ROOT = Path(__file__).with_name('export_regression_tmp')


class ExportRegressionTests(unittest.TestCase):
    def setUp(self):
        if ROOT.exists():
            shutil.rmtree(ROOT)
        ROOT.mkdir()

    def tearDown(self):
        if ROOT.exists():
            shutil.rmtree(ROOT)

    def test_rich_text_export_writes_cell_rich_text(self):
        a, b = ROOT / 'a', ROOT / 'b'
        a.mkdir()
        b.mkdir()
        (a / '1.txt').write_text('你好，招商证券今天开盘。', encoding='utf-8')
        (b / '1.txt').write_text('你好，浙商证券啊今天开盘。', encoding='utf-8')
        ds = evaluate_dataset(a, b, make_evaluation_options(encoding_a='utf-8', encoding_b='utf-8'))
        out = ROOT / 'rich.xlsx'
        res = export_workbook(ds, out, rich=True)
        self.assertEqual(res['rows'], 2)

        wb = load_workbook(out, rich_text=True)
        self.assertEqual(wb.sheetnames, ['评测汇总', '高频混淆', '文件排行', '文件统计', '差异明细'])
        ws_det = wb['差异明细']
        rows = list(ws_det.iter_rows(min_row=2))
        self.assertIsInstance(rows[0][4].value, CellRichText)
        self.assertIsInstance(rows[0][5].value, CellRichText)
        self.assertIsInstance(rows[1][5].value, CellRichText)

        # Verify 文件统计 header count matches column count (15)
        ws_files = wb['文件统计']
        headers = [c.value for c in next(ws_files.iter_rows(min_row=1, max_row=1))]
        self.assertEqual(len(headers), 15)

    def test_plain_text_export_disables_rich_text(self):
        a, b = ROOT / 'a', ROOT / 'b'
        a.mkdir()
        b.mkdir()
        (a / '1.txt').write_text('招商证券', encoding='utf-8')
        (b / '1.txt').write_text('浙商证券', encoding='utf-8')
        ds = evaluate_dataset(a, b, make_evaluation_options(encoding_a='utf-8', encoding_b='utf-8'))
        out = ROOT / 'plain.xlsx'
        export_workbook(ds, out, rich=False)
        wb = load_workbook(out, rich_text=True)
        row = list(wb['差异明细'].iter_rows(min_row=2))[0]
        self.assertIsInstance(row[4].value, str)
        self.assertIn('[招]', row[4].value)

    def test_summary_includes_raw_cer_only_when_enabled(self):
        a, b = ROOT / 'a', ROOT / 'b'
        a.mkdir()
        b.mkdir()
        (a / '1.txt').write_text('你好，世界', encoding='utf-8')
        (b / '1.txt').write_text('你好世界', encoding='utf-8')

        ds_default = evaluate_dataset(a, b, make_evaluation_options())
        self.assertIsNone(ds_default.raw_totals)
        out1 = ROOT / 'no_raw.xlsx'
        export_workbook(ds_default, out1, rich=False)
        keys1 = [r[0].value for r in load_workbook(out1)['评测汇总'].iter_rows(min_row=2)]
        self.assertNotIn('RawCER.cer (%)', keys1)

        ds_raw = evaluate_dataset(a, b, make_evaluation_options(raw_cer=True))
        self.assertIsNotNone(ds_raw.raw_totals)
        out2 = ROOT / 'with_raw.xlsx'
        export_workbook(ds_raw, out2, rich=False)
        keys2 = [r[0].value for r in load_workbook(out2)['评测汇总'].iter_rows(min_row=2)]
        self.assertIn('RawCER.cer (%)', keys2)


if __name__ == '__main__':
    unittest.main()
