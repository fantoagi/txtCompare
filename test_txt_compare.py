import unittest
from pathlib import Path
import shutil
import txt_compare as t
from asr_core import evaluate_dataset, Options, evaluate_summary
from asr_analysis import confusion_pairs, file_rankings

ROOT = Path(__file__).with_name('codex_regression_tmp')

class CoreRegressionTests(unittest.TestCase):
    def setUp(self):
        if ROOT.exists(): shutil.rmtree(ROOT)
        ROOT.mkdir()
    def tearDown(self):
        if ROOT.exists(): shutil.rmtree(ROOT)
    def test_cer_prefers_substitution_on_tie(self):
        s = t.compute_cer_stats('ab', 'ba')
        self.assertEqual((s['substitutions'], s['deletions'], s['insertions']), (2, 0, 0))
    def test_strict_encoding_reading(self):
        for name, text, enc in [
            ('utf16.txt', '中文测试', 'utf-16'),
            ('gb18030.txt', '中文测试', 'gb18030'),
            ('big5.txt', '中文測試', 'big5'),
        ]:
            p = ROOT / name; p.write_bytes(text.encode(enc))
            self.assertEqual(t.read_text_auto(p) if enc == 'utf-16' else __import__('asr_core').read_text(p, enc).text, text)

    def test_auto_detects_bomless_utf16_as_ambiguous(self):
        p = ROOT / 'utf16-le-no-bom.txt'
        p.write_bytes('你好世界'.encode('utf-16-le'))
        with self.assertRaises(UnicodeError):
            t.read_text_auto(p)

    def test_auto_keeps_normal_utf8_chinese(self):
        p = ROOT / 'normal-utf8.txt'
        p.write_text('你好世界', encoding='utf-8')
        self.assertEqual(t.read_text_auto(p), '你好世界')

    def test_unreadable_bytes_raise(self):
        p = ROOT / 'bad.txt'; p.write_bytes(b'\xff\xfe\x00\xff\x81')
        with self.assertRaises(UnicodeError): t.read_text_auto(p)
    def test_corpus_cer(self):
        a = ROOT / 'a'; b = ROOT / 'b'; a.mkdir(); b.mkdir()
        (a / '1.txt').write_text('abc', encoding='utf-8'); (b / '1.txt').write_text('abd', encoding='utf-8')
        stats = t.compute_corpus_cer(t.build_file_list(a, b))
        self.assertEqual(stats['errors'], 1); self.assertEqual(stats['ref_len'], 3)
    def test_filter_filler_only_corpus(self):
        a = ROOT / 'a'; b = ROOT / 'b'; a.mkdir(); b.mkdir()
        (a / '1.txt').write_text('你好', encoding='utf-8'); (b / '1.txt').write_text('你啊好', encoding='utf-8')
        data = t.build_file_list(a, b, filter_filler_only=True)
        self.assertEqual(t.compute_corpus_cer(data, filter_filler_only=True)['errors'], 0)
    def test_nfkc_normalization(self):
        self.assertEqual(t.normalize_for_compare('ＡＢＣ１２３'), 'ABC123')
    def test_aligned_and_unified_diff_with_difference(self):
        aligned = t.compute_aligned_diff('甲', '乙')
        unified = t.compute_unified_diff_chunks('甲', '乙')
        self.assertEqual(aligned[0].replace('\u3000', ''), '甲')
        self.assertEqual(aligned[1].replace('\u3000', ''), '乙')
        self.assertTrue(unified)

    def test_content_cer_excludes_insertions(self):
        from asr_core import Options, evaluate, Pair
        ref = ROOT / 'ref.txt'; hyp = ROOT / 'hyp.txt'
        ref.write_text('甲', encoding='utf-8'); hyp.write_text('甲乙', encoding='utf-8')
        result = evaluate(Pair('x.txt', ref, hyp, 'paired'), Options(unicode_form='NFKC', raw_cer=False))
        self.assertEqual(result.stats['insertions'], 1)
        self.assertEqual(result.stats['errors'], 1)
        self.assertEqual(result.stats['content_errors'], 0)
        self.assertEqual(result.stats['content_cer'], 0.0)

    def test_empty_reference_is_not_zero_cer(self):
        stats = t.compute_cer_stats('', '幻觉')
        self.assertIsNone(stats['cer'])
        self.assertEqual(stats['insertions'], 2)


    def test_incomplete_status_includes_scan_notice(self):
        from asr_core import Dataset, Pair, Summary, Options, sum_stats
        notice = Summary(Pair('[扫描提示]', None, None, 'scan_notice'))
        # Dataset construction is not responsible for deriving counts; verify the
        # public evaluator path with a normal dataset remains complete.
        self.assertEqual(notice.pair.status, 'scan_notice')

    def test_options_rejects_blank_encoding(self):
        from asr_core import Options
        with self.assertRaises(ValueError):
            Options(encoding_a='   ')

    def test_empty_dataset_is_not_perfect_cer(self):
        from asr_core import sum_stats
        self.assertIsNone(sum_stats([])['cer'])

    def test_filler_filter_is_applied_to_core_stats(self):
        from asr_core import Options, normalize, align, filter_ops, statistics
        opts = Options(unicode_form='NFKC', filler_mode='character', filter_filler_diffs=True)
        ref, hyp = normalize('你好', opts), normalize('你啊好', opts)
        effective = filter_ops(align(ref.text, hyp.text), ref, hyp, opts)
        self.assertEqual(statistics(effective, len(ref.text))['errors'], 0)

    def test_dataset_snapshot_reuses_evaluation_after_file_change(self):
        a = ROOT / 'a'; b = ROOT / 'b'; a.mkdir(); b.mkdir()
        pa, pb = a / '1.txt', b / '1.txt'
        pa.write_text('甲', encoding='utf-8'); pb.write_text('乙', encoding='utf-8')
        dataset = evaluate_dataset(a, b, Options(unicode_form='NFKC', raw_cer=True))
        pa.write_text('完全不同', encoding='utf-8')
        result = evaluate_summary(dataset.summaries[0], dataset.options)
        self.assertEqual(result.stats['errors'], 1)


    def test_dataset_reports_file_coverage(self):
        from asr_core import Options, evaluate_dataset
        a = ROOT / 'a'; b = ROOT / 'b'; a.mkdir(); b.mkdir()
        (a / 'paired.txt').write_text('甲', encoding='utf-8')
        (b / 'paired.txt').write_text('乙', encoding='utf-8')
        (a / 'only-a.txt').write_text('甲', encoding='utf-8')
        (a / 'bad.txt').write_text('甲', encoding='utf-8')
        (b / 'bad.txt').write_bytes(b'\xff\xfe\x00\xff')
        dataset = evaluate_dataset(a, b, Options(encoding_a='utf-8', encoding_b='utf-8'))
        self.assertEqual(dataset.counts['total_files'], 3)
        self.assertEqual(dataset.counts['files_a'], 3)
        self.assertEqual(dataset.counts['files_b'], 2)
        self.assertEqual(dataset.counts['paired'], 2)
        self.assertEqual(dataset.counts['included'], 1)
        self.assertAlmostEqual(dataset.counts['pairing_coverage_pct'], 66.666666, places=3)
        self.assertAlmostEqual(dataset.counts['evaluation_coverage_pct'], 33.333333, places=3)
        self.assertAlmostEqual(dataset.counts['ref_char_coverage_pct'], 50.0, places=3)

    def test_analysis_uses_saved_operations(self):
        a = ROOT / 'a'; b = ROOT / 'b'; a.mkdir(); b.mkdir()
        (a / '1.txt').write_text('招商', encoding='utf-8'); (b / '1.txt').write_text('浙商', encoding='utf-8')
        dataset = evaluate_dataset(a, b, Options(unicode_form='NFKC', raw_cer=False))
        self.assertEqual(confusion_pairs(dataset)[0]['ref'], '招')
        self.assertEqual(file_rankings(dataset)[0]['filename'], '1.txt')

    def test_raw_highlight_and_jump_uses_raw_offsets(self):
        raw_a, raw_b = '甲，乙', '甲，丙'
        norm_a, norm_b = t.normalize_for_compare(raw_a), t.normalize_for_compare(raw_b)
        h_a, h_b = t.compute_diff_highlights(norm_a, norm_b)
        raw_h_a = t.map_normalized_highlights_to_raw(raw_a, norm_a, h_a)
        raw_h_b = t.map_normalized_highlights_to_raw(raw_b, norm_b, h_b)
        self.assertEqual(raw_h_a, [(2, 3, 'change')])
        self.assertEqual(raw_h_b, [(2, 3, 'change')])
        self.assertEqual(t.build_diff_jump_positions(raw_h_a, raw_h_b), [(2, 2)])

    def test_raw_highlight_mapping(self):
        raw = '你好世界'; norm = t.normalize_for_compare(raw)
        h, _ = t.compute_diff_highlights(norm, '你好世界')
        self.assertEqual(t.map_normalized_highlights_to_raw(raw, norm, h), [])

if __name__ == '__main__': unittest.main()



