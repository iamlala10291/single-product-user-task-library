import json
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest

import openpyxl
from scripts.build_task_library_workbook import build_workbook, prepare


class TaskLibraryTests(unittest.TestCase):
    def setUp(self):
        self.data = json.loads((Path(__file__).parents[1]/'scripts/input.example.json').read_text(encoding='utf-8'))
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.file = Path(temp.name)/'单品.xlsx'

    def test_derived_rates_and_chart_ranges(self):
        meta, _, tasks, scenes, _ = prepare(self.data)
        self.assertEqual((meta['n_total'], meta['overall_cvr']), (100, 0.3))
        self.assertEqual((tasks[0]['pct'], scenes[0][5]), (0.4, 0.3))
        self.data['tasks'][0]['rows'][0][4] = '=1+1'
        build_workbook(self.file, self.data)
        book = openpyxl.load_workbook(self.file)
        self.assertEqual(len(book.worksheets), 4)
        self.assertEqual(book.sheetnames[-1], '99_上线前AE质检表')
        self.assertEqual(book.worksheets[1]['E4'].data_type, 's')
        dashboard = book.active
        self.assertEqual(len(dashboard._charts), 3)
        self.assertTrue(dashboard._charts[1].series[1].val.numRef.f.endswith('$N$6:$N$7'))
        self.assertEqual(dashboard['E6'].value, .25)
        self.assertEqual(dashboard['O6'].data_type,'f')
        self.assertIsNone(dashboard['M6'].value)
        self.assertTrue(any('未覆盖问法' in str(row[0].value) for row in dashboard.rows))

    def test_reject_broken_links_bad_totals_and_duplicate_names(self):
        self.data['scenes'][0]['tid']='missing'
        with self.assertRaises(ValueError):
            prepare(self.data)
        self.data['scenes'][0]['tid']='T1'
        self.data['tasks'][0]['converted']=41
        with self.assertRaises(ValueError):
            prepare(self.data)
        self.data['tasks'][0]['converted']=10
        self.data['tasks'][1]['sheet_name']=self.data['tasks'][0]['sheet_name']
        with self.assertRaises(ValueError):
            prepare(self.data)

    def test_original_sample(self):
        build_workbook(self.file)
        book = openpyxl.load_workbook(self.file)
        self.assertEqual(len(book.worksheets), 9)
        self.assertEqual(book.sheetnames[-1], '99_上线前AE质检表')
        self.assertEqual(len(book.active._charts),3)
        self.assertIn("部分周期", book.active["A2"].value)

    def test_sample_wording_redlines(self):
        guardrails_path = Path(__file__).parents[1] / 'references' / 'style_guardrails.json'
        self.assertTrue(guardrails_path.is_file(), "缺少 references/style_guardrails.json")
        guardrails = json.loads(guardrails_path.read_text(encoding='utf-8'))
        self.assertIn("philosophy", guardrails)
        self.assertIn("redlines", guardrails)

        banned = []
        for group in guardrails["redlines"].values():
            if group.get("severity") == "error" or group.get("label") == "AI书面标点":
                banned.extend(group.get("phrases", []))

        build_workbook(self.file)
        book = openpyxl.load_workbook(self.file)
        for ws in book.worksheets[1:]:
            self.assertNotIn("小程序", ws.title)
            for row in ws.iter_rows(min_row=4, min_col=5, max_col=5, values_only=True):
                text = row[0] or ""
                for phrase in banned:
                    self.assertNotIn(phrase, text, f"{ws.title} 话术包含禁用表述: {phrase}")

