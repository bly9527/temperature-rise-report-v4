import json
import os
import tempfile
import unittest
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch

from thermal_processor import (
    _condition_result_to_delete, _compact_condition_columns,
    _commit_condition_deletion, _load_report_state, _validate_condition_positions,
    _reconcile_detail_sheets, _log_shared_csvs,
)


class Summary:
    def __init__(self, values):
        self.values = dict(values)

    def Cells(self, row, column):
        return SimpleNamespace(Value=self.values.get((row, column)), row=row, column=column)

    def Range(self, start, end):
        summary = self
        class Range:
            def __init__(self):
                self.coordinates = [(r, c) for r in range(start.row, end.row + 1)
                                    for c in range(start.column, end.column + 1)]

            def Copy(self, target):
                values = [summary.values.get(p) for p in self.coordinates]
                for p, value in zip(target.coordinates, values):
                    if isinstance(value, str) and value.startswith('='):
                        value = '#reference shifted by Copy'
                    summary.values[p] = value

            @property
            def Formula(self):
                return tuple((summary.values.get(p),) for p in self.coordinates)

            @Formula.setter
            def Formula(self, formulas):
                for p, (value,) in zip(self.coordinates, formulas):
                    summary.values[p] = value

            def ClearContents(self):
                for p in self.coordinates:
                    summary.values.pop(p, None)
        return Range()


class DeletionTests(unittest.TestCase):
    def test_shared_measurements_detect_copies_but_not_same_size_different_csv(self):
        with tempfile.TemporaryDirectory() as temp:
            folder = Path(temp)
            for name, content in [('current', b'123'), ('copy', b'123'), ('other', b'321')]:
                path = folder / (name + '.csv')
                path.write_bytes(content)
                config = {'project_excel': str(folder / (name+'.xlsx')), 'conditions': [{'csv':str(path)}]}
                (folder/(name+'.json')).write_text(json.dumps(config), encoding='utf8')
            messages = []
            _log_shared_csvs(folder, folder/'current.xlsx',
                             [{'csv':str(folder/'current.csv'), 'name':'充电'}], messages.append)
            self.assertEqual(len(messages), 1)
            self.assertIn('【copy】', messages[0])

    def reconcile(self, formulas, titles=("C口'放电",), actual='102 (℃)'):
        grid = [['工况 A'] + [None]*11] + [[None]*12 for _ in range(23)]
        for row, col, formula in formulas:
            grid[row-4][col-4] = formula
        summary = SimpleNamespace(Range=lambda _: SimpleNamespace(Formula=grid),
                                  Cells=lambda *_: SimpleNamespace(Value='102 (℃)'))
        tabs = [SimpleNamespace(Name=name, Cells=lambda r,c: SimpleNamespace(
            Value='扫描编号' if c==2 else actual)) for name in titles]
        record = {'column': 4, 'name':'工况 A', 'sheet':'旧附表'}
        _reconcile_detail_sheets(SimpleNamespace(Worksheets=tabs), summary, {'conditions':{'id':record}})
        return record['sheet']

    def test_reconcile_renamed_tab_from_escaped_peak_formula(self):
        self.assertEqual(self.reconcile([(5,4,"='C口''放电'!$C$2")]), "C口'放电")

    def test_reconcile_rejects_shared_mixed_missing_or_invalid_references(self):
        formula = "='C口''放电'!$C$2"
        for links in ([(5,4,formula),(5,5,formula)], [(5,4,formula),(6,4,'=其他!D2')],
                      [(5,4,'=#REF!')], [(5,4,25)], [(5,4,'=其他!D2')]):
            with self.subTest(links=links), self.assertRaises(ValueError):
                self.reconcile(links)
        with self.assertRaisesRegex(ValueError,'通道编号'):
            self.reconcile([(5,4,formula)],actual='114 (℃)')
        with self.assertRaisesRegex(ValueError,'冲突'):
            self.reconcile([(5,4,formula)],titles=("C口'放电",'旧附表'))

    def test_legacy_excel_numeric_state_keys_are_loaded_as_text(self):
        values = {(1, 1): 'thermal-state-v1'}
        for row, key in enumerate((0.0, 18.0, '00042'), 2):
            values[(row, 1)] = 'conditions'
            values[(row, 2)] = key
            values[(row, 3)] = json.dumps({'column': row + 2})
        sheet = Summary(values)
        sheet.Name = '_ThermalState'
        sheet.UsedRange = SimpleNamespace(Rows=SimpleNamespace(Count=4))
        report = SimpleNamespace(Worksheets=[sheet])
        self.assertEqual(_load_report_state(report)['conditions'],
                         {'0': {'column': 4}, '18': {'column': 5}, '00042': {'column': 6}})

    def test_compaction_preserves_unmanaged_results_and_protected_areas(self):
        summary = Summary({(4, 4): 'A', (5, 4): 20, (4, 6): 'B', (5, 6): 30,
                           (4, 9): 'manual', (5, 9): 40,
                           (5, 16): 'spec', (5, 17): 'pass', (30, 4): 'photo'})
        state = {'conditions': {'a': {'column': 4}, 'b': {'column': 6}}}
        _compact_condition_columns(summary, state)
        self.assertEqual([summary.Cells(4, c).Value for c in (4, 5, 6)], ['A', 'B', 'manual'])
        self.assertEqual([summary.Cells(5, c).Value for c in (4, 5, 6)], [20, 30, 40])
        self.assertIsNone(summary.Cells(4, 9).Value)
        self.assertEqual(state['conditions']['b']['column'], 5)
        self.assertEqual(summary.Cells(5, 16).Value, 'spec')
        self.assertEqual(summary.Cells(5, 17).Value, 'pass')
        self.assertEqual(summary.Cells(30, 4).Value, 'photo')

    def test_development_compaction_keeps_old_peak_formula_and_phase_description(self):
        summary = Summary({(28, 1): '功率阶段', (4, 6): 'B', (5, 6): '=B!C2',
                           (28, 6): '9V / 1A'})
        state = {'conditions': {'b': {'column': 6}}}
        _compact_condition_columns(summary, state)
        self.assertEqual(summary.Cells(5, 4).Value, '=B!C2')
        self.assertEqual(summary.Cells(28, 4).Value, '9V / 1A')
        self.assertIsNone(summary.Cells(28, 6).Value)

    def test_delete_is_by_id_even_when_ui_name_was_edited(self):
        record = {'name': 'old', 'column': 5, 'sheet': 'old (1)'}
        state = {'conditions': {'id2': record}}
        self.assertEqual(_condition_result_to_delete(
            Summary({(4, 5): 'old'}), state, {'id': 'id2', 'name': 'edited'}, []), ('id2', record))

    def test_new_same_name_does_not_delete_an_existing_result(self):
        state = {'conditions': {'old': {'name': 'same', 'column': 4, 'sheet': 'same'}}}
        self.assertEqual(_condition_result_to_delete(
            Summary({(4, 4): 'same'}), state, {'id': 'new', 'name': 'same'}, []), ('new', None))

    def test_ambiguous_legacy_results_are_not_deleted(self):
        with self.assertRaisesRegex(ValueError, '重名'):
            _condition_result_to_delete(Summary({(4, 4): 'same', (4, 5): 'same'}),
                                        {'conditions': {}}, {'id': 'x', 'name': 'same'}, [])

    def test_mismatched_header_is_not_deleted(self):
        with self.assertRaisesRegex(ValueError, '不一致'):
            _condition_result_to_delete(Summary({(4, 4): 'other'}),
                {'conditions': {'x': {'name': 'expected', 'column': 4, 'sheet': 'expected'}}},
                {'id': 'x', 'name': 'expected'}, [])

    def test_summary_sheet_cannot_be_a_deletion_target(self):
        with self.assertRaisesRegex(ValueError, '位置记录异常'):
            _validate_condition_positions({'conditions': {'x': {'column': 4, 'sheet': '总表'}}})

    def test_config_commit_failure_rolls_back_report(self):
        with tempfile.TemporaryDirectory() as d:
            report, work, config = [Path(d)/n for n in ('report.xlsx', 'work.xlsx', 'config.json')]
            report.write_bytes(b'original report'); work.write_bytes(b'changed report')
            config.write_text('{"old":true}')
            replace = os.replace
            def fail_config(source, target):
                if str(target) == str(config):
                    raise PermissionError('config locked')
                return replace(source, target)
            with patch('thermal_processor.os.replace', side_effect=fail_config):
                with self.assertRaisesRegex(OSError, '配置保存失败'):
                    _commit_condition_deletion(str(work), str(report), str(config), {'new': True})
            self.assertEqual(report.read_bytes(), b'original report')
            self.assertEqual(json.loads(config.read_text()), {'old': True})
            self.assertFalse(list(Path(d).glob('~condition_*')))

    def test_locked_report_keeps_config(self):
        with tempfile.TemporaryDirectory() as d:
            report, work, config = [Path(d)/n for n in ('report.xlsx', 'work.xlsx', 'config.json')]
            report.write_bytes(b'old'); work.write_bytes(b'new'); config.write_bytes(b'old config')
            with patch('thermal_processor.os.replace', side_effect=PermissionError('locked')):
                with self.assertRaisesRegex(PermissionError, '关闭 Excel/WPS'):
                    _commit_condition_deletion(str(work), str(report), str(config), {})
            self.assertEqual(report.read_bytes(), b'old')
            self.assertEqual(config.read_bytes(), b'old config')


if __name__ == '__main__':
    unittest.main()
