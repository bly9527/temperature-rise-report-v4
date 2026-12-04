"""Windows integration test. Enable with THERMAL_EXCEL_TEST=1."""
import json
import os
import shutil
import tempfile
import unittest
from datetime import datetime, timedelta
from pathlib import Path

from openpyxl import load_workbook
from PIL import Image

from thermal_processor import delete_condition_results, process_bulk_thermal_data


@unittest.skipUnless(os.environ.get('THERMAL_EXCEL_TEST') == '1', 'requires local Excel or WPS')
class ReportCrudTest(unittest.TestCase):
    def test_old_temperature_colors_and_strict_limits_after_reopen(self):
        from dev_report import format_temperature_cells
        from thermal_processor import _create_spreadsheet_application
        with tempfile.TemporaryDirectory() as tmp:
            path = str(Path(tmp) / '旧格式温升.xlsx')
            excel = _create_spreadsheet_application(lambda _: None)
            excel.DisplayAlerts = False
            try:
                book = excel.Workbooks.Add()
                sheet = book.Worksheets(1)
                sheet.Range('A5:Q5').Interior.Color = 0xCCF2FF
                sheet.Range('D5').Select()
                rules = sheet.Range('D5:O5').FormatConditions
                for expression in ('D5>$P5', 'D5>$P5-1,D5<=$P5',
                                   'D5<=$P5-1,D5=MAX(D$5:D$10)'):
                    rules.Add(2, 1, f'=AND(ISNUMBER(D5),{expression})').Interior.Color = 65535
                rules.Add(2, 1, '=D5=999').Font.Bold = True
                # Row 5 is a legacy surface probe. Row 7 is selected by type.
                sheet.Range('B5:C9').Value = (('101 (℃)', '灯显'), ('102 (℃)', '环境温度'),
                                               ('103 (℃)', '正面右边'), ('104 (℃)', '外壳NTC'),
                                               ('105 (℃)', '电感'))
                channels = [{'hardware_name': '103 (℃)', 'component_type': '外壳'}]
                sheet.Range('P5').Value = 48
                sheet.Range('P7:P9').Value = 48
                sheet.Range('H5:K5').Value = ((46, 45, 47, 49),)
                sheet.Range('H7:K7').Value = ((45, 46, 47, 46),)
                sheet.Range('I8:I9').Value = 47
                sheet.Range('D5:F5').Value = ((47.99, 48, 48.01),)
                sheet.Range('F6').Value = 90
                for selection in ('H12', 'M18'):
                    sheet.Range(selection).Select()
                    format_temperature_cells(sheet, channels)
                book.SaveAs(path, 51)
                book.Close(False)
                book = excel.Workbooks.Open(path, 0, True)
                sheet = book.Worksheets(1)
                self.assertEqual(sheet.Range('D5:O27').FormatConditions.Count, 4)
                for address in ('C5', 'D5', 'E5', 'G5', 'F6', 'I5', 'H7', 'K7', 'I8', 'I9'):
                    self.assertEqual(sheet.Range(address).DisplayFormat.Interior.Color, 0xFFFFFF, address)
                for address in ('F5', 'K5'):
                    self.assertEqual(sheet.Range(address).DisplayFormat.Interior.Color, 0x6767FF, address)
                for address in ('H5', 'I7', 'J5', 'J7'):
                    self.assertEqual(sheet.Range(address).DisplayFormat.Interior.Color, 0x84C774, address)
                book.Close(False)
            finally:
                excel.Quit()

    def test_repeated_delete_rename_and_regenerate(self):
        with tempfile.TemporaryDirectory() as tmp:
            folder = Path(tmp)
            report = folder/'增删改查.xlsx'
            config_path = folder/'工程.json'
            template = Path(__file__).resolve().parents[1]/'assets'/'底层模板.xlsx'
            shutil.copy2(template, report)
            csv = folder/'记录.csv'
            csv.write_text('扫描时间,扫描编号,102 (℃)\n' + '\n'.join(
                f'{datetime(2026, 1, 1) + timedelta(seconds=i)},{i},{25+i/10}'
                for i in range(64)), encoding='utf-8-sig')
            photo = folder/'测点.png'
            Image.new('RGB', (80, 60), 'white').save(photo)
            image = {'id':'img', 'path':str(photo)}
            config = {'conditions': [], 'fixed_images':[image], 'simplified_report':True}
            channels = [{'hardware_name':'102 (℃)', 'custom_name':'面壳', 'limit':'48'}]

            def add(key, name):
                item = {'id':key, 'name':name, 'csv':str(csv)}
                config['conditions'].append(item)
                return item

            def generate(items, images=()):
                process_bulk_thermal_data(str(report), items, images, channels,
                                          lambda _: None, lambda _: None, config)

            def check():
                book = load_workbook(report)
                try:
                    summary = book['温升测试']
                    limit_rules = [(str(area.sqref), rule)
                                   for area in summary.conditional_formatting
                                   for rule in summary.conditional_formatting[area]
                                   if any('ThermalOverLimit' in f for f in rule.formula)]
                    self.assertEqual(len(limit_rules), 1)
                    area, rule = limit_rules[0]
                    self.assertEqual(area, 'D5:O27')
                    self.assertIn('ISNUMBER(D5),ISNUMBER($P5),D5>$P5', rule.formula[0])
                    self.assertTrue(rule.stopIfTrue)
                    peak_rules = [item for area in summary.conditional_formatting for item in area.rules
                                  if any('ThermalSurfacePeak' in f for f in item.formula)]
                    self.assertEqual(len(peak_rules), 1)
                    self.assertLess(rule.priority, peak_rules[0].priority)
                    self.assertFalse(any('ThermalShell' in formula
                                         for area in summary.conditional_formatting
                                         for item in area.rules for formula in item.formula))
                    self.assertNotEqual(summary['C5'].fill.fgColor.rgb, 'FFFFF2CC')
                    records = {k: json.loads(v) for kind, k, v in list(book['_ThermalState'].values)[1:]
                               if kind == 'conditions'}
                    self.assertEqual(set(records), {c['id'] for c in config['conditions']})
                    self.assertEqual(len(book.sheetnames), len(records)+2)
                    self.assertEqual(len(summary._images), 1)
                    for col, item in enumerate(config['conditions'], 4):
                        record = records[item['id']]
                        self.assertEqual((record['column'], record['name']), (col, item['name']))
                        self.assertEqual(summary.cell(4,col).value, item['name'])
                        sheet = book[record['sheet']]
                        self.assertEqual(sheet.title, item['name'])
                        self.assertEqual(len(sheet._images), 1)
                        self.assertEqual(len(sheet._charts), 1)
                        self.assertIn(sheet.title.replace("'", "''"), summary.cell(5,col).value)
                finally:
                    book.close()

            first = add('a', '9V充电')
            second = add('b', '9V放电')
            generate([first, second], [image])
            check()
            photo.unlink()  # Previously embedded public photo must suffice for a new condition.
            for item in (first, second):
                config = delete_condition_results(str(report), [item], config, str(config_path))
                self.assertEqual(json.loads(config_path.read_text('utf8')), config)
                check()
            third = add('c', '15W放电')
            generate([third])
            check()
            third['name'] = "C口'复测"
            generate([third])
            check()
