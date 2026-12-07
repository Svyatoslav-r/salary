import contextlib
import io
import json
from pathlib import Path
import tempfile
import unittest
import openpyxl
import salary


class SalaryTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.root = Path(self.tmp.name)
        self.db = salary.connect(':memory:')

    def tearDown(self):
        self.db.close()
        self.tmp.cleanup()

    def workbook(self, path, shift=0):
        book = openpyxl.Workbook()
        s = book.active
        values = {'A2':'РАСЧЕТНЫЙ ЛИСТОК ЗА ЯНВАРЬ 2026', 'A3':'Тест (001)',
                  'V3':'К выплате:', 'AF3':0, 'A4':'Организация:', 'E4':'Тест ООО',
                  'A6':'Вид', 'R6':'Сумма', 'V6':'Вид', 'AF6':'Сумма',
                  'A8':'Начислено:', 'R8':100, 'V8':'Удержано:', 'AF8':13,
                  'A9':'Оклад', 'R9':90, 'V9':'НДФЛ', 'AF9':13,
                  'A10':'Премия', 'R10':10, 'V10':'Выплачено:', 'AF10':87,
                  'V11':'Аванс', 'AF11':40, 'V12':'Зарплата', 'AF12':47,
                  'A14':'Долг предприятия на начало', 'R14':0,
                  'V14':'Долг предприятия на конец', 'AF14':0}
        for cell, value in values.items():
            c = s[cell]
            s.cell(c.row+shift, c.column, value)
        book.save(path)
        book.close()

    def test_money(self):
        self.assertEqual(salary.money('1\xa0234,56'), 123456)
        self.assertEqual(salary.money('-0,01'), -1)
        self.assertIsNone(salary.money(None))
        for value in ('NaN', '1.001', True):
            with self.assertRaises(ValueError):
                salary.money(value)

    def test_parse_shifted_independent_blocks(self):
        path = self.root/'a.xlsx'
        self.workbook(path, 4)
        name, period, data = salary.parse(path)[0]
        self.assertEqual((name, period), ('Тест (001)', '2026-01'))
        self.assertEqual(data['accrued'], 10000)
        self.assertEqual(len(data['items']), 5)
        self.assertEqual(salary.issues(data), [])

    def test_reimport_manual_and_conflict(self):
        self.workbook(self.root/'a.xlsx')
        with contextlib.redirect_stdout(io.StringIO()), contextlib.redirect_stderr(io.StringIO()):
            self.assertEqual(salary.import_folder(self.db, self.root), 0)
            self.assertEqual(salary.import_folder(self.db, self.root), 0)
            patch = self.root/'manual.json'
            patch.write_text(json.dumps({'employee':'Тест (001)', 'note':'Уточнение',
                                         'months':{'2026-01':{'paid':'88.00'}, '2026-02':{'accrued':'200'}}}))
            salary.apply_manual(self.db, patch)
            salary.import_folder(self.db, self.root)
            rows = self.db.execute('SELECT * FROM slips ORDER BY period').fetchall()
            self.assertEqual(len(rows), 2)
            self.assertEqual(salary.effective(rows[0])['paid'], 8800)
            self.assertEqual(json.loads(rows[0]['original'])['paid'], 8700)
            self.assertIsNone(salary.effective(rows[1])['withheld'])
            self.workbook(self.root/'b.xlsx', 1)
            self.assertEqual(salary.import_folder(self.db, self.root), 1)
            self.assertEqual(self.db.execute('SELECT COUNT(*) FROM audit').fetchone()[0], 2)

    def test_manual_then_original(self):
        path = self.root/'manual.json'
        path.write_text(json.dumps({'employee':'Тест (001)', 'note':'Банк', 'months':{'2026-01':{'paid':'87'}}}))
        with contextlib.redirect_stdout(io.StringIO()):
            salary.apply_manual(self.db, path)
            self.workbook(self.root/'a.xlsx')
            salary.import_folder(self.db, self.root)
        row = self.db.execute('SELECT * FROM slips').fetchone()
        self.assertEqual(salary.effective(row)['paid'], 8700)
        self.assertEqual(salary.effective(row)['accrued'], 10000)

    def test_unknowns_and_balance(self):
        d = dict(accrued=10000, withheld=1300, paid=8000, opening=0, closing=0)
        self.assertTrue(salary.issues(d))
        d['closing'] = 700
        self.assertFalse(salary.issues(d))
        d['accrued'] = None
        self.assertFalse(salary.issues(d))

    def test_missing_month_and_subtotals(self):
        self.workbook(self.root/'a.xlsx')
        with contextlib.redirect_stdout(io.StringIO()):
            salary.import_folder(self.db, self.root)
        out = io.StringIO()
        with contextlib.redirect_stdout(out):
            salary.report(self.db, 2026)
        self.assertIn('2026-02 | НЕТ ДАННЫХ', out.getvalue())
        self.assertIn('net: 87.00 руб. — известны 1/12', out.getvalue())

    def test_manual_transaction_rolls_back(self):
        path = self.root/'manual.json'
        path.write_text(json.dumps({'employee':'Тест', 'note':'Ошибка', 'months':{
            '2026-01':{'paid':'10'}, '2026-13':{'paid':'20'}}}))
        with self.assertRaises(ValueError):
            salary.apply_manual(self.db, path)
        self.assertEqual(self.db.execute('SELECT COUNT(*) FROM slips').fetchone()[0], 0)


if __name__ == '__main__':
    unittest.main()
