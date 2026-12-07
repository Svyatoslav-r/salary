#!/usr/bin/env python3
"""Local ZUP payslip importer. Money is stored as integer kopecks."""
import argparse
import hashlib
import json
import re
import sqlite3
import sys
from decimal import Decimal, InvalidOperation
from pathlib import Path

FIELDS = ('accrued', 'withheld', 'paid', 'due', 'opening', 'closing')
MONTHS = 'январь февраль март апрель май июнь июль август сентябрь октябрь ноябрь декабрь'.split()


def clean(value):
    return ' '.join(str(value).replace('\xa0', ' ').split()) if value is not None else ''


def money(value):
    if value is None or value == '':
        return None
    if isinstance(value, bool):
        raise ValueError('Логическое значение вместо суммы')
    try:
        d = Decimal(clean(value).replace(' ', '').replace(',', '.')) * 100
        if not d.is_finite() or d != d.to_integral_value():
            raise ValueError('Сумма должна иметь не более двух знаков после запятой')
        return int(d)
    except InvalidOperation as exc:
        raise ValueError(f'Некорректная сумма: {value!r}') from exc


def rub(value):
    return '—' if value is None else format(Decimal(value) / 100, '.2f')


def parse(path):
    import openpyxl
    book = openpyxl.load_workbook(path, data_only=True)
    result = []
    try:
        for sheet in book:
            starts = []
            for row in sheet:
                for cell in row:
                    match = re.search(r'РАСЧЕТНЫЙ ЛИСТОК ЗА (\S+) (\d{4})', clean(cell.value).upper())
                    if match:
                        month = match[1].lower()
                        if month not in MONTHS:
                            raise ValueError(f'Неизвестный месяц: {month}')
                        starts.append((cell.row, f'{match[2]}-{MONTHS.index(month)+1:02}'))
            for index, (start, period) in enumerate(starts):
                end = starts[index+1][0] if index+1 < len(starts) else sheet.max_row+1
                def val(r, c):
                    return sheet.cell(r, c).value
                headers = []
                for r in range(start, end):
                    kinds = [c.column for c in sheet[r] if clean(c.value) == 'Вид']
                    sums = [c.column for c in sheet[r] if clean(c.value) == 'Сумма']
                    if len(kinds) == 2 and len(sums) == 2:
                        headers = [r, kinds, sums]
                        break
                if not headers:
                    raise ValueError(f'{sheet.title}:{start}: не найдены две колонки Вид/Сумма')
                hr, kinds, sums = headers
                employee = clean(val(start+1, kinds[0]))
                if not employee:
                    raise ValueError('Не найден сотрудник под заголовком листка')
                data = dict.fromkeys(FIELDS)
                data['items'] = []
                data['location'] = f'{sheet.title}:{start}'
                data['organization'] = ''
                # Labels and values can occupy merged cells; only anchor cells carry values.
                for r in range(start+1, hr):
                    cells = [(c.column, c.value) for c in sheet[r] if c.value is not None]
                    for i, (col, value) in enumerate(cells):
                        label = clean(value)
                        if label == 'К выплате:' and i+1 < len(cells):
                            data['due'] = money(cells[i+1][1])
                        if label == 'Организация:' and i+1 < len(cells):
                            data['organization'] = clean(cells[i+1][1])
                for side in range(2):
                    kind, amount_col = kinds[side], sums[side]
                    active = None
                    for r in range(hr+1, end):
                        label = clean(val(r, kind))
                        if not label:
                            continue
                        normalized = label.lower().rstrip(':')
                        section = {'начислено':'accrued', 'удержано':'withheld', 'выплачено':'paid'}.get(normalized)
                        if section:
                            if data[section] is not None:
                                raise ValueError(f'Повторный раздел {label}')
                            data[section] = money(val(r, amount_col))
                            active = section
                        elif normalized.startswith('долг '):
                            key = 'opening' if 'на начало' in normalized else 'closing' if 'на конец' in normalized else None
                            if key:
                                amount = money(val(r, amount_col))
                                # Employee debt is negative employer debt.
                                data[key] = -amount if amount is not None and 'работник' in normalized else amount
                            active = None
                        elif normalized.startswith('общий'):
                            active = None
                        elif active:
                            data['items'].append({'section':active, 'name':label,
                                'amount':money(val(r, amount_col)),
                                'period':clean(val(r, kind+7)), 'row':r})
                result.append((employee, period, data))
    finally:
        book.close()
    if not result:
        raise ValueError('Расчётные листки не найдены')
    return result


def connect(path):
    db = sqlite3.connect(path)
    db.row_factory = sqlite3.Row
    db.executescript('''
    CREATE TABLE IF NOT EXISTS slips (
      employee TEXT NOT NULL, period TEXT NOT NULL, original TEXT NOT NULL,
      overrides TEXT NOT NULL DEFAULT '{}', source TEXT, digest TEXT,
      PRIMARY KEY(employee, period));
    CREATE TABLE IF NOT EXISTS audit (
      id INTEGER PRIMARY KEY, changed_at TEXT DEFAULT CURRENT_TIMESTAMP,
      employee TEXT, period TEXT, patch TEXT NOT NULL, note TEXT NOT NULL);
    ''')
    return db


def import_folder(db, folder):
    if not folder.is_dir():
        raise ValueError(f'Нет папки: {folder}')
    failed = 0
    files = sorted(p for p in folder.rglob('*') if p.suffix.lower() == '.xlsx' and not p.name.startswith('~$'))
    if not files:
        raise ValueError('В папке нет .xlsx файлов')
    for path in files:
        try:
            digest = hashlib.sha256(path.read_bytes()).hexdigest()
            slips = parse(path)
            seen = set()
            with db:
                for employee, period, data in slips:
                    key = (employee, period)
                    if key in seen:
                        raise ValueError(f'Несколько листков за {period} для {employee}; объедините вручную')
                    seen.add(key)
                    old = db.execute('SELECT * FROM slips WHERE employee=? AND period=?', key).fetchone()
                    if old and old['digest']:
                        if old['digest'] != digest:
                            raise ValueError(f'Конфликт за {period}: уже импортирован другой файл ({old["source"]})')
                        continue
                    if old:  # Attach an original to a manually created month, retaining overrides.
                        db.execute('UPDATE slips SET original=?, source=?, digest=? WHERE employee=? AND period=?',
                                   (json.dumps(data, ensure_ascii=False), path.name, digest, *key))
                    else:
                        db.execute('INSERT INTO slips(employee,period,original,source,digest) VALUES(?,?,?,?,?)',
                                   (*key, json.dumps(data, ensure_ascii=False), path.name, digest))
            print(f'OK {path.name}: {len(slips)} листков (повторный импорт безопасен)')
        except Exception as exc:
            failed += 1
            print(f'ОШИБКА {path.name}: {exc}', file=sys.stderr)
    return 1 if failed else 0


def effective(row):
    data = json.loads(row['original'])
    data.update(json.loads(row['overrides']))
    return data


def apply_manual(db, path):
    document = json.loads(path.read_text(encoding='utf-8'))
    employee = document['employee'].strip()
    note = document['note'].strip()
    if not employee or not note:
        raise ValueError('Нужны employee и note (причина изменения)')
    with db:
        for period, values in document['months'].items():
            if not re.fullmatch(r'\d{4}-(0[1-9]|1[0-2])', period):
                raise ValueError(f'Некорректный период: {period}')
            if set(values) - set(FIELDS):
                raise ValueError(f'Допустимые поля: {", ".join(FIELDS)}')
            # Null means unknown; omitted fields retain their previous values.
            patch = {key: money(value) for key, value in values.items()}
            old = db.execute('SELECT * FROM slips WHERE employee=? AND period=?', (employee, period)).fetchone()
            overrides = json.loads(old['overrides']) if old else {}
            overrides.update(patch)
            if not old:
                db.execute('INSERT INTO slips(employee,period,original) VALUES(?,?,?)',
                           (employee, period, json.dumps(dict.fromkeys(FIELDS))))
            db.execute('UPDATE slips SET overrides=? WHERE employee=? AND period=?',
                       (json.dumps(overrides), employee, period))
            db.execute('INSERT INTO audit(employee,period,patch,note) VALUES(?,?,?,?)',
                       (employee, period, json.dumps(patch), note))
    print('Ручные данные сохранены. Исходные данные и история изменений сохранены.')


def issues(data):
    warnings = []
    for field in ('accrued', 'withheld', 'paid'):
        items = [i['amount'] for i in data.get('items', []) if i['section'] == field]
        if items and data.get(field) is not None:
            if any(x is None for x in items):
                warnings.append(f'{field}: есть строки без суммы')
            elif sum(items) != data[field]:
                warnings.append(f'{field}: сумма строк {rub(sum(items))} ≠ итог {rub(data[field])}')
    keys = ('opening', 'accrued', 'withheld', 'paid', 'closing')
    if all(data.get(k) is not None for k in keys):
        expected = data['opening'] + data['accrued'] - data['withheld'] - data['paid']
        if expected != data['closing']:
            warnings.append(f'Баланс: начало + начислено − удержано − выплачено = {rub(expected)}, конец = {rub(data["closing"])}')
    return warnings


def report(db, year, employee=None):
    rows = db.execute('SELECT * FROM slips WHERE period LIKE ? ORDER BY employee,period', (f'{year:04}-%',)).fetchall()
    names = sorted({r['employee'] for r in rows})
    if employee:
        names = [employee]
    if not names:
        print('Нет данных за год. Импортируйте файлы или заполните manual JSON.')
    for name in names:
        monthly = {r['period']:r for r in rows if r['employee'] == name}
        print(f'\n{name} — {year}\nМесяц | Начислено | Удержано | После удержаний | Выплачено | К выплате | Источник')
        totals = {k:0 for k in ('accrued', 'withheld', 'net', 'paid')}
        counts = dict.fromkeys(totals, 0)
        previous = None
        for month in range(1, 13):
            period = f'{year:04}-{month:02}'
            row = monthly.get(period)
            if not row:
                print(f'{period} | НЕТ ДАННЫХ')
                previous = None
                continue
            data = effective(row)
            data['net'] = data['accrued'] - data['withheld'] if data.get('accrued') is not None and data.get('withheld') is not None else None
            source = row['source'] or 'вручную'
            if json.loads(row['overrides']):
                source += ' + ручные значения'
            print(' | '.join([period] + [rub(data.get(k)) for k in ('accrued','withheld','net','paid','due')] + [source]))
            for k in totals:
                if data.get(k) is not None:
                    totals[k] += data[k]
                    counts[k] += 1
            warnings = issues(data)
            missing = [k for k in FIELDS if data.get(k) is None]
            if missing:
                warnings.append('Неизвестные поля: ' + ', '.join(missing))
            if previous is not None and previous.get('closing') is not None and data.get('opening') is not None and previous['closing'] != data['opening']:
                warnings.append('Остаток на начало не совпадает с концом предыдущего месяца')
            for warning in warnings:
                print('  ! ' + warning)
            previous = data
        for k in totals:
            print(f'{k}: {rub(totals[k])} руб. — известны {counts[k]}/12 месяцев' if counts[k] else f'{k}: нет данных')
        print('Выплачено относится к расчётным периодам листков, а не обязательно к датам поступления денег в банк.')


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--db', default='salary.sqlite3')
    commands = parser.add_subparsers(dest='command', required=True)
    imp = commands.add_parser('import', help='Импорт всех .xlsx из папки и подпапок')
    imp.add_argument('folder', type=Path)
    manual = commands.add_parser('manual', help='Применить ручные значения в рублях из JSON')
    manual.add_argument('file', type=Path)
    rep = commands.add_parser('report', help='Годовой отчёт и проверки')
    rep.add_argument('year', type=int)
    rep.add_argument('--employee')
    commands.add_parser('employees', help='Список точных имён сотрудников для manual JSON')
    args = parser.parse_args(argv)
    try:
        with connect(args.db) as db:
            if args.command == 'import':
                return import_folder(db, args.folder)
            if args.command == 'manual':
                apply_manual(db, args.file)
            if args.command == 'report':
                report(db, args.year, args.employee)
            if args.command == 'employees':
                for row in db.execute('SELECT DISTINCT employee FROM slips ORDER BY employee'):
                    print(row[0])
        return 0
    except (ValueError, KeyError, OSError, sqlite3.Error, TypeError) as exc:
        print(f'Ошибка: {exc}', file=sys.stderr)
        return 1


if __name__ == '__main__':
    sys.exit(main())
