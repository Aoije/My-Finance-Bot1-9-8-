"""Валидация сумм, округление и безопасный экспорт."""
import csv
import io
import re
from decimal import Decimal, DecimalException, ROUND_HALF_UP

try:
    import openpyxl
except ImportError:
    openpyxl = None

MAX_AMOUNT = Decimal('1000000000000')
CENT = Decimal('0.01')
CUR_ALIASES = {
    'rub': 'RUB', 'руб': 'RUB', 'р': 'RUB', '₽': 'RUB',
    'usd': 'USD', '$': 'USD', 'долл': 'USD', 'доллар': 'USD',
    'eur': 'EUR', '€': 'EUR', 'евро': 'EUR',
    'sek': 'SEK', 'kr': 'SEK', 'крон': 'SEK', 'крона': 'SEK',
}
AMOUNT_RE = re.compile(r'^([+-]?)(\d+(?:[.,]\d+)?)([^\d\s.,+-]*)$')


def decimal_amount(value):
    if isinstance(value, str):
        value = value.replace(',', '.').replace(' ', '')
    try:
        d = Decimal(str(value))
        if not d.is_finite() or d.copy_abs() > MAX_AMOUNT:
            return None
        return d.quantize(CENT, rounding=ROUND_HALF_UP)
    except (DecimalException, ValueError, TypeError):
        return None


def parse_amount(value):
    d = decimal_amount(value)
    return float(d) if d is not None and d > 0 else None


def budget_status(spent, limit):
    """Compare rounded money, not a rounded display percentage."""
    s = Decimal(str(spent)).quantize(CENT, rounding=ROUND_HALF_UP)
    l = Decimal(str(limit)).quantize(CENT, rounding=ROUND_HALF_UP)
    if l <= 0:
        return ""
    if s > l:
        return "превышен"
    if s == l:
        return "достигнут"
    if s * 5 >= l * 4:
        return "порог 80%"
    return ""


def scan_amount(tokens):
    for i, token in enumerate(tokens):
        m = AMOUNT_RE.fullmatch(token)
        if not m:
            continue
        sign, num, cur = m.groups()
        used = {i}
        code = None
        if cur:
            code = CUR_ALIASES.get(cur.lower())
            if code is None:
                continue
        elif i + 1 < len(tokens) and tokens[i + 1].lower() in CUR_ALIASES:
            code = CUR_ALIASES[tokens[i + 1].lower()]
            used.add(i + 1)
        amount = parse_amount(num)
        if amount is None:
            # Не воспринимаем следующее число как сумму, если первая сумма некорректна.
            return None
        return sign, amount, code, used
    return None


def parse_money(text):
    tokens = (text or '').split()
    found = scan_amount(tokens)
    if found is None:
        return None
    sign, amount, code, used = found
    if sign == '-' or len(used) != len(tokens):
        return None
    return amount, code


def money(amount, cur):
    return f'{amount:,.2f}'.replace(',', ' ') + f' {cur}'


def safe_csv_text(value):
    """Текстовые поля не должны превращаться в формулы в табличном редакторе."""
    s = str(value or '')
    if s.lstrip().startswith(('=', '+', '-', '@')) or s.startswith(('\t', '\r', '\n')):
        return "'" + s
    return s


def make_csv(rows):
    buf = io.StringIO(newline='')
    writer = csv.writer(buf, delimiter=';')
    writer.writerow(['Дата', 'Тип', 'Сумма', 'Категория', 'Заметка'])
    for date, kind, amount, category, note in rows:
        writer.writerow([safe_csv_text(date), safe_csv_text(kind),
                         f'{amount:.2f}'.replace('.', ','), safe_csv_text(category), safe_csv_text(note)])
    return buf.getvalue().encode('utf-8-sig')


def make_xlsx(rows):
    if openpyxl is None:
        raise RuntimeError('Установите openpyxl')
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = 'Операции'
    ws.append(['Дата', 'Тип', 'Сумма', 'Категория', 'Заметка'])
    for row in rows:
        ws.append(list(row))
        # Явный строковый тип сохраняет оригинальный текст, не исполняя формулы.
        for col in (1, 2, 4, 5):
            cell = ws.cell(ws.max_row, col)
            if cell.value is not None:
                cell.data_type = 's'
        ws.cell(ws.max_row, 3).number_format = '0.00'
    for col, width in zip('ABCDE', (18, 14, 14, 24, 40)):
        ws.column_dimensions[col].width = width
    for cell in ws[1]:
        cell.font = openpyxl.styles.Font(bold=True)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
