"""Локальные тесты критической логики без Telegram API и без рабочего токена.
Для адаптера задайте FINANCE_TEST_BACKEND=sqlite3. По умолчанию нужен aiosqlite.
Запуск: python -m unittest -v test_finance
"""
import ast
import asyncio
import calendar
import csv
from contextlib import closing
import hashlib
import hmac
import io
import json
import logging
import os
import re
import sqlite3
import tempfile
import time
import unittest
from datetime import datetime, timedelta, timezone
from decimal import Decimal, InvalidOperation
from pathlib import Path
from types import SimpleNamespace
from urllib.parse import parse_qsl, urlencode
from zoneinfo import ZoneInfo

from finance_storage import DatabaseGate
from finance_utils import (MAX_AMOUNT, budget_status, decimal_amount, make_csv, make_xlsx,
                           money, parse_amount, parse_money, scan_amount, openpyxl)


class Cursor:
    def __init__(self, conn, sql, params):
        self.conn, self.sql, self.params = conn, sql, params
        self.cur = None

    async def open(self):
        self.cur = self.conn.execute(self.sql, self.params)
        await asyncio.sleep(0)  # Переключение между конкурентными задачами.
        return self

    def __await__(self):
        return self.open().__await__()

    async def __aenter__(self):
        return await self.open()

    async def __aexit__(self, *_):
        self.cur.close()

    @property
    def lastrowid(self):
        return self.cur.lastrowid

    async def fetchall(self):
        return self.cur.fetchall()

    async def fetchone(self):
        return self.cur.fetchone()


class SQLiteAdapter:
    """Тестовый адаптер стандартного sqlite3, не входит в рабочий бот."""
    def __init__(self):
        self.conn = sqlite3.connect(':memory:')

    def execute(self, sql, params=()):
        return Cursor(self.conn, sql, params)

    async def commit(self):
        self.conn.commit()
        await asyncio.sleep(0)

    async def rollback(self):
        self.conn.rollback()
        await asyncio.sleep(0)

    async def create_function(self, *args):
        self.conn.create_function(*args)

    async def close(self):
        self.conn.close()


async def connect(_):
    return SQLiteAdapter()


class FakeMessage:
    def __init__(self, user_id, text):
        self.from_user = SimpleNamespace(id=user_id)
        self.text = text
        self.answers = []

    async def answer(self, text, **kwargs):
        self.answers.append(text)


class FakeState:
    def __init__(self, data):
        self.data = data

    async def get_data(self):
        return self.data

    async def clear(self):
        self.data = {}


def load_logic(db_path):
    backend = os.getenv('FINANCE_TEST_BACKEND', 'aiosqlite')
    if backend not in ('sqlite3', 'aiosqlite'):
        raise ValueError(f'Unknown FINANCE_TEST_BACKEND: {backend}')
    if backend == 'aiosqlite':
        import bot
        bot.DB_PATH = db_path
        bot.BACKUP_DIR = Path(db_path).parent / "backups"
        bot.db_gate = DatabaseGate()
        return bot.__dict__
    names = {'fetchall', 'fetchone', 'execute', 'write_transaction', 'add_column_if_missing',
             'init_db', 'backup_db', 'parse_tz', 'get_tz', 'get_currency', 'utc_str', 'add_tx', 'get_balance',
             'sum_kind', 'month_start', 'day_start', 'shift_month', 'local_dt', 'compute_period',
             'collect_data', 'budget_alert', 'apply_recurring', 'change_currency_data', 'change_saving', 'verify_init_data'}
    tree = ast.parse(Path(__file__).with_name('bot.py').read_text(encoding='utf-8'))
    nodes = []
    for node in tree.body:
        if isinstance(node, (ast.FunctionDef, ast.AsyncFunctionDef)) and node.name in names:
            node.decorator_list = []
            nodes.append(node)
        elif isinstance(node, ast.Assign) and any(isinstance(t, ast.Name) and t.id in
                {'MONTHS', 'MONTHS_SHORT', 'WEEKDAYS'} for t in node.targets):
            nodes.append(node)
    env = dict(globals(), db=None, db_gate=DatabaseGate(), DB_PATH=db_path, UTC=timezone.utc,
               aiosqlite=SimpleNamespace(connect=connect), Message=FakeMessage, FSMContext=FakeState,
               MAIN_KB=None, BACKUP_DIR=Path(db_path).parent / "backups", log=logging.getLogger("test"))
    exec(compile(ast.Module(body=nodes, type_ignores=[]), 'bot.py', 'exec'), env)
    return env


class MoneyTests(unittest.TestCase):
    def test_rounding(self):
        self.assertEqual(parse_amount('1,005'), 1.01)
        self.assertEqual(parse_amount('0.009'), 0.01)
        self.assertEqual(parse_money('5 usd'), (5.0, 'USD'))
        self.assertEqual(scan_amount(['кофе', '250₽'])[:3], ('', 250.0, 'RUB'))
        self.assertEqual(scan_amount(['+50000', 'зарплата'])[:3], ('+', 50000.0, None))

    def test_invalid_amount(self):
        for value in ('0', '-1', 'NaN', 'Infinity', '1e500', '1e999999999', '9'*350, '0.001', None):
            self.assertIsNone(parse_amount(value), value)
        self.assertIsNone(scan_amount(['9'*350, 'кофе']))
        self.assertIsNone(parse_money('-100'))

    def test_strict_max(self):
        self.assertEqual(decimal_amount(MAX_AMOUNT), MAX_AMOUNT)
        self.assertIsNone(parse_amount(MAX_AMOUNT + Decimal('0.001')))
        self.assertEqual(decimal_amount(MAX_AMOUNT - Decimal('0.001')), MAX_AMOUNT)
        self.assertEqual(parse_amount('0.005'), 0.01)
        self.assertIsNone(parse_amount('0.004'))
        self.assertEqual(parse_amount('0.01'), 0.01)

    def test_csv_formula(self):
        rows = [('01.01.2026', 'Расход', 12.34, '=1+2', ' @SUM(A1)')]
        exported = list(csv.reader(io.StringIO(make_csv(rows).decode('utf-8-sig')), delimiter=';'))
        self.assertEqual(exported[1][2], '12,34')
        self.assertEqual(exported[1][3], "'=1+2")
        self.assertEqual(exported[1][4], "' @SUM(A1)")

    @unittest.skipIf(openpyxl is None, 'нет openpyxl')
    def test_xlsx_formula(self):
        rows = [('01.01.2026', 'Расход', 12.34, '=1+2', '+CMD')]
        ws = openpyxl.load_workbook(io.BytesIO(make_xlsx(rows))).active
        self.assertEqual(ws['D2'].value, '=1+2')
        self.assertEqual(ws['D2'].data_type, 's')
        self.assertEqual(ws['E2'].data_type, 's')
        self.assertEqual(ws['C2'].data_type, 'n')

    def test_webapp_auth(self):
        logic = load_logic(':memory:')
        verify = logic['verify_init_data']
        def signed(age):
            fields = {'auth_date': str(int(time.time()) - age), 'user': json.dumps({'id': 42})}
            check = '\n'.join(f'{k}={v}' for k,v in sorted(fields.items()))
            secret = hmac.new(b'WebAppData', b'test-token', hashlib.sha256).digest()
            fields['hash'] = hmac.new(secret, check.encode(), hashlib.sha256).hexdigest()
            return urlencode(fields)
        self.assertEqual(verify(signed(0), 'test-token'), 42)
        self.assertIsNone(verify(signed(0), 'wrong'))
        self.assertIsNone(verify(signed(90000), 'test-token'))
        self.assertIsNone(verify(signed(-600), 'test-token'))
        self.assertIsNone(verify(signed(0)+'&auth_date=1', 'test-token'))


class DatabaseTests(unittest.IsolatedAsyncioTestCase):
    async def asyncSetUp(self):
        self.temp = tempfile.TemporaryDirectory()
        self.e = load_logic(str(Path(self.temp.name) / 'test.db'))
        await self.e['init_db']()
        db = self.e['db']
        if os.getenv('FINANCE_TEST_BACKEND') == 'sqlite3':
            self.assertIsInstance(db, SQLiteAdapter)
        else:
            import aiosqlite
            self.assertIsInstance(db, aiosqlite.Connection)
        print('DB:', type(db).__module__, type(db).__name__, sqlite3.sqlite_version)
        await self.e['execute']("INSERT INTO user_settings(user_id,currency,timezone) VALUES (1,'₽','UTC+00:00')")

    async def asyncTearDown(self):
        await self.e['db'].close()
        self.temp.cleanup()

    async def test_recurring_no_duplicate(self):
        e = self.e
        rid = await e['execute']("INSERT INTO recurring(user_id,kind,amount,category,day) VALUES(1,'expense',10,'Тест',1)")
        results = await asyncio.gather(*[e['apply_recurring'](rid) for _ in range(8)])
        self.assertEqual(sum(r is not None for r in results), 1)
        self.assertEqual(await e['fetchone']('SELECT COUNT(*) FROM transactions'), (1,))

    async def test_recurring_rollback(self):
        e = self.e
        rid = await e['execute']("INSERT INTO recurring(user_id,kind,amount,category,day) VALUES(1,'expense',10,'Тест',1)")
        await e['execute']("CREATE TRIGGER fail_update BEFORE UPDATE ON recurring BEGIN SELECT RAISE(ABORT,'test failure'); END")
        with self.assertRaises(sqlite3.IntegrityError):
            await e['apply_recurring'](rid)
        self.assertEqual(await e['fetchone']('SELECT COUNT(*) FROM transactions'), (0,))
        self.assertEqual(await e['fetchone']('SELECT last_run FROM recurring'), (None,))
        await e['execute']('DROP TRIGGER fail_update')
        self.assertIsNotNone(await e['apply_recurring'](rid))

    async def test_savings_atomic_and_concurrent(self):
        e = self.e
        gid = await e['execute']("INSERT INTO savings(user_id,title,target,saved) VALUES(1,'Цель',100,0)")
        await e['change_saving'](FakeMessage(1,'10'), FakeState({'goal_id':gid,'mode':'add'}))
        await asyncio.gather(*[e['change_saving'](FakeMessage(1,'7'), FakeState({'goal_id':gid,'mode':'take'})) for _ in range(2)])
        self.assertEqual(await e['fetchone']('SELECT saved FROM savings'), (3.0,))
        self.assertEqual(await e['fetchone']('SELECT SUM(amount) FROM transactions'), (3.0,))
        await e['execute']("CREATE TRIGGER fail_insert BEFORE INSERT ON transactions BEGIN SELECT RAISE(ABORT,'test failure'); END")
        with self.assertRaises(sqlite3.IntegrityError):
            await e['change_saving'](FakeMessage(1,'5'), FakeState({'goal_id':gid,'mode':'add'}))
        self.assertEqual(await e['fetchone']('SELECT saved FROM savings'), (3.0,))

    async def test_conversion_and_rollback(self):
        e = self.e
        await e['add_tx'](1,'income',100,'Зарплата')
        await e['execute']("INSERT INTO budgets(user_id,category,amount) VALUES(1,'Еда',0.01)")
        with self.assertRaises(ValueError):
            await e['change_currency_data'](1,0.1)
        self.assertEqual(await e['fetchone']('SELECT amount FROM transactions'), (100.0,))
        self.assertEqual(await e['fetchone']('SELECT amount FROM budgets'), (0.01,))
        await e['change_currency_data'](1,2)
        self.assertEqual(await e['fetchone']('SELECT amount FROM transactions'), (200.0,))
        self.assertEqual(await e['fetchone']('SELECT amount FROM budgets'), (0.02,))

    async def test_six_operations(self):
        e = self.e
        gid = await e['execute']("INSERT INTO savings(user_id,title,target,saved) VALUES(1,'Цель',10000,0)")
        for kind, amount, cat, expected in [('income',20000,'Зарплата',20000),('expense',1200,'Продукты',18800),('expense',500,'Транспорт',18300),('expense',300,'Кофе',18000)]:
            await e['add_tx'](1,kind,amount,cat)
            free = (await e['get_balance'](1))[3]
            self.assertEqual(free,expected)
            print(f"CONTROL {cat}: {free:.2f}")
        for mode, amount, expected, saved in [('add','3000',15000,3000),('take','500',15500,2500)]:
            msg = FakeMessage(1,amount)
            await e['change_saving'](msg,FakeState({'goal_id':gid,'mode':mode}))
            free = (await e['get_balance'](1))[3]
            self.assertEqual(free,expected)
            self.assertEqual(await e['fetchone']('SELECT saved FROM savings'),(saved,))
            print(f"CONTROL {mode}: {free:.2f}; saved={saved:.2f}; {msg.answers[-1]}")
        self.assertEqual(await e['fetchone']('SELECT COUNT(*) FROM transactions'),(6,))
        data = await e['collect_data'](1,'month')
        self.assertEqual((data['income'], data['expense'], data['free'], data['saved_total']),
                         (20000,2000,15500,2500))
        self.assertEqual(data['goals'][0]['saved'],2500)
        self.assertEqual(len(data['tx']),6)
        print("MINI APP DATA: income=20000; expense=2000; free=15500; saved=2500; history=6")

    async def test_currency_savings_rounding(self):
        e = self.e
        await e['add_tx'](1,'income',90,'Зарплата')
        gid = await e['execute']("INSERT INTO savings(user_id,title,target,saved) VALUES(1,'Цель',90,0)")
        for _ in range(2):
            await e['change_saving'](FakeMessage(1,'1.40'),FakeState({'goal_id':gid,'mode':'add'}))
        await e['change_currency_data'](1,Decimal(1)/Decimal(90))
        self.assertEqual(await e['fetchall']("SELECT amount FROM transactions WHERE kind='saving' ORDER BY id"),[(0.02,),(0.02,)])
        self.assertEqual(await e['fetchone']('SELECT saved FROM savings'),(0.04,))
        self.assertEqual(await e['get_balance'](1),(1.0,0.0,0.04,0.96))
        print("CURRENCY: 0.02 + 0.02 = 0.04; free=0.96")

    async def test_legacy_conversion_blocked(self):
        e = self.e
        await e['add_tx'](1,'income',90,'Зарплата')
        gid = await e['execute']("INSERT INTO savings(user_id,title,target,saved) VALUES(1,'Цель',90,2)")
        await e['add_tx'](1,'saving',1,'old',goal_id=gid)
        with self.assertRaises(ValueError):
            await e['change_currency_data'](1,2)
        self.assertEqual(await e['fetchone']('SELECT target,saved FROM savings'),(90.0,2.0))
        await e['execute']("UPDATE savings SET saved=1")
        await e['add_tx'](1,'saving',1,'unlinked')
        with self.assertRaises(ValueError):
            await e['change_currency_data'](1,2)
        self.assertEqual(await e['get_balance'](1),(90.0,0.0,2.0,88.0))

    async def test_budget_boundaries(self):
        e = self.e
        await e['execute']("INSERT INTO budgets(user_id,category,amount) VALUES(1,'Еда',5000)")
        for delta, total, status in [(4000,4000,'порог 80%'),(1000,5000,'достигнут'),(0.01,5000.01,'превышен')]:
            await e['add_tx'](1,'expense',delta,'Еда')
            msg = await e['budget_alert'](1,'Еда')
            self.assertIn(status,msg)
            self.assertEqual(budget_status(total,5000),status)
            data = await e['collect_data'](1,'month')
            self.assertEqual(data['budgets'][0]['status'],status)
            self.assertEqual(data['budgets'][0]['spent'],total)
            print(f"BUDGET {total}: {msg.strip()}")
            print(f"MINI APP DATA budget: {data['budgets'][0]}")

    async def test_backup(self):
        e = self.e
        await e['add_tx'](1, 'income', 42, 'backup')
        path = await e['backup_db']()
        self.assertIsNotNone(path)
        with closing(sqlite3.connect(path)) as restored:
            self.assertEqual(restored.execute('SELECT amount FROM transactions').fetchone(), (42.0,))
        await e['add_tx'](1, 'income', 8, 'backup2')
        self.assertEqual(await e['backup_db'](), path)
        with closing(sqlite3.connect(path)) as restored:
            self.assertEqual(restored.execute('SELECT SUM(amount) FROM transactions').fetchone(), (50.0,))

    async def test_transaction_isolation(self):
        e = self.e
        ready = asyncio.Event()
        async def fail():
            async with e['write_transaction']():
                await e['add_tx'](1,'income',50,'rollback')
                ready.set()
                await asyncio.sleep(0.01)
                raise ValueError('rollback')
        async def succeed():
            await ready.wait()
            await e['add_tx'](1,'income',30,'commit')
        result = await asyncio.gather(fail(),succeed(),return_exceptions=True)
        self.assertIsInstance(result[0],ValueError)
        self.assertEqual(await e['fetchall']('SELECT amount FROM transactions'), [(30.0,)])

if __name__ == '__main__':
    unittest.main(verbosity=2)
