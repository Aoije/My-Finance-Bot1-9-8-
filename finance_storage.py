"""Сериализация доступа к общей SQLite-сессии и атомарные записи."""
import asyncio
from contextlib import asynccontextmanager


class DatabaseGate:
    def __init__(self):
        self.lock = asyncio.Lock()
        self.owner = None

    @asynccontextmanager
    async def access(self):
        if self.owner is asyncio.current_task():
            yield
        else:
            async with self.lock:
                yield

    @asynccontextmanager
    async def transaction(self, db):
        if self.owner is asyncio.current_task():
            yield
            return
        async with self.lock:
            self.owner = asyncio.current_task()
            try:
                async with db.execute('BEGIN IMMEDIATE'):
                    pass
                yield
                await db.commit()
            except BaseException:
                await db.rollback()
                raise
            finally:
                self.owner = None

    async def fetchall(self, db, sql, params=()):
        async with self.access():
            async with db.execute(sql, params) as cur:
                return await cur.fetchall()

    async def fetchone(self, db, sql, params=()):
        async with self.access():
            async with db.execute(sql, params) as cur:
                return await cur.fetchone()

    async def execute(self, db, sql, params=()):
        async with self.transaction(db):
            async with db.execute(sql, params) as cur:
                return cur.lastrowid
