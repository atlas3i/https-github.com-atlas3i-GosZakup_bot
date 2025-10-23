import sqlite3
import datetime

class Storage:
    def __init__(self, path: str):
        self.conn = sqlite3.connect(path, check_same_thread=False)
        self._init_db()

    def _init_db(self):
        cur = self.conn.cursor()
        cur.execute('CREATE TABLE IF NOT EXISTS seen (id TEXT PRIMARY KEY, title TEXT, url TEXT, ts INTEGER)')
        cur.execute('CREATE TABLE IF NOT EXISTS hits (id TEXT PRIMARY KEY, title TEXT, url TEXT, keyword TEXT, ts INTEGER)')
        self.conn.commit()

    def mark_seen(self, item_id: str, title: str, url: str):
        self.conn.execute('INSERT OR IGNORE INTO seen VALUES (?, ?, ?, ?)', (item_id, title, url, int(datetime.datetime.now().timestamp())))
        self.conn.commit()

    def is_seen(self, item_id: str) -> bool:
        return self.conn.execute('SELECT 1 FROM seen WHERE id=?', (item_id,)).fetchone() is not None

    def add_hit(self, item_id: str, title: str, url: str, keyword: str):
        self.conn.execute('INSERT OR IGNORE INTO hits VALUES (?, ?, ?, ?, ?)', (item_id, title, url, keyword, int(datetime.datetime.now().timestamp())))
        self.conn.commit()

    def last_hits(self, limit=20):
        return self.conn.execute('SELECT id, title, url, keyword, ts FROM hits ORDER BY ts DESC LIMIT ?', (limit,)).fetchall()
