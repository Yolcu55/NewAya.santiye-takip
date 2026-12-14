import os
import sqlite3

DB_URL = os.environ.get("DATABASE_URL")
DB_PATH = os.environ.get("DATABASE_PATH", "santiye_v2.db")


def db():
    """Veritabanı bağlantısı döndürür.
    DATABASE_URL varsa PostgreSQL, yoksa SQLite kullanır."""
    if DB_URL:
        import psycopg2
        import psycopg2.extras
        con = psycopg2.connect(DB_URL)
        con.autocommit = False
        # Row factory: dict gibi erişim için
        class Baglanti:
            def __init__(self, con):
                self._con = con
                self._cur = con.cursor(cursor_factory=psycopg2.extras.RealDictCursor)
            def execute(self, sql, params=None):
                # SQLite'taki ? yerine PostgreSQL'de %s kullanılır
                sql_pg = sql.replace("?", "%s")
                self._cur.execute(sql_pg, params or ())
                return self._cur
            def commit(self):
                self._con.commit()
            def close(self):
                self._cur.close()
                self._con.close()
            def __enter__(self):
                return self
            def __exit__(self, *args):
                try:
                    self._con.commit()
                except Exception:
                    self._con.rollback()
                self.close()
        return Baglanti(con)
    else:
        con = sqlite3.connect(DB_PATH)
        con.row_factory = sqlite3.Row
        con.execute("PRAGMA foreign_keys = ON")
        return con


def init_db():
    with db() as con:
        # Tabloları oluştur (SQLite ve PostgreSQL uyumlu)
        con.execute("""
            CREATE TABLE IF NOT EXISTS santiye (
                id SERIAL PRIMARY KEY,
                ad TEXT NOT NULL UNIQUE,
                aciklama TEXT,
                aktif INTEGER NOT NULL DEFAULT 1,
                olusturma TEXT DEFAULT CURRENT_TIMESTAMP
            )
        """)
        con.execute("""
            CREATE TABLE IF NOT EXISTS kullanici (
                id SERIAL PRIMARY KEY,
                kullanici_adi TEXT NOT NULL UNIQUE,
                ad_soyad TEXT NOT NULL,
                sifre_hash TEXT NOT NULL,
                rol TEXT NOT NULL DEFAULT 'kullanici',
                aktif INTEGER NOT NULL DEFAULT 1,
                olusturma TEXT DEFAULT CURRENT_TIMESTAMP
            )
        """)
        con.execute("""
            CREATE TABLE IF NOT EXISTS kullanici_santiye (
                kullanici_id INTEGER NOT NULL,
                santiye_id INTEGER NOT NULL,
                PRIMARY KEY (kullanici_id, santiye_id),
                FOREIGN KEY (kullanici_id) REFERENCES kullanici(id) ON DELETE CASCADE,
                FOREIGN KEY (santiye_id) REFERENCES santiye(id) ON DELETE CASCADE
            )
        """)
        con.execute("""
            CREATE TABLE IF NOT EXISTS kayitlar (
                id SERIAL PRIMARY KEY,
                tarih TEXT NOT NULL,
                santiye_id INTEGER NOT NULL,
                firma TEXT NOT NULL,
                yapilan_is TEXT NOT NULL,
                malzemeler TEXT,
                calisanlar TEXT,
                aciklama TEXT,
                kullanici_id INTEGER,
                olusturma_zamani TEXT DEFAULT CURRENT_TIMESTAMP,
                FOREIGN KEY (santiye_id) REFERENCES santiye(id) ON DELETE RESTRICT,
                FOREIGN KEY (kullanici_id) REFERENCES kullanici(id) ON DELETE SET NULL
            )
        """)
        con.execute("CREATE INDEX IF NOT EXISTS idx_kayit_tarih ON kayitlar(tarih)")
        con.execute("CREATE INDEX IF NOT EXISTS idx_kayit_santiye ON kayitlar(santiye_id)")