import os
import sqlite3

DB_PATH = os.environ.get("DATABASE_PATH", "santiye_v2.db")


def db():
    con = sqlite3.connect(DB_PATH)
    con.row_factory = sqlite3.Row
    con.execute("PRAGMA foreign_keys = ON")
    return con


def init_db():
    with db() as con:
        con.executescript("""
        CREATE TABLE IF NOT EXISTS santiye (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            ad TEXT NOT NULL UNIQUE,
            aciklama TEXT,
            aktif INTEGER NOT NULL DEFAULT 1,
            olusturma TEXT DEFAULT CURRENT_TIMESTAMP
        );

        CREATE TABLE IF NOT EXISTS kullanici (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            kullanici_adi TEXT NOT NULL UNIQUE,
            ad_soyad TEXT NOT NULL,
            sifre_hash TEXT NOT NULL,
            rol TEXT NOT NULL DEFAULT 'kullanici',
            aktif INTEGER NOT NULL DEFAULT 1,
            olusturma TEXT DEFAULT CURRENT_TIMESTAMP
        );

        CREATE TABLE IF NOT EXISTS kullanici_santiye (
            kullanici_id INTEGER NOT NULL,
            santiye_id INTEGER NOT NULL,
            PRIMARY KEY (kullanici_id, santiye_id),
            FOREIGN KEY (kullanici_id) REFERENCES kullanici(id) ON DELETE CASCADE,
            FOREIGN KEY (santiye_id) REFERENCES santiye(id) ON DELETE CASCADE
        );

        CREATE TABLE IF NOT EXISTS kayitlar (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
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
        );

        CREATE INDEX IF NOT EXISTS idx_kayit_tarih ON kayitlar(tarih);
        CREATE INDEX IF NOT EXISTS idx_kayit_santiye ON kayitlar(santiye_id);
        """)