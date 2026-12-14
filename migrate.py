import os
import sqlite3
import sys

from models import init_db, db


def migrate(old_db_path: str, hedef_santiye_adi="Merkez Şantiye"):
    if not os.path.exists(old_db_path):
        print(f"HATA: {old_db_path} bulunamadı.")
        return

    old = sqlite3.connect(old_db_path)
    old.row_factory = sqlite3.Row

    try:
        eski_kayitlar = old.execute("SELECT * FROM kayitlar").fetchall()
    except sqlite3.OperationalError as e:
        print(f"HATA: Eski tablo okunamadı ({e}).")
        old.close()
        return

    init_db()

    with db() as con:
        santiye = con.execute(
            "SELECT id FROM santiye WHERE ad=?", (hedef_santiye_adi,)
        ).fetchone()
        if not santiye:
            cur = con.execute(
                "INSERT INTO santiye (ad, aciklama) VALUES (?,?)",
                (hedef_santiye_adi, "Migrasyon ile oluşturuldu"),
            )
            santiye_id = cur.lastrowid
            print(f"Şantiye oluşturuldu: {hedef_santiye_adi} (id={santiye_id})")
        else:
            santiye_id = santiye["id"]

        eklenen = 0
        atlanan = 0
        for r in eski_kayitlar:
            var = con.execute(
                "SELECT 1 FROM kayitlar WHERE tarih=? AND firma=? AND yapilan_is=?",
                (r["tarih"], r["firma"], r["yapilan_is"]),
            ).fetchone()
            if var:
                atlanan += 1
                continue
            olusturma = None
            try:
                olusturma = r["olusturma_zamani"]
            except (IndexError, KeyError):
                pass
            con.execute(
                "INSERT INTO kayitlar "
                "(tarih, santiye_id, firma, yapilan_is, malzemeler, calisanlar, aciklama, olusturma_zamani) "
                "VALUES (?,?,?,?,?,?,?,?)",
                (r["tarih"], santiye_id, r["firma"], r["yapilan_is"],
                 r["malzemeler"], r["calisanlar"], r["aciklama"], olusturma),
            )
            eklenen += 1

    old.close()
    print(f"\nTamamlandı: {eklenen} kayıt taşındı, {atlanan} kayıt zaten mevcuttu.")


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Kullanım: python migrate.py eski_santiye.db")
        sys.exit(1)
    migrate(sys.argv[1])