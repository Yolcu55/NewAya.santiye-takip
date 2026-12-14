import getpass

from werkzeug.security import generate_password_hash

from models import init_db, db


def main():
    init_db()
    print("Veritabanı tabloları hazır.")

    with db() as con:
        admin_var = con.execute(
            "SELECT COUNT(*) FROM kullanici WHERE rol='yonetici'"
        ).fetchone()[0]
        if admin_var == 0:
            print("\n=== Yönetici Hesabı Oluştur ===")
            kullanici_adi = input("Kullanıcı adı [admin]: ").strip() or "admin"
            ad_soyad = input("Ad Soyad [Yönetici]: ").strip() or "Yönetici"
            sifre = getpass.getpass("Şifre (en az 6 karakter): ")
            if len(sifre) < 6:
                print("HATA: Şifre çok kısa.")
                return
            con.execute(
                "INSERT INTO kullanici (kullanici_adi, ad_soyad, sifre_hash, rol) "
                "VALUES (?,?,?,?)",
                (kullanici_adi, ad_soyad, generate_password_hash(sifre), "yonetici"),
            )
            print(f"Yönetici oluşturuldu: {kullanici_adi}")

        santiye_var = con.execute("SELECT COUNT(*) FROM santiye").fetchone()[0]
        if santiye_var == 0:
            con.execute(
                "INSERT INTO santiye (ad, aciklama) VALUES (?,?)",
                ("Merkez Şantiye", "Varsayılan şantiye"),
            )
            print("Örnek şantiye eklendi: Merkez Şantiye")

    print("\nKurulum tamamlandı. `python app.py` ile başlatın.")


if __name__ == "__main__":
    main()