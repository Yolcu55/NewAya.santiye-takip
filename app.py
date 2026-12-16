import io
import os
from datetime import date
from functools import wraps

from flask import (Flask, abort, flash, redirect, render_template, request,
                   send_file, url_for)
from flask_login import (LoginManager, UserMixin, current_user, login_required,
                         login_user, logout_user)
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from werkzeug.security import check_password_hash, generate_password_hash

from models import db, init_db

app = Flask(__name__)
app.config["SECRET_KEY"] = os.environ.get("SECRET_KEY", "dev-anahtar-degistir")
login_manager = LoginManager(app)
login_manager.login_view = "login"
login_manager.login_message = "Bu sayfayı görmek için giriş yapın."


class User(UserMixin):
    def __init__(self, row):
        self.id = str(row["id"])
        self.kullanici_adi = row["kullanici_adi"]
        self.ad_soyad = row["ad_soyad"]
        self.rol = row["rol"]
        self.aktif = bool(row["aktif"])

    @property
    def is_yonetici(self):
        return self.rol == "yonetici"

    def santiye_ids(self):
        with db() as con:
            if self.is_yonetici:
                return [r["id"] for r in con.execute("SELECT id FROM santiye").fetchall()]
            return [r["santiye_id"] for r in con.execute(
                "SELECT santiye_id FROM kullanici_santiye WHERE kullanici_id=?",
                (self.id,)
            ).fetchall()]


@login_manager.user_loader
def load_user(uid):
    with db() as con:
        row = con.execute(
            "SELECT * FROM kullanici WHERE id=? AND aktif=1", (uid,)
        ).fetchone()
    return User(row) if row else None


def yonetici_gerekli(f):
    @wraps(f)
    def wrapper(*a, **kw):
        if not current_user.is_authenticated or not current_user.is_yonetici:
            abort(403)
        return f(*a, **kw)
    return wrapper


@app.route("/login", methods=["GET", "POST"])
def login():
    if request.method == "POST":
        kadi = request.form.get("kullanici_adi", "").strip()
        sifre = request.form.get("sifre", "")
        with db() as con:
            row = con.execute(
                "SELECT * FROM kullanici WHERE kullanici_adi=? AND aktif=1",
                (kadi,)
            ).fetchone()
        if row and check_password_hash(row["sifre_hash"], sifre):
            login_user(User(row))
            return redirect(url_for("index"))
        flash("Kullanıcı adı veya şifre hatalı.")
    return render_template("login.html")


@app.route("/logout")
@login_required
def logout():
    logout_user()
    flash("Çıkış yapıldı.")
    return redirect(url_for("login"))


@app.route("/")
@login_required
def index():
    q = request.args.get("q", "").strip()
    bas = request.args.get("bas", "").strip()
    son = request.args.get("son", "").strip()
    santiye_filter = request.args.get("santiye_id", "").strip()

    kullanilabilir_santiye = current_user.santiye_ids()
    if not kullanilabilir_santiye:
        flash("Henüz size atanmış bir şantiye yok. Yöneticinize başvurun.")
        return render_template("index.html", rows=[], santiye_list=[],
                               totals={"kayit": 0, "firma": 0, "santiye": 0},
                               q=q, bas=bas, son=son, santiye_filter=santiye_filter)

    placeholders = ",".join("?" * len(kullanilabilir_santiye))
    sql = (
        f"SELECT k.*, s.ad AS santiye_ad, u.ad_soyad AS kullanici_ad "
        f"FROM kayitlar k "
        f"LEFT JOIN santiye s ON s.id=k.santiye_id "
        f"LEFT JOIN kullanici u ON u.id=k.kullanici_id "
        f"WHERE k.santiye_id IN ({placeholders})"
    )
    args = list(kullanilabilir_santiye)

    if q:
        sql += " AND (k.firma LIKE ? OR k.yapilan_is LIKE ? OR k.calisanlar LIKE ? OR k.malzemeler LIKE ?)"
        args += [f"%{q}%"] * 4
    if bas:
        sql += " AND k.tarih >= ?"
        args.append(bas)
    if son:
        sql += " AND k.tarih <= ?"
        args.append(son)
    if santiye_filter and santiye_filter.isdigit() and int(santiye_filter) in kullanilabilir_santiye:
        sql += " AND k.santiye_id = ?"
        args.append(int(santiye_filter))

    sql += " ORDER BY k.tarih DESC, k.id DESC"

    with db() as con:
        rows = con.execute(sql, args).fetchall()
        santiye_list = con.execute(
            f"SELECT * FROM santiye WHERE id IN ({placeholders}) ORDER BY ad",
            kullanilabilir_santiye,
        ).fetchall()
        firma_sayisi = len({r["firma"] for r in rows})

    totals = {"kayit": len(rows), "firma": firma_sayisi, "santiye": len(santiye_list)}
    return render_template("index.html", rows=rows, santiye_list=santiye_list,
                           totals=totals, q=q, bas=bas, son=son,
                           santiye_filter=santiye_filter)


def _kullanici_santiye_kontrol(santiye_id):
    if int(santiye_id) not in current_user.santiye_ids():
        abort(403)


def _form_verisi():
    adlar = request.form.getlist("malzeme_ad")
    miktarlar = request.form.getlist("malzeme_miktar")
    birimler = request.form.getlist("malzeme_birim")
    malzeme_satirlari = []
    for i in range(len(adlar)):
        ad = (adlar[i] or "").strip()
        miktar = (miktarlar[i] if i < len(miktarlar) else "").strip()
        birim = (birimler[i] if i < len(birimler) else "").strip()
        if ad:
            malzeme_satirlari.append(f"{ad} | {miktar} | {birim}")
    malzemeler = "\n".join(malzeme_satirlari)

    calisanlar_liste = request.form.getlist("calisan")
    calisanlar = "\n".join([c.strip() for c in calisanlar_liste if c.strip()])

    return {
        "tarih": request.form.get("tarih", "").strip(),
        "santiye_id": request.form.get("santiye_id", "").strip(),
        "firma": request.form.get("firma", "").strip(),
        "yapilan_is": request.form.get("yapilan_is", "").strip(),
        "malzemeler": malzemeler,
        "calisanlar": calisanlar,
        "aciklama": request.form.get("aciklama", "").strip(),
    }


def _santiye_kayitlari():
    ids = current_user.santiye_ids()
    if not ids:
        return []
    ph = ",".join("?" * len(ids))
    with db() as con:
        return con.execute(
            f"SELECT * FROM santiye WHERE id IN ({ph}) ORDER BY ad", ids
        ).fetchall()


@app.route("/yeni", methods=["GET", "POST"])
@login_required
def yeni():
    santiye_list = [dict(r) for r in _santiye_kayitlari()]
    if not santiye_list:
        flash("Size atanmış şantiye yok.")
        return redirect(url_for("index"))

    if request.method == "POST":
        data = _form_verisi()
        if (not data["tarih"] or not data["firma"]
                or not data["yapilan_is"] or not data["santiye_id"]):
            flash("Tarih, şantiye, firma ve yapılan iş zorunludur.")
        else:
            _kullanici_santiye_kontrol(data["santiye_id"])
            with db() as con:
                con.execute(
                    "INSERT INTO kayitlar "
                    "(tarih,santiye_id,firma,yapilan_is,malzemeler,calisanlar,aciklama,kullanici_id) "
                    "VALUES (?,?,?,?,?,?,?,?)",
                    (data["tarih"], data["santiye_id"], data["firma"],
                     data["yapilan_is"], data["malzemeler"], data["calisanlar"],
                     data["aciklama"], current_user.id),
                )
            flash("Kayıt eklendi.")
            return redirect(url_for("index"))

    return render_template("kayit_form.html", kayit=None,
                           santiye_list=santiye_list,
                           bugun=date.today().isoformat())


@app.route("/duzenle/<int:kayit_id>", methods=["GET", "POST"])
@login_required
def duzenle(kayit_id):
    with db() as con:
        kayit = con.execute(
            "SELECT * FROM kayitlar WHERE id=?", (kayit_id,)
        ).fetchone()
    if not kayit:
        abort(404)
    _kullanici_santiye_kontrol(kayit["santiye_id"])

    santiye_list = [dict(r) for r in _santiye_kayitlari()]

    if request.method == "POST":
        data = _form_verisi()
        if (not data["tarih"] or not data["firma"]
                or not data["yapilan_is"] or not data["santiye_id"]):
            flash("Zorunlu alanları doldurun.")
        else:
            _kullanici_santiye_kontrol(data["santiye_id"])
            with db() as con:
                con.execute(
                    "UPDATE kayitlar SET tarih=?,santiye_id=?,firma=?,"
                    "yapilan_is=?,malzemeler=?,calisanlar=?,aciklama=? WHERE id=?",
                    (data["tarih"], data["santiye_id"], data["firma"],
                     data["yapilan_is"], data["malzemeler"], data["calisanlar"],
                     data["aciklama"], kayit_id),
                )
            flash("Kayıt güncellendi.")
            return redirect(url_for("index"))

    return render_template("kayit_form.html", kayit=kayit,
                           santiye_list=santiye_list,
                           bugun=date.today().isoformat())


@app.route("/sil/<int:kayit_id>")
@login_required
def sil(kayit_id):
    with db() as con:
        kayit = con.execute(
            "SELECT santiye_id FROM kayitlar WHERE id=?", (kayit_id,)
        ).fetchone()
        if not kayit:
            abort(404)
        _kullanici_santiye_kontrol(kayit["santiye_id"])
        con.execute("DELETE FROM kayitlar WHERE id=?", (kayit_id,))
    flash("Kayıt silindi.")
    return redirect(url_for("index"))


@app.route("/santiye")
@login_required
@yonetici_gerekli
def santiye_list():
    with db() as con:
        rows = con.execute("""
            SELECT s.id, s.ad, s.aciklama, s.aktif,
                   STRING_AGG(k.ad_soyad, ', ') AS personeller
            FROM santiye s
            LEFT JOIN kullanici_santiye ks ON ks.santiye_id = s.id
            LEFT JOIN kullanici k ON k.id = ks.kullanici_id
            GROUP BY s.id, s.ad, s.aciklama, s.aktif
            ORDER BY s.ad
        """).fetchall()
    return render_template("santiye_list.html", rows=rows)


@app.route("/santiye/yeni", methods=["GET", "POST"])
@login_required
@yonetici_gerekli
def santiye_yeni():
    if request.method == "POST":
        ad = request.form.get("ad", "").strip()
        aciklama = request.form.get("aciklama", "").strip()
        if not ad:
            flash("Şantiye adı zorunlu.")
        else:
            try:
                with db() as con:
                    con.execute(
                        "INSERT INTO santiye (ad,aciklama) VALUES (?,?)",
                        (ad, aciklama),
                    )
                flash("Şantiye eklendi.")
                return redirect(url_for("santiye_list"))
            except Exception:
                flash("Bu isimde şantiye zaten var.")
    return render_template("santiye_form.html", santiye=None)


@app.route("/santiye/duzenle/<int:sid>", methods=["GET", "POST"])
@login_required
@yonetici_gerekli
def santiye_duzenle(sid):
    with db() as con:
        row = con.execute(
            "SELECT * FROM santiye WHERE id=?", (sid,)
        ).fetchone()
    if not row:
        abort(404)
    if request.method == "POST":
        ad = request.form.get("ad", "").strip()
        aciklama = request.form.get("aciklama", "").strip()
        aktif = 1 if request.form.get("aktif") else 0
        if not ad:
            flash("Ad zorunlu.")
        else:
            with db() as con:
                con.execute(
                    "UPDATE santiye SET ad=?,aciklama=?,aktif=? WHERE id=?",
                    (ad, aciklama, aktif, sid),
                )
            flash("Güncellendi.")
            return redirect(url_for("santiye_list"))
    return render_template("santiye_form.html", santiye=row)


@app.route("/santiye/sil/<int:sid>")
@login_required
@yonetici_gerekli
def santiye_sil(sid):
    with db() as con:
        kullanim = con.execute(
            "SELECT COUNT(*) FROM kayitlar WHERE santiye_id=?", (sid,)
        ).fetchone()[0]
        if kullanim:
            flash("Bu şantiyeye bağlı kayıtlar var, silinemez.")
        else:
            con.execute("DELETE FROM santiye WHERE id=?", (sid,))
            flash("Şantiye silindi.")
    return redirect(url_for("santiye_list"))

@app.route("/santiye/personel/<int:sid>", methods=["GET", "POST"])
@login_required
@yonetici_gerekli
def santiye_personel(sid):
    with db() as con:
        santiye = con.execute("SELECT * FROM santiye WHERE id=?", (sid,)).fetchone()
        if not santiye:
            abort(404)

        if request.method == "POST":
            secili_kullanicilar = request.form.getlist("kullanici_id")
            con.execute("DELETE FROM kullanici_santiye WHERE santiye_id=?", (sid,))
            for uid in secili_kullanicilar:
                con.execute(
                    "INSERT INTO kullanici_santiye (kullanici_id, santiye_id) VALUES (?,?)",
                    (uid, sid),
                )
            flash("Şantiye personel atamaları güncellendi.")
            return redirect(url_for("santiye_list"))

        kullanicilar = con.execute(
            "SELECT * FROM kullanici ORDER BY ad_soyad"
        ).fetchall()
        mevcut_atamalar = [
            r["kullanici_id"]
            for r in con.execute(
                "SELECT kullanici_id FROM kullanici_santiye WHERE santiye_id=?",
                (sid,),
            ).fetchall()
        ]

    return render_template(
        "santiye_personel.html",
        santiye=santiye,
        kullanicilar=kullanicilar,
        secili=mevcut_atamalar,
    )


@app.route("/kullanicilar", methods=["GET", "POST"])
@login_required
@yonetici_gerekli
def kullanici_list():
    if request.method == "POST":
        return kullanici_yeni() 
    with db() as con:
        rows = con.execute("""
            SELECT u.*, STRING_AGG(s.ad, ', ') AS santiyeler
            FROM kullanici u
            LEFT JOIN kullanici_santiye ks ON ks.kullanici_id = u.id
            LEFT JOIN santiye s ON s.id = ks.santiye_id
            GROUP BY u.id ORDER BY u.ad_soyad
        """).fetchall()
    return render_template("kullanici_list.html", rows=rows)


@app.route("/kullanicilar/yeni", methods=["GET", "POST"])
@login_required
@yonetici_gerekli
def kullanici_yeni():
    with db() as con:
        santiyeler = con.execute("SELECT * FROM santiye ORDER BY ad").fetchall()
    if request.method == "POST":
        kadi = request.form.get("kullanici_adi", "").strip()
        ad = request.form.get("ad_soyad", "").strip()
        sifre = request.form.get("sifre", "")
        rol = request.form.get("rol", "kullanici")
        secili = request.form.getlist("santiye_id")
        if not kadi or not ad or len(sifre) < 6:
            flash("Kullanıcı adı, ad soyad ve en az 6 karakterlik şifre zorunludur.")
        elif rol not in ("yonetici", "kullanici"):
            flash("Geçersiz rol.")
        else:
            try:
                with db() as con:
                    cur = con.execute(
                        "INSERT INTO kullanici "
                        "(kullanici_adi,ad_soyad,sifre_hash,rol) VALUES (?,?,?,?)",
                        (kadi, ad, generate_password_hash(sifre), rol),
                    )
                    uid = cur.lastrowid
                    for sid in secili:
                        con.execute(
                            "INSERT INTO kullanici_santiye "
                            "(kullanici_id,santiye_id) VALUES (?,?)",
                            (uid, int(sid)),
                        )
                flash("Kullanıcı eklendi.")
                return redirect(url_for("kullanici_list"))
            except Exception:
                flash("Bu kullanıcı adı zaten kayıtlı.")
    return render_template("kullanici_form.html", kullanici=None,
                           santiyeler=santiyeler, secili=[])


@app.route("/kullanicilar/duzenle/<int:uid>", methods=["GET", "POST"])
@login_required
@yonetici_gerekli
def kullanici_duzenle(uid):
    with db() as con:
        kayit = con.execute(
            "SELECT * FROM kullanici WHERE id=?", (uid,)
        ).fetchone()
        if not kayit:
            abort(404)
        santiyeler = con.execute("SELECT * FROM santiye ORDER BY ad").fetchall()
        secili = [r["santiye_id"] for r in con.execute(
            "SELECT santiye_id FROM kullanici_santiye WHERE kullanici_id=?",
            (uid,)
        ).fetchall()]

    if request.method == "POST":
        ad = request.form.get("ad_soyad", "").strip()
        rol = request.form.get("rol", "kullanici")
        aktif = 1 if request.form.get("aktif") else 0
        sifre = request.form.get("sifre", "").strip()
        secili = request.form.getlist("santiye_id")
        if not ad:
            flash("Ad soyad zorunlu.")
        else:
            with db() as con:
                if sifre:
                    con.execute(
                        "UPDATE kullanici SET ad_soyad=?,rol=?,aktif=?,sifre_hash=? WHERE id=?",
                        (ad, rol, aktif, generate_password_hash(sifre), uid),
                    )
                else:
                    con.execute(
                        "UPDATE kullanici SET ad_soyad=?,rol=?,aktif=? WHERE id=?",
                        (ad, rol, aktif, uid),
                    )
                con.execute(
                    "DELETE FROM kullanici_santiye WHERE kullanici_id=?", (uid,)
                )
                for sid in secili:
                    con.execute(
                        "INSERT INTO kullanici_santiye "
                        "(kullanici_id,santiye_id) VALUES (?,?)",
                        (uid, int(sid)),
                    )
            flash("Kullanıcı güncellendi.")
            return redirect(url_for("kullanici_list"))

    return render_template("kullanici_form.html", kullanici=kayit,
                           santiyeler=santiyeler,
                           secili=[int(x) for x in secili])


@app.route("/kullanicilar/sil/<int:uid>")
@login_required
@yonetici_gerekli
def kullanici_sil(uid):
    if str(uid) == current_user.id:
        flash("Kendi hesabınızı silemezsiniz.")
        return redirect(url_for("kullanici_list"))
    with db() as con:
        con.execute("DELETE FROM kullanici WHERE id=?", (uid,))
    flash("Kullanıcı silindi.")
    return redirect(url_for("kullanici_list"))


@app.route("/rapor", methods=["GET", "POST"])
@login_required
def rapor():
    if request.method == "POST":
        bas = request.form.get("bas", "").strip()
        son = request.form.get("son", "").strip()
        firma = request.form.get("firma", "").strip()
        santiye_id = request.form.get("santiye_id", "").strip()

        ids = current_user.santiye_ids()
        if not ids:
            flash("Rapor için yetkili olduğunuz şantiye yok.")
            return redirect(url_for("rapor"))

        ph = ",".join("?" * len(ids))
        sql = (
            f"SELECT k.*, s.ad AS santiye_ad, u.ad_soyad AS kullanici_ad "
            f"FROM kayitlar k "
            f"LEFT JOIN santiye s ON s.id=k.santiye_id "
            f"LEFT JOIN kullanici u ON u.id=k.kullanici_id "
            f"WHERE k.santiye_id IN ({ph})"
        )
        args = list(ids)
        if bas:
            sql += " AND k.tarih>=?"
            args.append(bas)
        if son:
            sql += " AND k.tarih<=?"
            args.append(son)
        if firma:
            sql += " AND k.firma LIKE ?"
            args.append(f"%{firma}%")
        if santiye_id and santiye_id.isdigit() and int(santiye_id) in ids:
            sql += " AND k.santiye_id=?"
            args.append(int(santiye_id))
        sql += " ORDER BY k.tarih, s.ad, k.firma, k.id"

        with db() as con:
            rows = con.execute(sql, args).fetchall()

        wb = Workbook()

        # --- Sayfa 1: Ana Rapor ---
        ws = wb.active
        ws.title = "Şantiye Raporu"
        headers = ["Kayıt No", "Tarih", "Şantiye", "Firma", "Yapılan İş",
                   "Malzeme", "Miktar", "Birim", "Çalışanlar", "Açıklama",
                   "Girişi Yapan", "Oluşturma"]
        ws.append(headers)

        def malzemeleri_ayir(metin):
            """ 'Çimento | 20 | Torba\nDemir | 500 | Kg' -> liste """
            sonuc = []
            if not metin:
                return sonuc
            for satir in metin.split("\n"):
                satir = satir.strip()
                if not satir:
                    continue
                parcalar = [p.strip() for p in satir.split(" | ")]
                if len(parcalar) >= 3:
                    sonuc.append((parcalar[0], parcalar[1], parcalar[2]))
                elif len(parcalar) == 2:
                    sonuc.append((parcalar[0], parcalar[1], ""))
                else:
                    sonuc.append((parcalar[0], "", ""))
            return sonuc

        for r in rows:
            malzemeler = malzemeleri_ayir(r["malzemeler"])
            if malzemeler:
                # Birden fazla malzeme varsa her biri ayrı satır olur
                for m_ad, m_miktar, m_birim in malzemeler:
                    ws.append([
                        r["id"], r["tarih"], r["santiye_ad"], r["firma"],
                        r["yapilan_is"], m_ad, m_miktar, m_birim,
                        r["calisanlar"], r["aciklama"],
                        r["kullanici_ad"], r["olusturma_zamani"]
                    ])
            else:
                # Malzeme yoksa tek satır boş malzeme alanlarıyla
                ws.append([
                    r["id"], r["tarih"], r["santiye_ad"], r["firma"],
                    r["yapilan_is"], "", "", "",
                    r["calisanlar"], r["aciklama"],
                    r["kullanici_ad"], r["olusturma_zamani"]
                ])

        for cell in ws[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="18324B")
            cell.alignment = Alignment(horizontal="center", vertical="center")

        widths = [10, 12, 20, 22, 40, 22, 10, 10, 28, 30, 20, 20]
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w

        for row in ws.iter_rows(min_row=2):
            for c in row:
                c.alignment = Alignment(vertical="top", wrap_text=True)

        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions

                # --- Sayfa 2: Firma Özeti ---
        ws2 = wb.create_sheet("Firma Özeti")
        ws2.append(["Firma", "Kayıt Sayısı", "Toplam Gün", "Çalışan Kişi", "Farklı Malzeme", "İlk Tarih", "Son Tarih"])
        firma_ozet = {}
        for r in rows:
            f = r["firma"]
            if f not in firma_ozet:
                firma_ozet[f] = {
                    "sayi": 0, "gunler": set(), "calisanlar": set(),
                    "malzemeler": set(), "tarihler": []
                }
            firma_ozet[f]["sayi"] += 1
            firma_ozet[f]["gunler"].add(r["tarih"])
            firma_ozet[f]["tarihler"].append(r["tarih"])
            if r["calisanlar"]:
                for c in r["calisanlar"].split("\n"):
                    if c.strip():
                        firma_ozet[f]["calisanlar"].add(c.strip())
            if r["malzemeler"]:
                for satir in r["malzemeler"].split("\n"):
                    if " | " in satir:
                        m_ad = satir.split(" | ")[0].strip()
                        if m_ad:
                            firma_ozet[f]["malzemeler"].add(m_ad)
        for f, data in sorted(firma_ozet.items()):
            tarihler = sorted(data["tarihler"])
            ws2.append([
                f, data["sayi"], len(data["gunler"]),
                len(data["calisanlar"]), len(data["malzemeler"]),
                tarihler[0] if tarihler else "", tarihler[-1] if tarihler else ""
            ])
        for cell in ws2[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="18324B")
            cell.alignment = Alignment(horizontal="center", vertical="center")
        for col, w in zip("ABCDEFG", [30, 14, 14, 14, 16, 14, 14]):
            ws2.column_dimensions[col].width = w

        # --- Sayfa 3: Şantiye Özeti ---
        ws3 = wb.create_sheet("Şantiye Özeti")
        ws3.append(["Şantiye", "Kayıt Sayısı", "Toplam Gün", "Çalışan Kişi", "Farklı Firma", "Farklı Malzeme", "İlk Tarih", "Son Tarih"])
        santiye_ozet = {}
        for r in rows:
            s = r["santiye_ad"]
            if s not in santiye_ozet:
                santiye_ozet[s] = {
                    "sayi": 0, "gunler": set(), "calisanlar": set(),
                    "firmalar": set(), "malzemeler": set(), "tarihler": []
                }
            santiye_ozet[s]["sayi"] += 1
            santiye_ozet[s]["gunler"].add(r["tarih"])
            santiye_ozet[s]["tarihler"].append(r["tarih"])
            santiye_ozet[s]["firmalar"].add(r["firma"])
            if r["calisanlar"]:
                for c in r["calisanlar"].split("\n"):
                    if c.strip():
                        santiye_ozet[s]["calisanlar"].add(c.strip())
            if r["malzemeler"]:
                for satir in r["malzemeler"].split("\n"):
                    if " | " in satir:
                        m_ad = satir.split(" | ")[0].strip()
                        if m_ad:
                            santiye_ozet[s]["malzemeler"].add(m_ad)
        for s, data in sorted(santiye_ozet.items()):
            tarihler = sorted(data["tarihler"])
            ws3.append([
                s, data["sayi"], len(data["gunler"]),
                len(data["calisanlar"]), len(data["firmalar"]),
                len(data["malzemeler"]),
                tarihler[0] if tarihler else "", tarihler[-1] if tarihler else ""
            ])
        for cell in ws3[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="18324B")
            cell.alignment = Alignment(horizontal="center", vertical="center")
        for col, w in zip("ABCDEFGH", [30, 14, 14, 14, 14, 16, 14, 14]):
            ws3.column_dimensions[col].width = w

        
        # --- Sayfa 4: Malzeme Raporu (Şantiye bazlı) ---
        ws4 = wb.create_sheet("Malzeme Raporu")
        ws4.append(["Şantiye", "Malzeme", "Toplam Miktar", "Birim", "Kullanım Sayısı", "İlk Kullanım", "Son Kullanım"])

        malzeme_ozet = {}
        for r in rows:
            santiye_ad = r["santiye_ad"]
            if not r["malzemeler"]:
                continue
            for satir in r["malzemeler"].split("\n"):
                satir = satir.strip()
                if not satir:
                    continue
                parcalar = [p.strip() for p in satir.split(" | ")]
                if len(parcalar) >= 3:
                    m_ad, m_miktar, m_birim = parcalar[0], parcalar[1], parcalar[2]
                elif len(parcalar) == 2:
                    m_ad, m_miktar, m_birim = parcalar[0], parcalar[1], ""
                else:
                    m_ad, m_miktar, m_birim = parcalar[0], "", ""
                if not m_ad:
                    continue
                try:
                    miktar_sayi = float(m_miktar.replace(",", ".")) if m_miktar else 0
                except ValueError:
                    miktar_sayi = 0

                anahtar = (santiye_ad, m_ad, m_birim)
                if anahtar not in malzeme_ozet:
                    malzeme_ozet[anahtar] = {"toplam": 0, "sayi": 0, "tarihler": []}
                malzeme_ozet[anahtar]["toplam"] += miktar_sayi
                malzeme_ozet[anahtar]["sayi"] += 1
                malzeme_ozet[anahtar]["tarihler"].append(r["tarih"])

        sirali = sorted(malzeme_ozet.items(), key=lambda x: (x[0][0], x[0][1]))
        for (santiye_ad, m_ad, m_birim), data in sirali:
            tarihler = sorted(data["tarihler"])
            toplam = data["toplam"]
            toplam_goster = int(toplam) if toplam == int(toplam) else round(toplam, 2)
            ws4.append([
                santiye_ad, m_ad, toplam_goster, m_birim,
                data["sayi"], tarihler[0] if tarihler else "",
                tarihler[-1] if tarihler else ""
            ])

        for cell in ws4[1]:
            cell.font = Font(bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="18324B")
            cell.alignment = Alignment(horizontal="center", vertical="center")
        for col, w in zip("ABCDEFG", [25, 30, 15, 12, 15, 14, 14]):
            ws4.column_dimensions[col].width = w

        out = io.BytesIO()
        wb.save(out)
        out.seek(0)
        filename = f"santiye_raporu_{date.today().isoformat()}.xlsx"
        return send_file(
            out, as_attachment=True, download_name=filename,
            mimetype="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )

    ids = current_user.santiye_ids()
    with db() as con:
        if ids:
            ph = ",".join("?" * len(ids))
            santiyeler = con.execute(
                f"SELECT * FROM santiye WHERE id IN ({ph}) ORDER BY ad", ids
            ).fetchall()
        else:
            santiyeler = []
    return render_template("rapor.html", santiyeler=santiyeler)






# --- ACİL ŞİFRE SIFIRLAMA ---
@app.route("/acil-sifirla")
def acil_sifirla():
    with db() as con:
        # İlk yöneticiyi bul
        admin = con.execute("SELECT * FROM kullanici WHERE rol='yonetici' ORDER BY id LIMIT 1").fetchone()
        if admin:
            con.execute("UPDATE kullanici SET sifre_hash=? WHERE id=?", (generate_password_hash("admin123"), admin["id"]))
            con.commit()
            return f"✅ Şifre sıfırlandı! Kullanıcı adı: <b>{admin['kullanici_adi']}</b> / Şifre: <b>admin123</b> <br><a href='/login'>Giriş Yap</a>"
        else:
            # Hiç yönetici yoksa yeni oluştur
            con.execute("INSERT INTO kullanici (kullanici_adi, ad_soyad, sifre_hash, rol) VALUES (?,?,?,?)",
                        ("admin", "Yönetici", generate_password_hash("admin123"), "yonetici"))
            con.commit()
            return "✅ Yeni yönetici oluşturuldu! Kullanıcı adı: <b>admin</b> / Şifre: <b>admin123</b> <br><a href='/login'>Giriş Yap</a>"

init_db()
@app.route("/profil", methods=["GET", "POST"])
@login_required
def profil():
    if request.method == "POST":
        eski = request.form.get("eski_sifre", "")
        yeni = request.form.get("yeni_sifre", "")
        yeni2 = request.form.get("yeni_sifre2", "")

        with db() as con:
            row = con.execute("SELECT sifre_hash FROM kullanici WHERE id=?", (current_user.id,)).fetchone()

        if not row:
            flash("Kullanıcı bulunamadı.")
        elif not check_password_hash(row["sifre_hash"], eski):
            flash("Mevcut şifreniz hatalı.")
        elif len(yeni) < 6:
            flash("Yeni şifre en az 6 karakter olmalı.")
        elif yeni == eski:
            flash("Yeni şifre, mevcut şifrenizle aynı olamaz.")
        elif yeni != yeni2:
            flash("Yeni şifreler uyuşmuyor.")
        else:
            with db() as con:
                con.execute("UPDATE kullanici SET sifre_hash=? WHERE id=?", (generate_password_hash(yeni), current_user.id))
            flash("Şifreniz başarıyla güncellendi.")
            return redirect(url_for("index"))

    return render_template("profil.html")


@app.route("/setup", methods=["GET", "POST"])
def setup():
    from werkzeug.security import generate_password_hash
    with db() as con:
        sayi = con.execute("SELECT COUNT(*) FROM kullanici").fetchone()[0]
        if sayi > 0:
            flash("Kurulum zaten yapılmış. Giriş yapabilirsiniz.")
            return redirect(url_for("login"))

    if request.method == "POST":
        kadi = request.form.get("kullanici_adi", "").strip()
        ad = request.form.get("ad_soyad", "").strip()
        sifre = request.form.get("sifre", "")
        if not kadi or not ad or len(sifre) < 6:
            flash("Kullanıcı adı, ad soyad ve en az 6 karakterlik şifre zorunludur.")
        else:
            with db() as con:
                con.execute(
                    "INSERT INTO kullanici (kullanici_adi, ad_soyad, sifre_hash, rol) VALUES (?,?,?,?)",
                    (kadi, ad, generate_password_hash(sifre), "yonetici"),
                )
            flash("Yönetici hesabı oluşturuldu! Şimdi giriş yapabilirsiniz.")
            return redirect(url_for("login"))
    return render_template("setup.html")


@app.route("/teshis")
def teshis():
    import os
    from werkzeug.security import generate_password_hash
    url_var = "VAR" if os.environ.get("DATABASE_URL") else "YOK"
    try:
        with db() as con:
            rows = con.execute("SELECT kullanici_adi, rol FROM kullanici").fetchall()
            kullanicilar = [dict(r) for r in rows]
            # Geçici olarak kullanıcı yoksa veya her durumda admin adında bir yönetici oluştur/sıfırla
            con.execute("DELETE FROM kullanici WHERE kullanici_adi=?", ("admin",))
            con.execute("INSERT INTO kullanici (kullanici_adi, ad_soyad, sifre_hash, rol) VALUES (?,?,?,?)",
                        ("admin", "Yunus Uran", generate_password_hash("Yunus2026!"), "yonetici"))
            con.commit()
        return f"""
        <h2>Teşhis Sonucu</h2>
        <p><b>DATABASE_URL:</b> {url_var}</p>
        <p><b>Önceki Kullanıcılar:</b> {kullanicilar}</p>
        <hr>
        <p style='color:green'><b>✅ Yönetici hazırlandı!</b></p>
        <p>Kullanıcı Adı: <b>admin</b><br>Şifre: <b>Yunus2026!</b></p>
        <p><a href='/login'>Giriş Sayfasına Git</a></p>
        """
    except Exception as e:
        return f"<h2>HATA OLUŞTU</h2><p><b>DATABASE_URL:</b> {url_var}</p><p>{str(e)}</p>"


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 5000)), debug=False)
    














