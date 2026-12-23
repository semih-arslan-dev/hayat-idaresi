# -*- coding: utf-8 -*-
"""
Hayat İdaresi 2 - şirket çalışanları için son tarih ve vade takibi.

- Resmi tarihler (KDV, muhtasar, SGK, Ba-Bs, e-Defter, geçici vergi) hazır vergi takvimiyle.
- Sözleşme, lisans, poliçe, ruhsat, belge yenilemeleri.
- Cari ödemeler, tahsilatlar, çek/senet vadeleri, kredi taksitleri (nakit akışı raporu).
- Araç / ekipman muayene, bakım, kalibrasyon, garanti; personel belgeleri (sağlık raporu, İSG eğitimi...).
- Tepsi simgesinden hatırlatır, Excel'den toplu aktarır, Excel'e verir.
Hiçbir şey internete gönderilmez. Veriler: %LOCALAPPDATA%\\HayatIdaresi\\hayat.db
Yalnızca Python standart kütüphanesi kullanılır.
"""
import os
import re
import sys
import json
import time
import shutil
import sqlite3
import secrets
import hashlib
import zipfile
import calendar
import threading
import subprocess
import urllib.parse
import urllib.request
from io import BytesIO
from datetime import datetime, date, timedelta
from http.server import ThreadingHTTPServer, BaseHTTPRequestHandler
from xml.sax.saxutils import escape as xml_escape
import ctypes
from ctypes import wintypes as W

APP_NAME = "Hayat İdaresi"
APP_ID = "HayatIdaresi"
VERSION = "2.0.2"
APP_DIR = os.environ.get("HAYAT_DIR") or os.path.join(os.environ.get("LOCALAPPDATA") or os.path.expanduser("~"), APP_ID)
DB_PATH = os.path.join(APP_DIR, "hayat.db")
DEMO_PATH = os.path.join(APP_DIR, "ornek.db")
SET_PATH = os.path.join(APP_DIR, "ayarlar.json")
PORT_FILE = os.path.join(APP_DIR, "calisiyor.json")
BACKUP_DIR = os.path.join(APP_DIR, "yedekler")
KEEP_BACKUPS = 14
BASE_DIR = getattr(sys, "_MEIPASS", None) or os.path.dirname(os.path.abspath(__file__))
HTML_PATH = os.path.join(BASE_DIR, "arayuz.html")
ICO_PATH = os.path.join(BASE_DIR, "hayat.ico")
TOKEN = secrets.token_hex(16)
NO_WINDOW = 0x08000000
MAX_EK = 20 * 1024 * 1024

DEFAULTS = {
    "tema": "acik",
    "bildirim": True,
    "bildirim_saat": "09:00",
    "gun_once_odeme": 3,
    "gun_once_resmi": 5,
    "gun_once_belge": 30,
    "kur_USD": 0,
    "kur_EUR": 0,
    "kur_GBP": 0,
    "sirket": "",
    "kullanici": "",
    "departman": "",
    "turler": ["resmi", "sozlesme", "odeme", "ekipman", "personel", "diger"],
    "kurulum_tamam": False,
}

TUR_ADLARI = {"resmi": "Resmi tarih", "sozlesme": "Sözleşme / Yenileme", "odeme": "Ödeme / Vade",
              "ekipman": "Araç / Ekipman", "personel": "Personel belgesi", "diger": "Diğer"}
ESKI_TUR = {"fatura": "odeme", "abonelik": "sozlesme", "belge": "sozlesme", "garanti": "ekipman"}  # 1.x verisi
BELGE_TURLERI = ("sozlesme", "ekipman", "personel")
TEKRAR_ADLARI = {"yok": "Tek sefer", "haftalik": "Haftalık", "aylik": "Aylık", "2aylik": "2 ayda bir",
                 "3aylik": "3 ayda bir", "6aylik": "6 ayda bir", "yillik": "Yıllık", "2yillik": "2 yılda bir",
                 "3yillik": "3 yılda bir", "5yillik": "5 yılda bir", "10yillik": "10 yılda bir"}
STEP_MONTHS = {"aylik": 1, "2aylik": 2, "3aylik": 3, "6aylik": 6, "yillik": 12, "2yillik": 24, "3yillik": 36,
               "5yillik": 60, "10yillik": 120}
TR_TATIL = {(1, 1), (4, 23), (5, 1), (5, 19), (7, 15), (8, 30), (10, 29)}  # sabit resmi tatiller (dini bayramlar haric)


def olay(msg):
    try:
        os.makedirs(APP_DIR, exist_ok=True)
        p = os.path.join(APP_DIR, "olaylar.log")
        if os.path.exists(p) and os.path.getsize(p) > 512 * 1024:
            os.replace(p, p + ".1")
        with open(p, "a", encoding="utf-8") as f:
            f.write(f"[{datetime.now():%d.%m.%Y %H:%M:%S}] {msg}\n")
    except OSError:
        pass


# ---------------------------------------------------------------- tarih
def pdate(s):
    try:
        return datetime.strptime((s or "")[:10], "%Y-%m-%d").date()
    except ValueError:
        return None


def add_months(d, n, anchor=None):
    y, m = divmod(d.month - 1 + n, 12)
    y += d.year
    m += 1
    return date(y, m, min(anchor or d.day, calendar.monthrange(y, m)[1]))


def is_gunu(d):
    """Hafta sonu ya da sabit resmi tatile denk gelen son gunu ilk is gunune kaydirir."""
    while d.weekday() >= 5 or (d.month, d.day) in TR_TATIL:
        d += timedelta(days=1)
    return d


def next_due(d, tekrar, anchor=None, isgunu=False):
    if tekrar == "haftalik":
        n = d + timedelta(days=7)
    elif STEP_MONTHS.get(tekrar):
        n = add_months(d, STEP_MONTHS[tekrar], anchor)
        # kaydirilmis tarih ay degistirmis olabilir (31 Mart -> 1 Nisan): asil aydan ilerle
        if anchor and isgunu and d.day < 8 and anchor > 20:
            n = add_months(add_months(d, -1), STEP_MONTHS[tekrar], anchor)
    else:
        return None
    return is_gunu(n) if isgunu else n


def tr_date(d):
    return f"{d.day:02d}.{d.month:02d}.{d.year}" if d else ""


def fmt_money(x, para="TL"):
    s = f"{x:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    if s.endswith(",00"):
        s = s[:-3]
    return f"{s} {para}"


def mask_cards(t):
    """Notlara yanlislikla yazilan kart numaralarini maskeler (Luhn kontrollu 13-19 hane)."""
    if not t:
        return t

    def rep(m):
        dg = re.sub(r"\D", "", m.group(0))
        if not 13 <= len(dg) <= 19:
            return m.group(0)
        tot = 0
        for i, ch in enumerate(reversed(dg)):
            n = int(ch)
            if i % 2:
                n *= 2
                if n > 9:
                    n -= 9
            tot += n
        return "**** **** **** " + dg[-4:] if tot % 10 == 0 else m.group(0)
    return re.sub(r"(?<!\d)(?:\d[ -]?){12,18}\d(?!\d)", rep, t)


# ---------------------------------------------------------------- ayarlar
def load_settings():
    st = dict(DEFAULTS)
    try:
        with open(SET_PATH, encoding="utf-8") as f:
            st.update(json.load(f))
    except (OSError, ValueError):
        pass
    return st


def save_settings(st):
    os.makedirs(APP_DIR, exist_ok=True)
    tmp = SET_PATH + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(st, f, ensure_ascii=False, indent=1)
    os.replace(tmp, SET_PATH)


# ---------------------------------------------------------------- veritabani
SCHEMA = """
CREATE TABLE IF NOT EXISTS kayit(
  id INTEGER PRIMARY KEY, tur TEXT NOT NULL, kategori TEXT, ad TEXT NOT NULL, kurum TEXT,
  tutar REAL, para TEXT DEFAULT 'TL', tekrar TEXT DEFAULT 'yok', vade TEXT, ankraj INTEGER,
  gun_once INTEGER, otomatik INTEGER DEFAULT 0, kalan INTEGER, baslangic TEXT, sure_ay INTEGER,
  seri TEXT, notlar TEXT, aktif INTEGER DEFAULT 1, son_kontrol TEXT, olusturma TEXT, guncelleme TEXT);
CREATE TABLE IF NOT EXISTS odeme(
  id INTEGER PRIMARY KEY, kayit_id INTEGER, tarih TEXT, vade TEXT, tutar REAL, para TEXT, notlar TEXT,
  onceki_vade TEXT, onceki_kalan INTEGER, onceki_aktif INTEGER, islem TEXT DEFAULT 'odeme');
CREATE TABLE IF NOT EXISTS ek(
  id INTEGER PRIMARY KEY, kayit_id INTEGER, ad TEXT, mime TEXT, boyut INTEGER, veri BLOB, tarih TEXT);
CREATE TABLE IF NOT EXISTS bilgi(anahtar TEXT PRIMARY KEY, deger TEXT);
CREATE INDEX IF NOT EXISTS ix_odeme_kayit ON odeme(kayit_id);
CREATE INDEX IF NOT EXISTS ix_ek_kayit ON ek(kayit_id);
"""
ITEM_FIELDS = ["tur", "kategori", "ad", "kurum", "tutar", "para", "tekrar", "vade", "ankraj", "gun_once", "otomatik",
               "kalan", "baslangic", "sure_ay", "seri", "notlar", "aktif", "son_kontrol", "sorumlu", "departman",
               "ilgili", "yon", "isgunu"]
NEW_COLS = {"sorumlu": "TEXT", "departman": "TEXT", "ilgili": "TEXT", "yon": "TEXT DEFAULT 'odeme'",
            "isgunu": "INTEGER DEFAULT 0"}


def db_ok(path):
    if not os.path.exists(path):
        return True
    try:
        c = sqlite3.connect(path)
        try:
            r = c.execute("PRAGMA quick_check").fetchone()
            return bool(r) and r[0] == "ok"
        finally:
            c.close()
    except sqlite3.DatabaseError:
        return False


class Store:
    def __init__(self, path):
        self.path = path
        os.makedirs(os.path.dirname(path), exist_ok=True)
        if not db_ok(path):
            bad = path + f".bozuk_{datetime.now():%Y%m%d_%H%M%S}"
            os.replace(path, bad)
            olay(f"Veritabanı bozuk bulundu, {bad} olarak saklandı; son yedekten dönülüyor")
            self._restore_latest_backup(path)
        self.lock = threading.RLock()
        self.con = sqlite3.connect(path, check_same_thread=False)
        self.con.row_factory = sqlite3.Row
        self.con.execute("PRAGMA journal_mode=WAL")
        self.con.executescript(SCHEMA)
        cols = {r[1] for r in self.con.execute("PRAGMA table_info(kayit)")}
        for c, t in NEW_COLS.items():
            if c not in cols:
                self.con.execute(f"ALTER TABLE kayit ADD COLUMN {c} {t}")
        for old, new in ESKI_TUR.items():
            self.con.execute("UPDATE kayit SET tur=? WHERE tur=?", (new, old))
        self.con.commit()

    @staticmethod
    def _restore_latest_backup(path):
        try:
            olds = sorted(f for f in os.listdir(BACKUP_DIR) if f.startswith("hayat_") and f.endswith(".db"))
            if olds:
                shutil.copy2(os.path.join(BACKUP_DIR, olds[-1]), path)
        except OSError:
            pass

    # ---- bilgi (anahtar/deger)
    def get_info(self, k, default=None):
        with self.lock:
            r = self.con.execute("SELECT deger FROM bilgi WHERE anahtar=?", (k,)).fetchone()
        if not r:
            return default
        try:
            return json.loads(r[0])
        except ValueError:
            return default

    def set_info(self, k, v):
        with self.lock:
            self.con.execute("INSERT OR REPLACE INTO bilgi VALUES(?,?)", (k, json.dumps(v, ensure_ascii=False)))
            self.con.commit()

    # ---- kayitlar
    def items(self):
        with self.lock:
            rows = [dict(r) for r in self.con.execute("SELECT * FROM kayit ORDER BY aktif DESC, vade, ad")]
            eks = {}
            for r in self.con.execute("SELECT id, kayit_id, ad, mime, boyut, tarih FROM ek ORDER BY id"):
                eks.setdefault(r["kayit_id"], []).append(dict(r))
        for r in rows:
            r["ekler"] = eks.get(r["id"], [])
        return rows

    def item(self, iid):
        with self.lock:
            r = self.con.execute("SELECT * FROM kayit WHERE id=?", (iid,)).fetchone()
        return dict(r) if r else None

    def payments(self):
        with self.lock:
            return [dict(r) for r in self.con.execute(
                "SELECT o.*, k.ad AS kayit_ad, k.tur AS kayit_tur, k.kategori AS kayit_kategori "
                "FROM odeme o LEFT JOIN kayit k ON k.id=o.kayit_id ORDER BY o.tarih DESC, o.id DESC LIMIT 3000")]

    def clean_item(self, d):
        out = {}
        for k in ITEM_FIELDS:
            v = d.get(k)
            if v == "":
                v = None
            if k in ("tutar",) and v is not None:
                try:
                    v = round(float(str(v).replace(",", ".")), 2)
                except ValueError:
                    v = None
            if k in ("ankraj", "gun_once", "kalan", "sure_ay") and v is not None:
                try:
                    v = int(v)
                except (ValueError, TypeError):
                    v = None
            if k in ("otomatik", "isgunu"):
                v = 1 if v not in (None, 0, False, "0", "") else 0
            if k == "aktif":
                v = 0 if v in (0, False, "0") else 1
            if k in ("vade", "baslangic", "son_kontrol") and v is not None and not pdate(v):
                v = None
            if isinstance(v, str):
                v = v.strip()[:2000]
            out[k] = v
        out["tur"] = ESKI_TUR.get(out.get("tur"), out.get("tur"))
        if out.get("tur") not in TUR_ADLARI:
            out["tur"] = "diger"
        if out.get("yon") not in ("odeme", "tahsilat"):
            out["yon"] = "odeme"
        if out.get("tekrar") not in TEKRAR_ADLARI:
            out["tekrar"] = "yok"
        out["para"] = out.get("para") or "TL"
        out["notlar"] = mask_cards(out.get("notlar"))
        if not out.get("ad"):
            raise ValueError("Ad boş olamaz")
        # garanti / sureli belge: baslangic + sure -> bitis (tekrarsiz kayitlarda)
        if out["tekrar"] == "yok" and out.get("baslangic") and out.get("sure_ay"):
            out["vade"] = add_months(pdate(out["baslangic"]), out["sure_ay"]).isoformat()
        if out.get("vade") and not out.get("ankraj"):
            out["ankraj"] = pdate(out["vade"]).day
        return out

    def save_item(self, d):
        it = self.clean_item(d)
        now = datetime.now().isoformat(timespec="seconds")
        iid = d.get("id")
        with self.lock:
            if iid:
                old = self.item(iid)
                if old and old.get("vade") != it.get("vade") and not d.get("ankraj"):
                    it["ankraj"] = pdate(it["vade"]).day if it.get("vade") else None
                sets = ", ".join(f"{k}=?" for k in it)
                self.con.execute(f"UPDATE kayit SET {sets}, guncelleme=? WHERE id=?", (*it.values(), now, iid))
            else:
                if it.get("tur") == "sozlesme" and it.get("tekrar") != "yok" and not it.get("son_kontrol"):
                    it["son_kontrol"] = date.today().isoformat()
                cols = ", ".join(it)
                q = ", ".join("?" * len(it))
                cur = self.con.execute(f"INSERT INTO kayit({cols}, olusturma, guncelleme) VALUES({q},?,?)",
                                       (*it.values(), now, now))
                iid = cur.lastrowid
            self.con.commit()
        return iid

    def delete_item(self, iid):
        with self.lock:
            self.con.execute("DELETE FROM ek WHERE kayit_id=?", (iid,))
            self.con.execute("DELETE FROM odeme WHERE kayit_id=?", (iid,))
            self.con.execute("DELETE FROM kayit WHERE id=?", (iid,))
            self.con.commit()

    def patch(self, iid, **kw):
        with self.lock:
            sets = ", ".join(f"{k}=?" for k in kw)
            self.con.execute(f"UPDATE kayit SET {sets}, guncelleme=? WHERE id=?",
                             (*kw.values(), datetime.now().isoformat(timespec="seconds"), iid))
            self.con.commit()

    def pay(self, iid, tarih=None, tutar=None, notlar=None, islem="odeme", yeni_vade=None):
        """Odendi / yenilendi: gecmise yazar, sonraki tarihe ilerletir. Tek seferlikse tamamlandi yapar."""
        with self.lock:
            it = self.item(iid)
            if not it:
                raise ValueError("Kayıt bulunamadı")
            tarih = tarih if pdate(tarih) else date.today().isoformat()
            if tutar in (None, ""):
                tutar = it.get("tutar")
            else:
                tutar = round(float(str(tutar).replace(",", ".")), 2)
            vade = pdate(it.get("vade"))
            nv = pdate(yeni_vade) if yeni_vade else (
                next_due(vade, it["tekrar"], it.get("ankraj"), it.get("isgunu")) if vade else None)
            kalan = it.get("kalan")
            aktif = 1
            if kalan is not None:
                kalan = max(0, kalan - 1)
                if kalan == 0:
                    aktif = 0
            if nv is None:
                aktif = 0
            self.con.execute(
                "INSERT INTO odeme(kayit_id, tarih, vade, tutar, para, notlar, onceki_vade, onceki_kalan, onceki_aktif,"
                " islem) VALUES(?,?,?,?,?,?,?,?,?,?)",
                (iid, tarih, it.get("vade"), tutar, it.get("para") or "TL", (notlar or "").strip()[:500] or None,
                 it.get("vade"), it.get("kalan"), it.get("aktif"), islem))
            upd = {"kalan": kalan, "aktif": aktif}
            if nv:
                upd["vade"] = nv.isoformat()
                if yeni_vade:
                    upd["ankraj"] = nv.day
            self.patch(iid, **upd)
            pid = self.con.execute("SELECT max(id) FROM odeme").fetchone()[0]
            self.con.commit()
        return pid

    def undo_pay(self, pid):
        with self.lock:
            p = self.con.execute("SELECT * FROM odeme WHERE id=?", (pid,)).fetchone()
            if not p:
                raise ValueError("Ödeme kaydı bulunamadı")
            if self.item(p["kayit_id"]):
                self.patch(p["kayit_id"], vade=p["onceki_vade"], kalan=p["onceki_kalan"],
                           aktif=1 if p["onceki_aktif"] is None else p["onceki_aktif"])
            self.con.execute("DELETE FROM odeme WHERE id=?", (pid,))
            self.con.commit()

    # ---- ekler
    def add_attachment(self, iid, ad, mime, data):
        with self.lock:
            cur = self.con.execute("INSERT INTO ek(kayit_id, ad, mime, boyut, veri, tarih) VALUES(?,?,?,?,?,?)",
                                   (iid, ad[:200], mime[:100], len(data), sqlite3.Binary(data),
                                    datetime.now().isoformat(timespec="seconds")))
            self.con.commit()
            return cur.lastrowid

    def attachment(self, eid):
        with self.lock:
            r = self.con.execute("SELECT ad, mime, veri FROM ek WHERE id=?", (eid,)).fetchone()
        return dict(r) if r else None

    def delete_attachment(self, eid):
        with self.lock:
            self.con.execute("DELETE FROM ek WHERE id=?", (eid,))
            self.con.commit()

    # ---- yedek / disa-ice aktarma
    def backup(self, force_name=None):
        os.makedirs(BACKUP_DIR, exist_ok=True)
        target = os.path.join(BACKUP_DIR, force_name or f"hayat_{datetime.now():%Y%m%d}.db")
        if os.path.exists(target) and not force_name:
            return target
        tmp = target + ".tmp"
        b = sqlite3.connect(tmp)
        try:
            with self.lock:
                self.con.backup(b)
        finally:
            b.close()
        if db_ok(tmp):
            os.replace(tmp, target)
        else:
            os.remove(tmp)
        olds = sorted(f for f in os.listdir(BACKUP_DIR) if f.startswith("hayat_") and f.endswith(".db"))
        for f in olds[:-KEEP_BACKUPS]:
            try:
                os.remove(os.path.join(BACKUP_DIR, f))
            except OSError:
                pass
        return target

    def export_dict(self, with_files=True):
        import base64
        with self.lock:
            items = [dict(r) for r in self.con.execute("SELECT * FROM kayit ORDER BY id")]
            pays = [dict(r) for r in self.con.execute("SELECT * FROM odeme ORDER BY id")]
            eks = []
            for r in self.con.execute("SELECT * FROM ek ORDER BY id"):
                e = dict(r)
                e["veri"] = base64.b64encode(e["veri"] or b"").decode() if with_files else None
                eks.append(e)
        return {"uygulama": APP_NAME, "surum": VERSION, "tarih": datetime.now().isoformat(timespec="seconds"),
                "kayitlar": items, "odemeler": pays, "ekler": eks}

    def import_dict(self, data, replace=False):
        import base64
        if not isinstance(data, dict) or "kayitlar" not in data:
            raise ValueError("Bu dosya Hayat İdaresi yedeği değil")
        self.backup(force_name=f"hayat_ice_aktarma_oncesi_{datetime.now():%Y%m%d_%H%M%S}.db")
        idmap = {}
        with self.lock:
            if replace:
                for t in ("ek", "odeme", "kayit"):
                    self.con.execute(f"DELETE FROM {t}")
            for it in data.get("kayitlar", []):
                d = {k: it.get(k) for k in ITEM_FIELDS}
                d["aktif"] = it.get("aktif", 1)
                try:
                    clean = self.clean_item(d)
                except ValueError:
                    continue
                cols = ", ".join(clean)
                cur = self.con.execute(f"INSERT INTO kayit({cols}, olusturma, guncelleme) VALUES({', '.join('?' * len(clean))},?,?)",
                                       (*clean.values(), it.get("olusturma"), it.get("guncelleme")))
                idmap[it.get("id")] = cur.lastrowid
            for p in data.get("odemeler", []):
                if p.get("kayit_id") in idmap:
                    self.con.execute(
                        "INSERT INTO odeme(kayit_id, tarih, vade, tutar, para, notlar, onceki_vade, onceki_kalan,"
                        " onceki_aktif, islem) VALUES(?,?,?,?,?,?,?,?,?,?)",
                        (idmap[p["kayit_id"]], p.get("tarih"), p.get("vade"), p.get("tutar"), p.get("para"),
                         p.get("notlar"), p.get("onceki_vade"), p.get("onceki_kalan"), p.get("onceki_aktif"),
                         p.get("islem") or "odeme"))
            for e in data.get("ekler", []):
                if e.get("kayit_id") in idmap and e.get("veri"):
                    raw = base64.b64decode(e["veri"])
                    self.con.execute("INSERT INTO ek(kayit_id, ad, mime, boyut, veri, tarih) VALUES(?,?,?,?,?,?)",
                                     (idmap[e["kayit_id"]], e.get("ad"), e.get("mime"), len(raw), sqlite3.Binary(raw),
                                      e.get("tarih")))
            self.con.commit()
        return len(idmap)

    def close(self):
        try:
            with self.lock:
                self.con.close()
        except Exception:
            pass


# ---------------------------------------------------------------- ornek veri
def next_on_day(t, anchor, months_step=1, isgunu=True, month=None):
    """Bugunden itibaren gelen ilk 'ayin <anchor>. gunu' tarihi (month verilirse yalniz o ay)."""
    for i in range(0, 26):
        x = add_months(t.replace(day=1), i)
        if month and x.month != month:
            continue
        d = x.replace(day=min(anchor, calendar.monthrange(x.year, x.month)[1]))
        if isgunu:
            d = is_gunu(d)
        if d >= t:
            return d
    return t


def vergi_takvimi(t=None):
    """Turkiye'de sirketler icin yaygin beyan/odeme tarihleri. Tarihler hafta sonu ve sabit tatillerde ilk is
    gunune kayar; dini bayram ve idarenin uzatmalari dikkate alinmaz (kullanici kontrol etmeli)."""
    t = t or date.today()
    gib, sgk = "Gelir İdaresi Başkanlığı", "SGK"
    rows = [
        ("KDV beyannamesi ve ödemesi", "KDV", gib, "aylik", 28, None, "Bir önceki ayın KDV beyannamesi; ayın 28'i."),
        ("Muhtasar ve prim hizmet beyannamesi", "Muhtasar / MPHB", gib, "aylik", 26, None,
         "Muhtasar ve prim hizmet beyannamesi ile damga vergisi; ayın 26'sı."),
        ("SGK prim ödemesi", "SGK", sgk, "aylik", 31, None, "Bir önceki ayın sigorta primleri; ayın son günü."),
        ("Ba-Bs formları", "Ba-Bs", gib, "aylik", 31, None, "Bir önceki ayın Ba-Bs formları; ayın son günü."),
        ("e-Defter berat yükleme", "e-Defter", gib, "aylik", 31, None,
         "Kayıt ayını izleyen 3. ayın sonuna kadar berat yükleme."),
        ("Geçici vergi (1. dönem)", "Geçici vergi", gib, "yillik", 17, 5, "Ocak-Mart dönemi; 17 Mayıs."),
        ("Geçici vergi (2. dönem)", "Geçici vergi", gib, "yillik", 17, 8, "Nisan-Haziran dönemi; 17 Ağustos."),
        ("Geçici vergi (3. dönem)", "Geçici vergi", gib, "yillik", 17, 11, "Temmuz-Eylül dönemi; 17 Kasım."),
        ("Kurumlar vergisi beyannamesi", "Kurumlar vergisi", gib, "yillik", 30, 4, "Yıllık beyan; 1-30 Nisan."),
        ("Yıllık gelir vergisi beyannamesi", "Gelir vergisi", gib, "yillik", 31, 3,
         "Şahıs şirketleri için; 1-31 Mart. Kurumsa silebilirsiniz."),
    ]
    out = []
    for ad, kat, kurum, tekrar, gun, ay, notlar in rows:
        v = next_on_day(t, gun, isgunu=True, month=ay)
        out.append(dict(tur="resmi", kategori=kat, ad=ad, kurum=kurum, tekrar=tekrar, vade=v.isoformat(), ankraj=gun,
                        isgunu=1, notlar=notlar + " Hafta sonu / resmi tatilde ilk iş gününe kayar; dini bayram ve "
                        "süre uzatmalarını kontrol edin."))
    return out


def seed_demo(store):
    t = date.today()

    def d(days):
        return (t + timedelta(days=days)).isoformat()

    rows = vergi_takvimi(t) + [
        # sozlesme / yenileme
        dict(tur="sozlesme", kategori="Kira", ad="Merkez ofis kira sözleşmesi", kurum="Mülk sahibi", tutar=85000,
             tekrar="yillik", vade=d(74), sorumlu="İdari İşler", departman="İdari İşler", seri="KS-2023-014"),
        dict(tur="sozlesme", kategori="Yazılım lisansı", ad="ERP lisans ve bakım anlaşması", kurum="Yazılım firması",
             tutar=3200, para="USD", tekrar="yillik", vade=d(38), sorumlu="Bilgi İşlem", departman="Bilgi İşlem",
             son_kontrol=d(-300)),
        dict(tur="sozlesme", kategori="Yazılım lisansı", ad="Microsoft 365 İş (45 kullanıcı)", kurum="Bayi",
             tutar=4650, tekrar="aylik", vade=d(9), otomatik=1, sorumlu="Bilgi İşlem", departman="Bilgi İşlem",
             son_kontrol=d(-40)),
        dict(tur="sozlesme", kategori="Alan adı / hosting", ad="sirketadi.com.tr alan adı", tutar=450, tekrar="yillik",
             vade=d(16), sorumlu="Bilgi İşlem", departman="Bilgi İşlem", son_kontrol=d(-380)),
        dict(tur="sozlesme", kategori="Sigorta poliçesi", ad="İşyeri yangın ve hırsızlık poliçesi",
             kurum="Sigorta şirketi", tutar=38500, tekrar="yillik", vade=d(12), seri="POL-778812",
             sorumlu="Muhasebe", departman="Muhasebe"),
        dict(tur="sozlesme", kategori="Kalite belgesi", ad="ISO 9001 gözetim denetimi", kurum="Belgelendirme kuruluşu",
             tutar=42000, tekrar="yillik", vade=d(95), gun_once=60, sorumlu="Kalite", departman="Kalite"),
        dict(tur="sozlesme", kategori="Ruhsat / izin", ad="Yangın uygunluk raporu", kurum="İtfaiye",
             tekrar="yillik", vade=d(-4), sorumlu="İdari İşler", departman="İdari İşler"),
        dict(tur="sozlesme", kategori="Bakım sözleşmesi", ad="Asansör periyodik kontrol", kurum="A tipi muayene kuruluşu",
             tutar=6500, tekrar="yillik", vade=d(27), sorumlu="İdari İşler", departman="İdari İşler"),
        # odeme / tahsilat
        dict(tur="odeme", kategori="Çek (verilen)", ad="Çek - Tedarikçi A Ltd.", kurum="Tedarikçi A Ltd.", tutar=185000,
             vade=d(3), seri="Çek no 0045821", sorumlu="Muhasebe", departman="Muhasebe"),
        dict(tur="odeme", kategori="Çek (verilen)", ad="Çek - Hammadde B A.Ş.", kurum="Hammadde B A.Ş.", tutar=240000,
             vade=d(19), seri="Çek no 0045822", sorumlu="Muhasebe", departman="Muhasebe"),
        dict(tur="odeme", kategori="Çek (alınan)", ad="Müşteri çeki - C Yapı", kurum="C Yapı", tutar=320000, yon="tahsilat",
             vade=d(6), seri="Çek no 7781203", sorumlu="Muhasebe", departman="Muhasebe"),
        dict(tur="odeme", kategori="Cari tahsilat", ad="Fatura tahsilatı - D Market", kurum="D Market", tutar=96500,
             yon="tahsilat", vade=d(-2), sorumlu="Satış", departman="Satış"),
        dict(tur="odeme", kategori="Senet (alınan)", ad="Senet - E Ticaret", kurum="E Ticaret", tutar=75000,
             yon="tahsilat", vade=d(33), sorumlu="Muhasebe", departman="Muhasebe"),
        dict(tur="odeme", kategori="Kredi taksiti", ad="İşletme kredisi taksiti", kurum="Banka", tutar=128400,
             tekrar="aylik", vade=d(11), kalan=17, sorumlu="Muhasebe", departman="Muhasebe"),
        dict(tur="odeme", kategori="Kurum faturası", ad="Elektrik (fabrika)", kurum="Elektrik dağıtım", tutar=212000,
             tekrar="aylik", vade=d(8), sorumlu="Muhasebe", departman="Muhasebe"),
        dict(tur="odeme", kategori="Maaş", ad="Personel maaş ödemesi", tutar=1450000, tekrar="aylik",
             vade=next_on_day(t, 5, isgunu=False).isoformat(), ankraj=5, sorumlu="İnsan Kaynakları",
             departman="İnsan Kaynakları"),
        # arac / ekipman
        dict(tur="ekipman", kategori="Araç muayenesi", ad="34 ABC 123 - Muayene", ilgili="34 ABC 123", tutar=2850,
             tekrar="yillik", vade=d(21), sorumlu="Filo", departman="Lojistik"),
        dict(tur="ekipman", kategori="Trafik sigortası", ad="34 ABC 123 - Trafik sigortası", ilgili="34 ABC 123",
             tutar=14500, tekrar="yillik", vade=d(21), sorumlu="Filo", departman="Lojistik"),
        dict(tur="ekipman", kategori="Kasko", ad="34 KLM 456 - Kasko", ilgili="34 KLM 456", tutar=41200,
             tekrar="yillik", vade=d(5), sorumlu="Filo", departman="Lojistik"),
        dict(tur="ekipman", kategori="Periyodik kontrol", ad="Forklift periyodik kontrol", ilgili="Forklift FL-02",
             tutar=3500, tekrar="yillik", vade=d(44), sorumlu="Bakım", departman="Üretim"),
        dict(tur="ekipman", kategori="Kalibrasyon", ad="Hassas terazi kalibrasyonu", ilgili="Demirbaş DM-1187",
             tutar=1800, tekrar="yillik", vade=d(-9), sorumlu="Kalite", departman="Kalite"),
        dict(tur="ekipman", kategori="Bakım", ad="Kompresör bakımı", ilgili="Kompresör K-1", tutar=7400,
             tekrar="6aylik", vade=d(14), sorumlu="Bakım", departman="Üretim"),
        dict(tur="ekipman", kategori="Garanti", ad="Sunucu donanım garantisi", ilgili="Sunucu SRV-01", kurum="Bayi",
             baslangic=(t - timedelta(days=1060)).isoformat(), sure_ay=36, seri="SN-8841-XK", sorumlu="Bilgi İşlem",
             departman="Bilgi İşlem"),
        # personel
        dict(tur="personel", kategori="Sağlık raporu", ad="Periyodik sağlık muayenesi", ilgili="Ahmet Yılmaz",
             tekrar="yillik", vade=d(13), sorumlu="İnsan Kaynakları", departman="Üretim"),
        dict(tur="personel", kategori="İSG eğitimi", ad="İş sağlığı ve güvenliği eğitimi", ilgili="Ahmet Yılmaz",
             tekrar="yillik", vade=d(52), sorumlu="İSG", departman="Üretim"),
        dict(tur="personel", kategori="Sağlık raporu", ad="Periyodik sağlık muayenesi", ilgili="Ayşe Demir",
             tekrar="3yillik", vade=d(300), sorumlu="İnsan Kaynakları", departman="Muhasebe"),
        dict(tur="personel", kategori="İSG eğitimi", ad="İş sağlığı ve güvenliği eğitimi", ilgili="Ayşe Demir",
             tekrar="3yillik", vade=d(-15), sorumlu="İSG", departman="Muhasebe"),
        dict(tur="personel", kategori="SRC belgesi", ad="SRC belgesi", ilgili="Mehmet Kaya", tekrar="5yillik",
             vade=d(65), gun_once=90, sorumlu="Filo", departman="Lojistik"),
        dict(tur="personel", kategori="Sağlık raporu", ad="Periyodik sağlık muayenesi", ilgili="Mehmet Kaya",
             tekrar="yillik", vade=d(26), sorumlu="İnsan Kaynakları", departman="Lojistik"),
        dict(tur="personel", kategori="Operatör belgesi", ad="Forklift operatör belgesi", ilgili="Ali Çelik",
             tekrar="5yillik", vade=d(150), sorumlu="İSG", departman="Üretim"),
        dict(tur="personel", kategori="İSG eğitimi", ad="Yüksekte çalışma eğitimi", ilgili="Ali Çelik",
             tekrar="yillik", vade=d(9), sorumlu="İSG", departman="Üretim"),
        dict(tur="diger", kategori="Toplantı", ad="Yönetim kurulu toplantısı", tekrar="3aylik", vade=d(18),
             sorumlu="Genel Müdürlük", departman="Yönetim"),
    ]
    ids = {}
    for r in rows:
        ids[r["ad"] + (r.get("ilgili") or "")] = store.save_item(r)
    hist = [("KDV beyannamesi ve ödemesi", [412000, 388000, 455000, 501000, 436000, 472000]),
            ("Muhtasar ve prim hizmet beyannamesi", [298000, 301000, 305000, 309000, 312000, 318000]),
            ("SGK prim ödemesi", [520000, 524000, 531000, 529000, 538000, 545000]),
            ("İşletme kredisi taksiti", [128400] * 6), ("Elektrik (fabrika)", [188000, 195000, 176000, 201000, 224000, 212000]),
            ("Personel maaş ödemesi", [1380000, 1380000, 1420000, 1420000, 1450000, 1450000]),
            ("Microsoft 365 İş (45 kullanıcı)", [4650] * 6)]
    with store.lock:
        for ad, amounts in hist:
            iid = ids.get(ad)
            if not iid:
                continue
            for i, a in enumerate(amounts):
                back = 6 - i
                when = add_months(t.replace(day=1), -back).replace(day=min(5 + 3 * i, 28))
                store.con.execute("INSERT INTO odeme(kayit_id, tarih, vade, tutar, para, islem) VALUES(?,?,?,?,?,?)",
                                  (iid, when.isoformat(), when.isoformat(), a, "TL", "odeme"))
        store.con.commit()


# ---------------------------------------------------------------- Excel (xlsx) yazici
def col_letter(i):
    s = ""
    i += 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


def make_xlsx(sheets):
    """sheets: [(ad, basliklar, satirlar)] -> xlsx bayt dizisi (yalniz standart kutuphane)."""
    buf = BytesIO()
    z = zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED)
    ct = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
          '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">',
          '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
          '<Default Extension="xml" ContentType="application/xml"/>',
          '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
          '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>']
    for i in range(len(sheets)):
        ct.append(f'<Override PartName="/xl/worksheets/sheet{i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>')
    ct.append("</Types>")
    z.writestr("[Content_Types].xml", "".join(ct))
    z.writestr("_rels/.rels", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>')
    wb = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets>']
    rels = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">']
    for i, (name, _, _) in enumerate(sheets):
        wb.append(f'<sheet name="{xml_escape(name[:31])}" sheetId="{i + 1}" r:id="rId{i + 1}"/>')
        rels.append(f'<Relationship Id="rId{i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet{i + 1}.xml"/>')
    n = len(sheets)
    rels.append(f'<Relationship Id="rId{n + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>')
    z.writestr("xl/workbook.xml", "".join(wb) + "</sheets></workbook>")
    z.writestr("xl/_rels/workbook.xml.rels", "".join(rels) + "</Relationships>")
    z.writestr("xl/styles.xml", '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
               '<numFmts count="1"><numFmt numFmtId="164" formatCode="#,##0.00"/></numFmts>'
               '<fonts count="2"><font><sz val="10"/><name val="Segoe UI"/></font><font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Segoe UI"/></font></fonts>'
               '<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF15803D"/></patternFill></fill></fills>'
               '<borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs>'
               '<cellXfs count="3"><xf/><xf fontId="1" fillId="2" applyFont="1" applyFill="1"/><xf numFmtId="164" applyNumberFormat="1"/></cellXfs></styleSheet>')
    for i, (name, head, rows) in enumerate(sheets):
        x = ['<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
             '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews><cols>']
        for c, h in enumerate(head):
            wdt = max([len(str(h))] + [len(str(r[c])) for r in rows[:300] if r[c] is not None]) + 2
            x.append(f'<col min="{c + 1}" max="{c + 1}" width="{min(60, max(8, wdt))}" customWidth="1"/>')
        x.append("</cols><sheetData>")
        for r, row in enumerate([head] + rows):
            x.append(f'<row r="{r + 1}">')
            for c, v in enumerate(row):
                ref = f"{col_letter(c)}{r + 1}"
                if v is None or v == "":
                    continue
                if r == 0:
                    x.append(f'<c r="{ref}" t="inlineStr" s="1"><is><t>{xml_escape(str(v))}</t></is></c>')
                elif isinstance(v, (int, float)) and not isinstance(v, bool):
                    x.append(f'<c r="{ref}" s="2"><v>{v}</v></c>')
                else:
                    x.append(f'<c r="{ref}" t="inlineStr"><is><t xml:space="preserve">{xml_escape(str(v))}</t></is></c>')
            x.append("</row>")
        x.append(f'</sheetData><autoFilter ref="A1:{col_letter(len(head) - 1)}{len(rows) + 1}"/></worksheet>')
        z.writestr(f"xl/worksheets/sheet{i + 1}.xml", "".join(x))
    z.close()
    return buf.getvalue()


EXPORT_HEAD = ["Tür", "Ad", "Kategori", "Tarih", "Tutar", "Para", "Tekrar", "Yön", "Kurum / karşı taraf", "İlgili",
               "Sorumlu", "Departman", "Belge / çek no", "Kaç gün önce", "Notlar"]


def export_xlsx(store):
    items = store.items()
    head = EXPORT_HEAD + ["Kalan gün", "Durum", "Otomatik ödeme", "Kalan taksit", "Başlangıç", "Süre (ay)"]
    t = date.today()
    rows = []
    for it in items:
        v = pdate(it.get("vade"))
        rows.append([TUR_ADLARI.get(it["tur"], it["tur"]), it["ad"], it.get("kategori"), tr_date(v), it.get("tutar"),
                     it.get("para"), TEKRAR_ADLARI.get(it.get("tekrar"), ""),
                     "Tahsilat" if it.get("yon") == "tahsilat" else ("Ödeme" if it["tur"] == "odeme" else ""),
                     it.get("kurum"), it.get("ilgili"), it.get("sorumlu"), it.get("departman"), it.get("seri"),
                     it.get("gun_once"), it.get("notlar"),
                     (v - t).days if v and it.get("aktif") else None,
                     "Aktif" if it.get("aktif") else "Tamamlandı / pasif", "Evet" if it.get("otomatik") else "",
                     it.get("kalan"), tr_date(pdate(it.get("baslangic"))), it.get("sure_ay")])
    pays = store.payments()
    islem = {"yenileme": "Yenileme", "tahsilat": "Tahsilat", "tamamlandi": "Tamamlandı"}
    prow = [[tr_date(pdate(p["tarih"])), p.get("kayit_ad"), TUR_ADLARI.get(p.get("kayit_tur"), ""), p.get("kayit_kategori"),
             p.get("tutar"), p.get("para"), tr_date(pdate(p.get("vade"))), islem.get(p.get("islem"), "Ödeme"),
             p.get("notlar")] for p in pays]
    return make_xlsx([("Kayıtlar", head, rows),
                      ("İşlem geçmişi", ["Tarih", "Kayıt", "Tür", "Kategori", "Tutar", "Para", "Vade", "İşlem", "Not"], prow)])


def template_xlsx():
    t = date.today()
    ex = [
        ["Personel belgesi", "Periyodik sağlık muayenesi", "Sağlık raporu", tr_date(t + timedelta(days=40)), None, "TL",
         "Yıllık", "", "", "Ahmet Yılmaz", "İnsan Kaynakları", "Üretim", "", 30, ""],
        ["Ödeme / Vade", "Çek - Tedarikçi A", "Çek (verilen)", tr_date(t + timedelta(days=12)), 150000, "TL", "Tek sefer",
         "Ödeme", "Tedarikçi A Ltd.", "", "Muhasebe", "Muhasebe", "0045821", 3, ""],
        ["Ödeme / Vade", "Müşteri çeki - B", "Çek (alınan)", tr_date(t + timedelta(days=20)), 90000, "TL", "Tek sefer",
         "Tahsilat", "B Yapı", "", "Muhasebe", "Muhasebe", "7781203", 3, ""],
        ["Araç / Ekipman", "34 ABC 123 - Muayene", "Araç muayenesi", tr_date(t + timedelta(days=60)), 2850, "TL",
         "Yıllık", "", "", "34 ABC 123", "Filo", "Lojistik", "", 30, ""],
        ["Sözleşme / Yenileme", "Depo kira sözleşmesi", "Kira", tr_date(t + timedelta(days=120)), 40000, "TL", "Yıllık",
         "", "Mülk sahibi", "", "İdari İşler", "İdari İşler", "KS-14", 60, ""],
    ]
    info = [["Bu dosyayı doldurup Ayarlar → Excel'den toplu aktar ile yükleyin."],
            ["Tür: Resmi tarih, Sözleşme / Yenileme, Ödeme / Vade, Araç / Ekipman, Personel belgesi, Diğer"],
            ["Tarih: GG.AA.YYYY (ör. 31.01.2027). Excel tarih hücresi de olur."],
            ["Tekrar: Tek sefer, Haftalık, Aylık, 3 ayda bir, 6 ayda bir, Yıllık, 2 yılda bir, 3 yılda bir, 5 yılda bir"],
            ["Yön (yalnız ödemeler): Ödeme ya da Tahsilat"],
            ["İlgili: personel belgesinde çalışanın adı, araçta plaka, ekipmanda demirbaş no"],
            ["Sütun adları farklı olabilir: aktarırken hangi sütunun ne olduğunu siz seçersiniz."]]
    return make_xlsx([("Kayıtlar", EXPORT_HEAD, ex), ("Açıklama", ["Nasıl doldurulur?"], info)])


def _xml_text(el):
    return "".join(el.itertext()) if el is not None else ""


def read_xlsx(data, max_rows=5000):
    """xlsx -> [(sayfa adi, [[hucre, ...], ...])]. Tarih hucreleri Excel seri sayisi olarak gelir."""
    import xml.etree.ElementTree as ET
    ns = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
          "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships"}
    z = zipfile.ZipFile(BytesIO(data))
    names = set(z.namelist())
    shared = []
    if "xl/sharedStrings.xml" in names:
        root = ET.fromstring(z.read("xl/sharedStrings.xml"))
        shared = [_xml_text(si) for si in root.findall("m:si", ns)]
    rels = {}
    if "xl/_rels/workbook.xml.rels" in names:
        for r in ET.fromstring(z.read("xl/_rels/workbook.xml.rels")):
            rels[r.get("Id")] = r.get("Target")
    wb = ET.fromstring(z.read("xl/workbook.xml"))
    out = []
    for sh in wb.find("m:sheets", ns):
        target = rels.get(sh.get("{%s}id" % ns["r"]), "")
        target = target.lstrip("/")
        path = target if target.startswith("xl/") else "xl/" + target
        if path not in names:
            continue
        rows = []
        for row in ET.fromstring(z.read(path)).iter("{%s}row" % ns["m"]):
            vals = {}
            for c in row.findall("m:c", ns):
                ref = c.get("r") or ""
                col = 0
                for ch in ref:
                    if ch.isalpha():
                        col = col * 26 + (ord(ch.upper()) - 64)
                col = max(col - 1, len(vals))
                t = c.get("t")
                v = c.find("m:v", ns)
                if t == "s" and v is not None:
                    val = shared[int(v.text)]
                elif t == "inlineStr":
                    val = _xml_text(c.find("m:is", ns))
                elif t in ("str", "e"):
                    val = v.text if v is not None else ""
                elif t == "b":
                    val = "Evet" if v is not None and v.text == "1" else ""
                else:
                    val = None if v is None else (float(v.text) if v.text else None)
                    if isinstance(val, float) and val.is_integer():
                        val = int(val)
                vals[col] = val
            if vals:
                rows.append([vals.get(i) for i in range(max(vals) + 1)])
            if len(rows) >= max_rows:
                break
        out.append((sh.get("name"), rows))
    return out


def read_table_file(name, data):
    """Excel (.xlsx) ya da CSV dosyasini okur."""
    if data[:2] == b"PK":
        return read_xlsx(data)
    import csv
    for enc in ("utf-8-sig", "cp1254", "latin-1"):
        try:
            text = data.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    first = text.split("\n", 1)[0]
    delim = ";" if first.count(";") >= first.count(",") else ","
    rows = [r for r in csv.reader(text.splitlines(), delimiter=delim)][:5000]
    return [(os.path.splitext(name)[0] or "CSV", rows)]


# ---------------------------------------------------------------- Win32 (ctypes)
u32 = ctypes.WinDLL("user32", use_last_error=True)
k32 = ctypes.WinDLL("kernel32", use_last_error=True)
s32 = ctypes.WinDLL("shell32", use_last_error=True)
LRESULT = ctypes.c_ssize_t
WPARAM = ctypes.c_size_t
LPARAM = ctypes.c_ssize_t
WNDPROC = ctypes.WINFUNCTYPE(LRESULT, W.HWND, W.UINT, WPARAM, LPARAM)


class WNDCLASSEXW(ctypes.Structure):
    _fields_ = [("cbSize", W.UINT), ("style", W.UINT), ("lpfnWndProc", WNDPROC), ("cbClsExtra", ctypes.c_int),
                ("cbWndExtra", ctypes.c_int), ("hInstance", W.HINSTANCE), ("hIcon", W.HICON), ("hCursor", W.HANDLE),
                ("hbrBackground", W.HANDLE), ("lpszMenuName", W.LPCWSTR), ("lpszClassName", W.LPCWSTR),
                ("hIconSm", W.HICON)]


class NOTIFYICONDATAW(ctypes.Structure):
    _fields_ = [("cbSize", W.DWORD), ("hWnd", W.HWND), ("uID", W.UINT), ("uFlags", W.UINT),
                ("uCallbackMessage", W.UINT), ("hIcon", W.HICON), ("szTip", W.WCHAR * 128), ("dwState", W.DWORD),
                ("dwStateMask", W.DWORD), ("szInfo", W.WCHAR * 256), ("uVersion", W.UINT),
                ("szInfoTitle", W.WCHAR * 64), ("dwInfoFlags", W.DWORD), ("guidItem", ctypes.c_byte * 16),
                ("hBalloonIcon", W.HICON)]


def _sig(fn, res, *args):
    fn.restype = res
    fn.argtypes = list(args)


_sig(u32.DefWindowProcW, LRESULT, W.HWND, W.UINT, WPARAM, LPARAM)
_sig(u32.RegisterClassExW, W.ATOM, ctypes.POINTER(WNDCLASSEXW))
_sig(u32.CreateWindowExW, W.HWND, W.DWORD, W.LPCWSTR, W.LPCWSTR, W.DWORD, ctypes.c_int, ctypes.c_int, ctypes.c_int,
     ctypes.c_int, W.HWND, W.HMENU, W.HINSTANCE, W.LPVOID)
_sig(u32.GetMessageW, W.BOOL, ctypes.POINTER(W.MSG), W.HWND, W.UINT, W.UINT)
_sig(u32.TranslateMessage, W.BOOL, ctypes.POINTER(W.MSG))
_sig(u32.DispatchMessageW, LRESULT, ctypes.POINTER(W.MSG))
_sig(u32.PostMessageW, W.BOOL, W.HWND, W.UINT, WPARAM, LPARAM)
_sig(u32.GetForegroundWindow, W.HWND)
_sig(u32.SetForegroundWindow, W.BOOL, W.HWND)
_sig(u32.BringWindowToTop, W.BOOL, W.HWND)
_sig(u32.GetWindowThreadProcessId, W.DWORD, W.HWND, ctypes.POINTER(W.DWORD))
_sig(u32.AttachThreadInput, W.BOOL, W.DWORD, W.DWORD, W.BOOL)
_sig(k32.GetCurrentThreadId, W.DWORD)
_sig(u32.IsWindow, W.BOOL, W.HWND)
_sig(u32.IsIconic, W.BOOL, W.HWND)
_sig(u32.ShowWindow, W.BOOL, W.HWND, ctypes.c_int)
_sig(k32.GetModuleHandleW, W.HMODULE, W.LPCWSTR)
_sig(s32.Shell_NotifyIconW, W.BOOL, W.DWORD, ctypes.POINTER(NOTIFYICONDATAW))
_sig(u32.LoadImageW, W.HANDLE, W.HINSTANCE, W.LPCWSTR, W.UINT, ctypes.c_int, ctypes.c_int, W.UINT)
_sig(u32.CreatePopupMenu, W.HMENU)
_sig(u32.AppendMenuW, W.BOOL, W.HMENU, W.UINT, ctypes.c_size_t, W.LPCWSTR)
_sig(u32.TrackPopupMenu, ctypes.c_int, W.HMENU, W.UINT, ctypes.c_int, ctypes.c_int, ctypes.c_int, W.HWND, W.LPVOID)
_sig(u32.DestroyMenu, W.BOOL, W.HMENU)
_sig(u32.GetCursorPos, W.BOOL, ctypes.POINTER(W.POINT))
_sig(u32.RegisterWindowMessageW, W.UINT, W.LPCWSTR)
_sig(k32.OpenProcess, W.HANDLE, W.DWORD, W.BOOL, W.DWORD)
_sig(k32.QueryFullProcessImageNameW, W.BOOL, W.HANDLE, W.DWORD, W.LPWSTR, ctypes.POINTER(W.DWORD))
_sig(k32.CloseHandle, W.BOOL, W.HANDLE)
_sig(k32.CreateMutexW, W.HANDLE, W.LPVOID, W.BOOL, W.LPCWSTR)
_sig(u32.SetTimer, ctypes.c_size_t, W.HWND, ctypes.c_size_t, W.UINT, W.LPVOID)
_sig(u32.IsWindowVisible, W.BOOL, W.HWND)
_sig(u32.GetWindowTextLengthW, ctypes.c_int, W.HWND)
_sig(u32.GetWindowTextW, ctypes.c_int, W.HWND, W.LPWSTR, ctypes.c_int)
_sig(u32.AllowSetForegroundWindow, W.BOOL, W.DWORD)

WM_APP, WM_NULL, WM_TIMER = 0x8000, 0, 0x0113
WM_TRAY, WM_CMD = WM_APP + 1, WM_APP + 2
NIN_BALLOONUSERCLICK = 0x0405


def process_name(hwnd):
    if not hwnd:
        return ""
    pid = W.DWORD()
    u32.GetWindowThreadProcessId(hwnd, ctypes.byref(pid))
    h = k32.OpenProcess(0x1000, False, pid.value)
    if not h:
        return ""
    try:
        buf = ctypes.create_unicode_buffer(600)
        n = W.DWORD(600)
        if k32.QueryFullProcessImageNameW(h, 0, buf, ctypes.byref(n)):
            return os.path.basename(buf.value).lower()
    finally:
        k32.CloseHandle(h)
    return ""


def force_foreground(hwnd):
    if not hwnd or not u32.IsWindow(hwnd):
        return
    fg = u32.GetForegroundWindow()
    if fg == hwnd:
        return
    cur = k32.GetCurrentThreadId()
    ftid = u32.GetWindowThreadProcessId(fg, None) if fg else 0
    attached = bool(ftid and ftid != cur and u32.AttachThreadInput(cur, ftid, True))
    try:
        if u32.IsIconic(hwnd):
            u32.ShowWindow(hwnd, 9)
        u32.SetForegroundWindow(hwnd)
        u32.BringWindowToTop(hwnd)
    finally:
        if attached:
            u32.AttachThreadInput(cur, ftid, False)


def spawn_self(args, **kw):
    env = {k: v for k, v in os.environ.items() if not k.startswith(("_PYI", "_MEIPASS"))}
    env["PYINSTALLER_RESET_ENVIRONMENT"] = "1"
    return subprocess.Popen(args, env=env, close_fds=True, **kw)


# ---------------------------------------------------------------- tepsi simgesi
class Tray(threading.Thread):
    def __init__(self, app):
        super().__init__(daemon=True, name="tepsi")
        self.app = app
        self.hwnd = None
        self.icon = None
        self.ready = threading.Event()
        self.taskbar_msg = u32.RegisterWindowMessageW("TaskbarCreated")

    def run(self):
        hinst = k32.GetModuleHandleW(None)
        self._proc = WNDPROC(self.wndproc)
        wc = WNDCLASSEXW(cbSize=ctypes.sizeof(WNDCLASSEXW), lpfnWndProc=self._proc, hInstance=hinst,
                         lpszClassName="HayatIdaresiGizli")
        u32.RegisterClassExW(ctypes.byref(wc))
        self.hwnd = u32.CreateWindowExW(0, "HayatIdaresiGizli", APP_NAME, 0, 0, 0, 0, 0, None, None, hinst, None)
        self.add()
        u32.SetTimer(self.hwnd, 1, 60 * 1000, None)  # dakikada bir: ipucu metni ve hatirlatma kontrolu
        self.ready.set()
        msg = W.MSG()
        while u32.GetMessageW(ctypes.byref(msg), None, 0, 0) > 0:
            u32.TranslateMessage(ctypes.byref(msg))
            u32.DispatchMessageW(ctypes.byref(msg))

    def wndproc(self, hwnd, msg, wp, lp):
        try:
            if msg == WM_TRAY:
                ev = lp & 0xFFFF
                if ev in (0x0202, 0x0203, NIN_BALLOONUSERCLICK):
                    threading.Thread(target=self.app.open_window, daemon=True).start()
                elif ev == 0x0205:
                    self.menu()
                return 0
            if msg == WM_TIMER and wp == 1:
                threading.Thread(target=self.app.tick, daemon=True).start()
                return 0
            if msg == self.taskbar_msg:
                self.add()
                return 0
        except Exception:
            import traceback
            traceback.print_exc()
        return u32.DefWindowProcW(hwnd, msg, wp, lp)

    def _nid(self):
        nid = NOTIFYICONDATAW()
        nid.cbSize = ctypes.sizeof(NOTIFYICONDATAW)
        nid.hWnd = self.hwnd
        nid.uID = 1
        return nid

    def add(self):
        if not self.icon:
            self.icon = u32.LoadImageW(None, ICO_PATH, 1, 0, 0, 0x10 | 0x40)
        nid = self._nid()
        nid.uFlags = 0x1 | 0x2 | 0x4
        nid.uCallbackMessage = WM_TRAY
        nid.hIcon = self.icon
        nid.szTip = self.app.tip()[:127]
        s32.Shell_NotifyIconW(0, ctypes.byref(nid))

    def update_tip(self):
        if not self.hwnd:
            return
        nid = self._nid()
        nid.uFlags = 0x4
        nid.szTip = self.app.tip()[:127]
        s32.Shell_NotifyIconW(1, ctypes.byref(nid))

    def balloon(self, title, text):
        if not self.hwnd:
            return
        nid = self._nid()
        nid.uFlags = 0x10
        nid.szInfoTitle = title[:63]
        nid.szInfo = text[:255]
        nid.dwInfoFlags = 0x4 if self.icon else 0x1
        s32.Shell_NotifyIconW(1, ctypes.byref(nid))

    def remove(self):
        if self.hwnd:
            s32.Shell_NotifyIconW(2, ctypes.byref(self._nid()))

    def menu(self):
        m = u32.CreatePopupMenu()
        u32.AppendMenuW(m, 0, 1, f"{APP_NAME} penceresini aç")
        u32.AppendMenuW(m, 0, 2, "Yaklaşanları şimdi göster")
        u32.AppendMenuW(m, 0x800, 0, None)
        u32.AppendMenuW(m, 0, 9, "Çıkış")
        pt = W.POINT()
        u32.GetCursorPos(ctypes.byref(pt))
        u32.SetForegroundWindow(self.hwnd)
        cmd = u32.TrackPopupMenu(m, 0x0100 | 0x0020, pt.x, pt.y, 0, self.hwnd, None)
        u32.PostMessageW(self.hwnd, WM_NULL, 0, 0)
        u32.DestroyMenu(m)
        if cmd == 1:
            threading.Thread(target=self.app.open_window, daemon=True).start()
        elif cmd == 2:
            threading.Thread(target=lambda: self.app.notify(force=True), daemon=True).start()
        elif cmd == 9:
            self.app.quit()


# ---------------------------------------------------------------- uygulama
class App:
    def __init__(self, background=False):
        self.background = background
        self.st = load_settings()
        self.real = Store(DB_PATH)
        self.demo = None
        self.tray = Tray(self)
        self.url = None
        self.last_backup = None

    @property
    def store(self):
        return self.demo or self.real

    def set_demo(self, on):
        if on and not self.demo:
            try:
                if os.path.exists(DEMO_PATH):
                    os.remove(DEMO_PATH)
            except OSError:
                pass
            s = Store(DEMO_PATH)
            seed_demo(s)
            self.demo = s
        elif not on and self.demo:
            d, self.demo = self.demo, None
            d.close()
            try:
                os.remove(DEMO_PATH)
            except OSError:
                pass

    # ---- hatirlatma
    def due_list(self, store=None):
        store = store or self.real
        t = date.today()
        out = []
        for it in store.items():
            if not it.get("aktif"):
                continue
            v = pdate(it.get("vade"))
            if not v:
                continue
            days = (v - t).days
            if it["tekrar"] == "yok" and it.get("baslangic") and it.get("sure_ay") and days < 0:
                continue  # biten garanti her gun hatirlatilmaz
            th = it.get("gun_once")
            if th is None:
                th = (self.st["gun_once_belge"] if it["tur"] in BELGE_TURLERI else
                      self.st["gun_once_resmi"] if it["tur"] == "resmi" else self.st["gun_once_odeme"])
            if it.get("otomatik") and days >= 0:
                th = min(th, 1)
            if days <= th:
                out.append((days, it))
        out.sort(key=lambda x: x[0])
        return out

    def tip(self):
        try:
            dl = self.due_list()
        except Exception:
            return APP_NAME
        late = sum(1 for d, _ in dl if d < 0)
        soon = len(dl) - late
        if not dl:
            return f"{APP_NAME} — yaklaşan iş yok"
        parts = []
        if late:
            parts.append(f"{late} gecikmiş")
        if soon:
            parts.append(f"{soon} yaklaşan")
        return f"{APP_NAME} — " + ", ".join(parts)

    @staticmethod
    def when_text(days):
        if days < -1:
            return f"{-days} gün gecikti"
        if days == -1:
            return "dün geçti"
        if days == 0:
            return "bugün"
        if days == 1:
            return "yarın"
        return f"{days} gün sonra"

    def notify(self, force=False):
        st = self.st
        if not force and not st.get("bildirim", True):
            return
        if not force:
            try:
                hh, mm = (int(x) for x in str(st.get("bildirim_saat", "09:00")).split(":")[:2])
            except ValueError:
                hh, mm = 9, 0
            if datetime.now().time() < datetime.now().replace(hour=hh, minute=mm).time():
                return
        today = date.today().isoformat()
        sent = self.real.get_info("bildirim_son", {}) or {}
        dl = self.due_list()
        todo = dl if force else [(d, it) for d, it in dl if sent.get(str(it["id"])) != today]
        if not todo:
            if force:
                self.tray.balloon(APP_NAME, "Yaklaşan ödeme ya da son tarih yok.")
            return
        lines = []
        for d, it in todo[:4]:
            if d < 0:
                w = f"{-d} gün gecikti" if it["tur"] in ("odeme", "resmi", "diger") else f"süresi {-d} gün önce doldu"
            else:
                w = self.when_text(d) + (" bitiyor" if it["tur"] in BELGE_TURLERI else
                                         " tahsil edilecek" if it.get("yon") == "tahsilat" else "")
            if it.get("ilgili"):
                w = f"({it['ilgili']}) " + w
            amt = f" · {fmt_money(it['tutar'], it.get('para') or 'TL')}" if it.get("tutar") else ""
            lines.append(f"{it['ad']}: {w}{amt}")
        if len(todo) > 4:
            lines.append(f"... ve {len(todo) - 4} kayıt daha")
        late = sum(1 for d, _ in todo if d < 0)
        title = f"{len(todo)} hatırlatma" + (f" ({late} gecikmiş)" if late else "")
        self.tray.balloon(title, "\n".join(lines))
        for _, it in todo:
            sent[str(it["id"])] = today
        sent = {k: v for k, v in sent.items() if v >= (date.today() - timedelta(days=3)).isoformat()}
        self.real.set_info("bildirim_son", sent)
        olay(f"Bildirim: {title}")

    def tick(self):
        try:
            self.tray.update_tip()
            self.notify()
            if self.last_backup != date.today():
                self.real.backup()
                self.last_backup = date.today()
        except Exception:
            import traceback
            traceback.print_exc()

    # ---- pencere / cikis
    def open_window(self):
        open_window(self.url)

    def quit(self):
        olay("Çıkış")
        close_stale_window()
        try:
            self.tray.remove()
        except Exception:
            pass
        try:
            self.real.backup()
        except Exception:
            pass
        try:
            os.remove(PORT_FILE)
        except OSError:
            pass
        os._exit(0)

    def run(self):
        olay(f"Başladı (sürüm {VERSION})")
        self.url = start_server(self)
        self.tray.start()
        self.tray.ready.wait(5)
        close_stale_window()  # onceki surumden kalan pencere eski anahtarla calisamaz
        if not self.background:
            self.open_window()
        time.sleep(3)
        self.tick()
        while True:
            time.sleep(3600)


APP = None


# ---------------------------------------------------------------- HTTP sunucu
class Handler(BaseHTTPRequestHandler):
    server_version = APP_ID

    def log_message(self, *a):
        pass

    def _host_ok(self):
        return (self.headers.get("Host") or "").split(":")[0] in ("127.0.0.1", "localhost")

    def _send(self, code, body, ctype="application/json; charset=utf-8", extra=None):
        if isinstance(body, (dict, list)):
            body = json.dumps(body, ensure_ascii=False).encode("utf-8")
        elif isinstance(body, str):
            body = body.encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        for k, v in (extra or {}).items():
            self.send_header(k, v)
        self.end_headers()
        try:
            self.wfile.write(body)
        except OSError:
            pass

    @staticmethod
    def _disp(name, inline=False):
        q = urllib.parse.quote(name)
        ascii_name = re.sub(r"[^A-Za-z0-9._-]", "_", name)
        return f"{'inline' if inline else 'attachment'}; filename=\"{ascii_name}\"; filename*=UTF-8''{q}"

    def do_GET(self):
        if not self._host_ok():
            return self._send(403, {"hata": "yasak"})
        u = urllib.parse.urlparse(self.path)
        qs = urllib.parse.parse_qs(u.query)
        if u.path == "/favicon.ico":
            with open(ICO_PATH, "rb") as f:
                return self._send(200, f.read(), "image/x-icon")
        if (qs.get("t") or [""])[0] != TOKEN:
            return self._send(403, f"Bu sayfa yalnızca {APP_NAME} uygulamasından açılabilir.", "text/plain; charset=utf-8")
        s = APP.store
        if u.path == "/":
            with open(HTML_PATH, encoding="utf-8") as f:
                html = f.read().replace("__TOKEN__", TOKEN).replace("__VERSION__", VERSION)
            return self._send(200, html, "text/html; charset=utf-8")
        if u.path == "/ek":
            try:
                e = s.attachment(int((qs.get("id") or ["0"])[0]))
            except ValueError:
                e = None
            if not e:
                return self._send(404, "Ek bulunamadı", "text/plain; charset=utf-8")
            inline = (e["mime"] or "").startswith(("image/", "application/pdf", "text/"))
            return self._send(200, bytes(e["veri"]), e["mime"] or "application/octet-stream",
                              {"Content-Disposition": self._disp(e["ad"] or "ek", inline)})
        if u.path == "/disa":
            tur = (qs.get("tur") or ["json"])[0]
            stamp = f"{datetime.now():%Y-%m-%d}"
            if tur == "sablon":
                return self._send(200, template_xlsx(),
                                  "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                  {"Content-Disposition": self._disp("Hayat İdaresi aktarım şablonu.xlsx")})
            if tur == "xlsx":
                return self._send(200, export_xlsx(s),
                                  "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                                  {"Content-Disposition": self._disp(f"Hayat İdaresi {stamp}.xlsx")})
            data = json.dumps(s.export_dict(), ensure_ascii=False, indent=1).encode("utf-8")
            return self._send(200, data, "application/json; charset=utf-8",
                              {"Content-Disposition": self._disp(f"Hayat İdaresi yedek {stamp}.json")})
        self._send(404, {"hata": "yok"})

    def do_POST(self):
        if not self._host_ok():
            return self._send(403, {"hata": "yasak"})
        u = urllib.parse.urlparse(self.path)
        qs = urllib.parse.parse_qs(u.query)
        if (qs.get("t") or [""])[0] != TOKEN:
            return self._send(403, {"hata": "yetkisiz"})
        n = int(self.headers.get("Content-Length") or 0)
        if n > MAX_EK * 2:
            return self._send(413, {"hata": "Dosya çok büyük"})
        raw = self.rfile.read(n) if n else b""
        try:
            if u.path == "/yukle":
                if len(raw) > MAX_EK:
                    return self._send(413, {"hata": "Ek en fazla 20 MB olabilir"})
                iid = int((qs.get("kayit") or ["0"])[0])
                ad = (qs.get("ad") or ["ek"])[0]
                mime = self.headers.get("Content-Type") or "application/octet-stream"
                if not APP.store.item(iid):
                    return self._send(404, {"hata": "Kayıt bulunamadı"})
                return self._send(200, {"id": APP.store.add_attachment(iid, ad, mime, raw)})
            if not u.path.startswith("/api/"):
                return self._send(404, {"hata": "yok"})
            body = json.loads(raw.decode("utf-8") or "{}")
            res = api(u.path[5:], body)
            return self._send(200, res if res is not None else {"ok": True})
        except ValueError as e:
            return self._send(400, {"hata": str(e)})
        except Exception as e:
            import traceback
            traceback.print_exc()
            return self._send(500, {"hata": f"Beklenmeyen hata: {e}"})


def api(op, b):
    app = APP
    s = app.store
    if op == "durum":
        return {"kayitlar": s.items(), "odemeler": s.payments(), "ayarlar": app.st, "surum": VERSION,
                "ornek": bool(app.demo), "baslangic": startup_enabled(), "veri_klasoru": APP_DIR,
                "bugun": date.today().isoformat(), "son_yedek": last_backup_name(),
                "kurulu": getattr(sys, "frozen", False)}
    if op == "kaydet":
        iid = s.save_item(b)
        app.tray.update_tip()
        return {"id": iid}
    if op == "sil":
        s.delete_item(int(b["id"]))
        app.tray.update_tip()
        return None
    if op == "odendi":
        pid = s.pay(int(b["id"]), b.get("tarih"), b.get("tutar"), b.get("notlar"), b.get("islem") or "odeme",
                    b.get("yeni_vade"))
        app.tray.update_tip()
        return {"odeme_id": pid}
    if op == "geri_al":
        s.undo_pay(int(b["id"]))
        app.tray.update_tip()
        return None
    if op == "aktif":
        s.patch(int(b["id"]), aktif=1 if b.get("aktif") else 0)
        app.tray.update_tip()
        return None
    if op == "kontrol":  # abonelik: hala kullaniyorum
        s.patch(int(b["id"]), son_kontrol=date.today().isoformat())
        return None
    if op == "ek_sil":
        s.delete_attachment(int(b["id"]))
        return None
    if op == "ayar":
        for k, v in (b or {}).items():
            if k in DEFAULTS:
                app.st[k] = v
        save_settings(app.st)
        app.tray.update_tip()
        return {"ayarlar": app.st}
    if op == "baslangic":
        set_startup(bool(b.get("acik")))
        return {"baslangic": startup_enabled()}
    if op == "paket":  # vergi takvimi
        var = {(it["ad"], it["tur"]) for it in s.items()}
        n = 0
        for r in vergi_takvimi():
            if (r["ad"], r["tur"]) not in var:
                if b.get("sorumlu"):
                    r["sorumlu"] = b["sorumlu"]
                s.save_item(r)
                n += 1
        app.tray.update_tip()
        return {"adet": n}
    if op == "dosya_oku":  # Excel/CSV onizleme
        import base64
        raw = base64.b64decode(b.get("veri") or "")
        if len(raw) > MAX_EK:
            raise ValueError("Dosya 20 MB'tan büyük")
        try:
            sheets = read_table_file(b.get("ad") or "", raw)
        except (zipfile.BadZipFile, KeyError, ValueError) as e:
            raise ValueError(f"Dosya okunamadı: {e}. Excel (.xlsx) ya da CSV seçin (.xls desteklenmez).")
        return {"sayfalar": [{"ad": n, "satirlar": r} for n, r in sheets]}
    if op == "toplu_ekle":
        n, errs = 0, []
        for i, r in enumerate(b.get("kayitlar") or []):
            try:
                s.save_item(r)
                n += 1
            except ValueError as e:
                errs.append(f"{i + 1}. satır: {e}")
        app.tray.update_tip()
        return {"adet": n, "hatalar": errs[:50]}
    if op == "ornek":
        app.set_demo(bool(b.get("acik")))
        return {"ornek": bool(app.demo)}
    if op == "ice_aktar":
        n = s.import_dict(b.get("veri"), replace=bool(b.get("degistir")))
        app.tray.update_tip()
        return {"adet": n}
    if op == "yedek_al":
        name = f"hayat_elle_{datetime.now():%Y%m%d_%H%M%S}.db"
        app.real.backup(force_name=name)
        return {"ad": name}
    if op == "klasor_ac":
        p = BACKUP_DIR if b.get("yedek") else APP_DIR
        os.makedirs(p, exist_ok=True)
        subprocess.Popen(["explorer.exe", p])
        return None
    if op == "bildirim_dene":
        app.notify(force=True)
        return None
    if op == "cikis":
        threading.Thread(target=lambda: (time.sleep(0.3), app.quit()), daemon=True).start()
        return None
    raise ValueError(f"Bilinmeyen işlem: {op}")


def last_backup_name():
    try:
        fs = sorted(f for f in os.listdir(BACKUP_DIR) if f.startswith("hayat_") and f.endswith(".db"))
        if not fs:
            return None
        p = os.path.join(BACKUP_DIR, fs[-1])
        return datetime.fromtimestamp(os.path.getmtime(p)).strftime("%d.%m.%Y %H:%M")
    except OSError:
        return None


def write_port_file(url):
    tmp = PORT_FILE + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump({"url": url, "pid": os.getpid()}, f)
    os.replace(tmp, PORT_FILE)


def start_server(app):
    global APP
    APP = app

    class _Srv(ThreadingHTTPServer):
        allow_reuse_address = False
        daemon_threads = True

        def server_bind(self):
            import socket
            if hasattr(socket, "SO_EXCLUSIVEADDRUSE"):
                self.socket.setsockopt(socket.SOL_SOCKET, socket.SO_EXCLUSIVEADDRUSE, 1)
            super().server_bind()

    srv = None
    for port in (47461, 47462, 47463, 47464, 0):
        try:
            srv = _Srv(("127.0.0.1", port), Handler)
            break
        except OSError:
            continue
    url = f"http://127.0.0.1:{srv.server_address[1]}/?t={TOKEN}"
    write_port_file(url)
    threading.Thread(target=srv.serve_forever, daemon=True, name="sunucu").start()
    return url


def find_browser():
    for base in (os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)"),
                 os.environ.get("ProgramFiles", r"C:\Program Files"), os.environ.get("LOCALAPPDATA", "")):
        for rel in (r"Microsoft\Edge\Application\msedge.exe", r"Google\Chrome\Application\chrome.exe"):
            pth = os.path.join(base, rel)
            if os.path.isfile(pth):
                return pth
    return None


def find_app_window():
    found = []
    enum_proc = ctypes.WINFUNCTYPE(W.BOOL, W.HWND, LPARAM)

    def cb(hwnd, _):
        if u32.IsWindowVisible(hwnd):
            n = u32.GetWindowTextLengthW(hwnd)
            if 0 < n < 64:
                buf = ctypes.create_unicode_buffer(n + 1)
                u32.GetWindowTextW(hwnd, buf, n + 1)
                if buf.value == APP_NAME and process_name(hwnd) in ("msedge.exe", "chrome.exe"):
                    found.append(hwnd)
                    return False
        return True
    u32.EnumWindows(enum_proc(cb), 0)
    return found[0] if found else None


def close_stale_window():
    try:
        hwnd = find_app_window()
        if hwnd:
            u32.PostMessageW(hwnd, 0x0010, 0, 0)  # WM_CLOSE
            end = time.time() + 5
            while time.time() < end and find_app_window():
                time.sleep(0.2)
    except Exception:
        pass


def open_window(url):
    try:
        hwnd = find_app_window()
        if hwnd:
            force_foreground(hwnd)
            return
    except Exception:
        pass
    try:
        u32.AllowSetForegroundWindow(0xFFFFFFFF)
    except Exception:
        pass
    br = find_browser()
    if not br:
        import webbrowser
        webbrowser.open(url)
        return
    profile = os.path.join(APP_DIR, "pencere")
    subprocess.Popen([br, f"--app={url}", f"--user-data-dir={profile}", "--no-first-run",
                      "--no-default-browser-check", "--disable-sync", "--disable-features=Translate,msEdgeSidebarV2",
                      "--window-size=1320,860", "--lang=tr"], creationflags=NO_WINDOW)
    end = time.time() + 8
    while time.time() < end:
        time.sleep(0.25)
        try:
            hwnd = find_app_window()
        except Exception:
            hwnd = None
        if hwnd:
            time.sleep(0.3)
            force_foreground(hwnd)
            return


def setup_error_log():
    import traceback
    os.makedirs(APP_DIR, exist_ok=True)
    log = open(os.path.join(APP_DIR, "hata.log"), "a", encoding="utf-8", buffering=1)
    if sys.stderr is None:
        sys.stderr = log
    if sys.stdout is None:
        sys.stdout = log

    def write(kind, et, ev, tb):
        log.write(f"\n[{datetime.now():%d.%m.%Y %H:%M:%S}] {kind}\n" + "".join(traceback.format_exception(et, ev, tb)))

    sys.excepthook = lambda et, ev, tb: write("hata", et, ev, tb)
    threading.excepthook = lambda a: write(f"is parcacigi {a.thread.name if a.thread else ''}",
                                           a.exc_type, a.exc_value, a.exc_traceback)


def already_running(background):
    name = APP_ID + "_" + hashlib.md5(APP_DIR.lower().encode()).hexdigest()[:12]
    already_running._m = k32.CreateMutexW(None, False, name)
    if "--kuruldu" in sys.argv:
        end = time.time() + 20
        while ctypes.get_last_error() == 183 and time.time() < end:
            k32.CloseHandle(already_running._m)
            time.sleep(0.5)
            already_running._m = k32.CreateMutexW(None, False, name)
    if ctypes.get_last_error() != 183:
        return False
    if not background:
        try:
            with open(PORT_FILE, encoding="utf-8") as f:
                open_window(json.load(f)["url"])
        except Exception:
            import traceback
            traceback.print_exc()
    return True


# ---------------------------------------------------------------- baslangicta calistirma
RUN_KEY = r"Software\Microsoft\Windows\CurrentVersion\Run"
PROG_DIR = os.environ.get("HAYAT_PROGRAM_DIR") or os.path.join(
    os.environ.get("LOCALAPPDATA") or os.path.expanduser("~"), "Programs", APP_ID)
PROG_EXE = os.path.join(PROG_DIR, APP_ID + ".exe")
UNINST_KEY = r"Software\Microsoft\Windows\CurrentVersion\Uninstall\HayatIdaresi"


def startup_cmd():
    if getattr(sys, "frozen", False):
        exe = PROG_EXE if os.path.isfile(PROG_EXE) else sys.executable
        return f'"{exe}" --arka'
    exe = sys.executable
    pw = os.path.join(os.path.dirname(exe), "pythonw.exe")
    return f'"{pw if os.path.isfile(pw) else exe}" "{os.path.abspath(__file__)}" --arka'


def startup_enabled():
    import winreg
    try:
        with winreg.OpenKey(winreg.HKEY_CURRENT_USER, RUN_KEY) as k:
            winreg.QueryValueEx(k, APP_ID)
            return True
    except OSError:
        return False


def set_startup(on):
    import winreg
    with winreg.OpenKey(winreg.HKEY_CURRENT_USER, RUN_KEY, 0, winreg.KEY_SET_VALUE) as k:
        if on:
            winreg.SetValueEx(k, APP_ID, 0, winreg.REG_SZ, startup_cmd())
        else:
            try:
                winreg.DeleteValue(k, APP_ID)
            except OSError:
                pass


# ---------------------------------------------------------------- kurulum / kaldirma
def special_folder(csidl):
    buf = ctypes.create_unicode_buffer(520)
    ctypes.windll.shell32.SHGetFolderPathW(None, csidl, None, 0, buf)
    return buf.value


def shortcut_paths():
    base = os.environ.get("HAYAT_SHORTCUT_DIR")
    if base:
        return [os.path.join(base, "Masaustu", APP_NAME + ".lnk"), os.path.join(base, "Baslat", APP_NAME + ".lnk")]
    return [os.path.join(special_folder(0x10), APP_NAME + ".lnk"), os.path.join(special_folder(0x02), APP_NAME + ".lnk")]


def make_shortcut(lnk, target):
    """WScript.Shell Turkce harfli adi bozabildigi icin once ASCII adla kaydedip sonra yeniden adlandirir."""
    os.makedirs(os.path.dirname(lnk), exist_ok=True)
    tmp = os.path.join(os.path.dirname(lnk), APP_ID + "_gecici.lnk")
    q = lambda x: "'" + x.replace("'", "''") + "'"
    ps = (f"$s=(New-Object -ComObject WScript.Shell).CreateShortcut({q(tmp)}); $s.TargetPath={q(target)}; "
          f"$s.WorkingDirectory={q(os.path.dirname(target))}; $s.IconLocation={q(target + ',0')}; "
          f"$s.Description='Son tarih ve ödeme takvimi'; $s.Save()")
    subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-Command", ps], creationflags=NO_WINDOW,
                   capture_output=True, timeout=60)
    if os.path.isfile(tmp):
        os.replace(tmp, lnk)
    return os.path.isfile(lnk)


def register_uninstall():
    import winreg
    with winreg.CreateKey(winreg.HKEY_CURRENT_USER, UNINST_KEY) as k:
        for n, v in {"DisplayName": APP_NAME, "DisplayVersion": VERSION, "Publisher": APP_NAME,
                     "DisplayIcon": PROG_EXE, "InstallLocation": PROG_DIR,
                     "UninstallString": f'"{PROG_EXE}" --kaldir',
                     "Comments": "Son tarih ve ödeme takvimi"}.items():
            winreg.SetValueEx(k, n, 0, winreg.REG_SZ, v)
        for n in ("NoModify", "NoRepair"):
            winreg.SetValueEx(k, n, 0, winreg.REG_DWORD, 1)
        winreg.SetValueEx(k, "EstimatedSize", 0, winreg.REG_DWORD, os.path.getsize(PROG_EXE) // 1024)


def kill_other_copies():
    me, parent = os.getpid(), os.getppid()
    ps = (f"Get-CimInstance Win32_Process -Filter \"Name='{APP_ID}.exe'\" | ? {{ $_.ProcessId -ne {me} -and "
          f"$_.ProcessId -ne {parent} -and $_.ExecutablePath -eq '{PROG_EXE}' }} | % {{ Stop-Process -Id $_.ProcessId -Force }}")
    subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-Command", ps], creationflags=NO_WINDOW,
                   capture_output=True, timeout=30)
    time.sleep(1)
    try:
        os.remove(PORT_FILE)
    except OSError:
        pass


def stop_running(wait=10):
    try:
        with open(PORT_FILE, encoding="utf-8") as f:
            info = json.load(f)
        api_url = info["url"].replace("/?t=", "/api/cikis?t=")
        urllib.request.urlopen(urllib.request.Request(api_url, data=b"{}", method="POST"), timeout=3).read()
    except Exception:
        kill_other_copies()
        return
    end = time.time() + wait
    while time.time() < end and os.path.exists(PORT_FILE):
        time.sleep(0.2)
    time.sleep(0.5)


def installed():
    return getattr(sys, "frozen", False) and os.path.normcase(os.path.abspath(sys.executable)) == os.path.normcase(PROG_EXE)


def install_self():
    try:
        os.makedirs(PROG_DIR, exist_ok=True)
        stop_running()
        for _ in range(25):
            try:
                shutil.copy2(sys.executable, PROG_EXE)
                break
            except PermissionError:
                time.sleep(0.2)
        else:
            return False
        for lnk in shortcut_paths():
            make_shortcut(lnk, PROG_EXE)
        register_uninstall()
        if startup_enabled():
            set_startup(True)
        spawn_self([PROG_EXE, "--kuruldu"], cwd=PROG_DIR)
        return True
    except Exception:
        import traceback
        traceback.print_exc()
        return False


def uninstall(silent=False):
    import winreg
    keep = True
    if not silent:
        r = ctypes.windll.user32.MessageBoxW(
            None, f"{APP_NAME} bu bilgisayardan kaldırılsın mı?\n\nKayıtlarınız, ödeme geçmişiniz ve ekleriniz de "
                  "silinsin mi?\n\nEvet: her şeyi sil\nHayır: uygulamayı kaldır, verileri sakla (yeniden kurunca geri "
                  "gelir)\nİptal: vazgeç", f"{APP_NAME}'ni kaldır", 0x3 | 0x20 | 0x100)
        if r == 2:
            return
        keep = r != 6
    stop_running()
    try:
        set_startup(False)
    except OSError:
        pass
    for lnk in shortcut_paths():
        try:
            os.remove(lnk)
        except OSError:
            pass
    try:
        winreg.DeleteKey(winreg.HKEY_CURRENT_USER, UNINST_KEY)
    except OSError:
        pass
    if not keep:
        shutil.rmtree(APP_DIR, ignore_errors=True)
    if not silent:
        ctypes.windll.user32.MessageBoxW(None, f"{APP_NAME} kaldırıldı." + (" Verileriniz saklandı." if keep else ""),
                                         APP_NAME, 0x40)
    if os.path.isdir(PROG_DIR):
        subprocess.Popen(f'cmd /c ping 127.0.0.1 -n 4 >nul & rmdir /s /q "{PROG_DIR}"', creationflags=NO_WINDOW,
                         cwd=os.environ.get("TEMP") or "C:\\")


def main():
    background = "--arka" in sys.argv
    setup_error_log()
    if "--kaldir" in sys.argv:
        uninstall(silent="--sessiz" in sys.argv)
        return
    if "--kuruldu" in sys.argv:
        time.sleep(0.5)
    elif getattr(sys, "frozen", False) and not installed() and "--kurma" not in sys.argv:
        if install_self():
            return
    if already_running(background):
        return
    try:
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass
    App(background).run()


if __name__ == "__main__":
    main()
