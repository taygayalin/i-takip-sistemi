# -*- coding: utf-8 -*-
"""
'Yenilendi' elle işaretleri: yerel depo (sqlite) + PC/telefon arasında birleştirme.
tkinter / ağ gerektirmez.

Her işaret: anahtar -> (durum 1/0, zaman ms). 1 = yenilendi, 0 = yenilenmedi (otomatik tespiti geçersiz kılar).
Çakışmada en yeni zaman kazanır (son yazan kazanır).
"""
import time


def tablo_olustur(conn):
    conn.execute("""
        CREATE TABLE IF NOT EXISTS yenilendi_isaretleri (
            anahtar TEXT PRIMARY KEY,
            durum INTEGER NOT NULL,
            zaman INTEGER NOT NULL
        )
    """)
    conn.commit()


def simdi_ms():
    return int(time.time() * 1000)


def hepsi(conn):
    """{anahtar: (durum, zaman)}"""
    return {a: (int(d), int(t)) for a, d, t in conn.execute(
        "SELECT anahtar, durum, zaman FROM yenilendi_isaretleri")}


def durumlar(conn):
    """{anahtar: bool} — hatirlatma.yaklasan_policeler için."""
    return {a: bool(d) for a, (d, _t) in hepsi(conn).items()}


def ayarla(conn, anahtar, durum, zaman=None):
    zaman = int(zaman if zaman is not None else simdi_ms())
    conn.execute(
        "INSERT INTO yenilendi_isaretleri (anahtar, durum, zaman) VALUES (?,?,?) "
        "ON CONFLICT(anahtar) DO UPDATE SET durum=excluded.durum, zaman=excluded.zaman",
        (anahtar, 1 if durum else 0, zaman))
    conn.commit()
    return zaman


def birlestir(yerel, uzak):
    """
    yerel: {anahtar: (durum, zaman)}, uzak: {anahtar: (durum, zaman)}.
    Döner: (yerele_yaz, uzaga_yaz) — her biri {anahtar: (durum, zaman)}.
    """
    yerele, uzaga = {}, {}
    for a, (d, t) in uzak.items():
        y = yerel.get(a)
        if y is None or t > y[1]:
            yerele[a] = (d, t)
    for a, (d, t) in yerel.items():
        u = uzak.get(a)
        if u is None or t > u[1]:
            uzaga[a] = (d, t)
    return yerele, uzaga


def yerele_uygula(conn, yerele):
    for a, (d, t) in yerele.items():
        conn.execute(
            "INSERT INTO yenilendi_isaretleri (anahtar, durum, zaman) VALUES (?,?,?) "
            "ON CONFLICT(anahtar) DO UPDATE SET durum=excluded.durum, zaman=excluded.zaman "
            "WHERE excluded.zaman > yenilendi_isaretleri.zaman",
            (a, 1 if d else 0, int(t)))
    conn.commit()
