# -*- coding: utf-8 -*-
"""
Sigortalı (müşteri) listesi: poliçeleri ünvana göre gruplar, her grubun içinde
Başlama Tarihi'ne göre (eskiden yeniye) sıralar. tkinter / ağ gerektirmez.

Hem PC sekmesi hem telefon senkronu aynı fonksiyonları kullanır.
"""
import json
import re

import hatirlatma

# Firestore belgesi ~1 MiB ile sınırlı; metin alanını bunun altında tutmak için
# her parça en fazla bu kadar UTF-8 bayt olur.
PARCA_EN_FAZLA_BAYT = 700_000

_TR_ALFABE = "0123456789aâbcçdefgğhıiîjklmnoöprsştuûüvyz"
_TR_SIRA = {c: i for i, c in enumerate(_TR_ALFABE)}


def ad_anahtari(unvan):
    """Aynı kişinin farklı yazılışlarını (boşluk/büyük-küçük harf) birleştirmek için."""
    s = re.sub(r"\s+", " ", str(unvan or "").strip())
    s = s.replace("İ", "i").replace("I", "ı")
    return s.lower()


_ASCII = str.maketrans({"ç": "c", "ğ": "g", "ı": "i", "ö": "o", "ş": "s", "ü": "u", "â": "a", "î": "i", "û": "u"})


def ara_anahtari(metin):
    """Arama için: Türkçe karakterler ASCII'ye indirgenir (cagl -> ÇAĞLAR'ı bulur); harf ve boşluk duyarsız."""
    return ad_anahtari(metin).translate(_ASCII)


def siralama_anahtari(unvan):
    """Türkçe alfabe sırası (Ç, Ğ, İ, Ö, Ş, Ü yerinde)."""
    return [_TR_SIRA.get(c, 100 + ord(c)) for c in ad_anahtari(unvan)]


def _r2(x):
    return round(float(x or 0), 2)


def gruplari_hazirla(satirlar):
    """
    satirlar: (unvan, police_no, plaka, sirket, police_turu, baslama_tarihi, net_prim, tali_tutar) demetleri.
    Döner: [{"unvan", "adet", "net_prim", "tali", "policeler": [...]}] — ünvana göre A→Z;
    policeler Başlama Tarihi'ne göre eskiden yeniye (tarihsizler en sonda).
    """
    gruplar = {}
    for unvan, pno, plaka, sirket, tur, baslama, net, tali in satirlar:
        anahtar = ad_anahtari(unvan) or "(belirsiz)"
        g = gruplar.get(anahtar)
        if g is None:
            gorunen = re.sub(r"\s+", " ", str(unvan or "").strip()) or "(Belirsiz)"
            g = gruplar[anahtar] = {"unvan": gorunen, "policeler": []}
        bas = hatirlatma.parse_tarih(baslama)
        bit = hatirlatma.add_one_year(bas) if bas else None
        g["policeler"].append({
            "baslama": bas, "bitis": bit,
            "sirket": (sirket or "").strip(), "tur": (tur or "").strip(),
            "plaka": (plaka or "").strip(), "police_no": str(pno or "").strip(),
            "net_prim": _r2(net), "tali": _r2(tali),
        })
    sonuc = []
    for anahtar in sorted(gruplar, key=lambda k: siralama_anahtari(gruplar[k]["unvan"])):
        g = gruplar[anahtar]
        # tarihsizler sona; eşit tarihte poliçe no / plaka ile kararlı sıra
        g["policeler"].sort(key=lambda p: (p["baslama"] is None,
                                           p["baslama"].toordinal() if p["baslama"] else 0,
                                           p["police_no"], p["plaka"]))
        g["adet"] = len(g["policeler"])
        g["net_prim"] = _r2(sum(p["net_prim"] for p in g["policeler"]))
        g["tali"] = _r2(sum(p["tali"] for p in g["policeler"]))
        sonuc.append(g)
    return sonuc


def sigortali_satirlari(conn):
    return conn.execute(
        "SELECT unvan, police_no, plaka, sirket, police_turu, baslama_tarihi, net_prim, tali_komisyon_tutari "
        "FROM policeler"
    ).fetchall()


def gruplari_getir(conn):
    return gruplari_hazirla(sigortali_satirlari(conn))


def _kompakt(g):
    """Telefon için küçük JSON: [ünvan, [[başlama, bitiş, şirket, tür, plaka, poliçeNo, net, tali], ...]]"""
    return [g["unvan"], [[p["baslama"].isoformat() if p["baslama"] else "",
                          p["bitis"].isoformat() if p["bitis"] else "",
                          p["sirket"], p["tur"], p["plaka"], p["police_no"], p["net_prim"], p["tali"]]
                         for p in g["policeler"]]]


def parcalara_bol(gruplar, en_fazla_bayt=PARCA_EN_FAZLA_BAYT):
    """Grupları, her biri bir JSON dizisi metni olan parçalara böler (grup sınırlarında)."""
    parcalar, simdiki, boyut = [], [], 2
    for g in gruplar:
        s = json.dumps(_kompakt(g), ensure_ascii=False, separators=(",", ":"))
        b = len(s.encode("utf-8")) + 1
        if simdiki and boyut + b > en_fazla_bayt:
            parcalar.append("[" + ",".join(simdiki) + "]")
            simdiki, boyut = [], 2
        simdiki.append(s)
        boyut += b
    if simdiki or not parcalar:
        parcalar.append("[" + ",".join(simdiki) + "]")
    return parcalar
