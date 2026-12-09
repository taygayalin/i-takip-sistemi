# -*- coding: utf-8 -*-
"""
Poliçe bitiş tarihi hatırlatma mantığı (tkinter / ağ gerektirmez).

Bitiş tarihi = Başlama Tarihi + 1 yıl (Sofis raporunda ayrı bir bitiş sütunu yok).

Gereksiz uyarıları azaltmak için:
  * Net Prim <= 0 olan satırlar (iptal / iade) hatırlatma dışıdır.
  * Aynı poliçenin zeyilname satırları (aynı Poliçe No + Başlama + Plaka)
    tek poliçe sayılır (en yüksek primli satır alınır).
  * "Yenilenmiş" poliçeler işaretlenir: aynı plaka + poliçe türü (plakası
    yoksa aynı ünvan + tür + şirket) için, bitişe yakın yeni bir başlama
    tarihli poliçe varsa eski poliçe 'yenilendi' sayılır.
"""
import datetime
import re

DATE_FMT = "%d.%m.%Y"
VARSAYILAN_ESIK_GUN = 15


def add_one_year(d):
    """Takvim yılı olarak +1 yıl (29 Şubat -> 28 Şubat)."""
    try:
        return d.replace(year=d.year + 1)
    except ValueError:
        return d.replace(year=d.year + 1, day=28)


def parse_tarih(s):
    if s is None:
        return None
    if isinstance(s, datetime.datetime):
        return s.date()
    if isinstance(s, datetime.date):
        return s
    s = str(s).strip()
    for fmt in (DATE_FMT, "%Y-%m-%d"):
        try:
            return datetime.datetime.strptime(s[:10], fmt).date()
        except ValueError:
            continue
    return None


def norm_plaka(p):
    if not p:
        return ""
    p = re.sub(r"[^0-9A-Za-z]", "", str(p)).upper()
    return p.lstrip("0")


def _norm_text(s):
    return " ".join(str(s or "").split()).casefold()


def policeleri_hazirla(satirlar):
    """satirlar: (unvan, police_no, plaka, sirket, tur, baslama_str, net_prim) listesi.
    Geçerli, tekilleştirilmiş poliçe sözlükleri döndürür (bitiş tarihi hesaplı)."""
    tekil = {}
    for unvan, pno, plaka, sirket, tur, bas_s, net in satirlar:
        bas = parse_tarih(bas_s)
        if bas is None or net is None or net <= 0:
            continue
        key = (str(pno), bas, norm_plaka(plaka))
        mevcut = tekil.get(key)
        if mevcut is not None and mevcut["net_prim"] >= net:
            continue
        tekil[key] = {
            "unvan": (unvan or "").strip(),
            "police_no": str(pno),
            "plaka": (plaka or "") if plaka else "",
            "sirket": sirket or "",
            "tur": tur or "",
            "baslama": bas,
            "bitis": add_one_year(bas),
            "net_prim": float(net),
        }
    return list(tekil.values())


def _grup_anahtari(p):
    pl = norm_plaka(p["plaka"])
    if pl:
        return ("P", pl, _norm_text(p["tur"]))
    return ("U", _norm_text(p["unvan"]), _norm_text(p["tur"]), _norm_text(p["sirket"]))


def yenilenmis_isaretle(policeler):
    gruplar = {}
    for p in policeler:
        gruplar.setdefault(_grup_anahtari(p), []).append(p)
    for lst in gruplar.values():
        for p in lst:
            p["yenilendi"] = any(
                q is not p
                and (q["baslama"] - p["baslama"]).days >= 180
                and q["baslama"] <= p["bitis"] + datetime.timedelta(days=60)
                for q in lst
            )
    return policeler


def yaklasan_policeler(satirlar, bugun=None, esik_gun=VARSAYILAN_ESIK_GUN, ekstra_pencere=0):
    """Bitişine 0..(esik_gun+ekstra_pencere) gün kalan poliçeleri, kalan güne göre
    sıralı döndürür. Her sözlükte 'kalan' ve 'yenilendi' alanı bulunur."""
    bugun = bugun or datetime.date.today()
    liste = yenilenmis_isaretle(policeleri_hazirla(satirlar))
    sonuc = []
    for p in liste:
        kalan = (p["bitis"] - bugun).days
        if 0 <= kalan <= esik_gun + ekstra_pencere:
            p = dict(p)
            p["kalan"] = kalan
            sonuc.append(p)
    sonuc.sort(key=lambda p: (p["kalan"], p["unvan"]))
    return sonuc


def uyari_sayisi(yaklasan, esik_gun):
    """Popup/toast için: yenilenmemiş ve eşik içindeki poliçeler."""
    return [p for p in yaklasan if p["kalan"] <= esik_gun and not p["yenilendi"]]


def uyari_metni(uyarilar, esik_gun, en_cok=8):
    satirlar = [f"Bitimine {esik_gun} gün veya daha az kalan {len(uyarilar)} poliçe var:\n"]
    for p in uyarilar[:en_cok]:
        k = "BUGÜN" if p["kalan"] == 0 else f"{p['kalan']} gün"
        ek = f" - {p['plaka']}" if p["plaka"] else ""
        satirlar.append(f"• {k}: {p['unvan']} ({p['tur']}{ek})")
    if len(uyarilar) > en_cok:
        satirlar.append(f"… ve {len(uyarilar) - en_cok} poliçe daha")
    return "\n".join(satirlar)
