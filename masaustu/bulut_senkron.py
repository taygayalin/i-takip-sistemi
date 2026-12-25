# -*- coding: utf-8 -*-
"""
Firebase (Auth + Firestore) ile telefon senkronu - yalnızca Python standart kütüphanesi.

Masaüstü uygulama, özet verileri (aylık/yıllık toplamlar + yaklaşan poliçe bitişleri)
Firestore'daki TEK bir dokümana ("snapshot/latest") yazar. Telefon uygulaması bu
dokümanı gerçek zamanlı dinler. Tüm poliçe satırları buluta gönderilmez.

Kimlik doğrulama: Firebase Authentication e-posta/şifre (REST).
Şifre saklanmaz; ilk girişte alınan refresh token yerel ayar dosyasında tutulur.
"""
import datetime
import json
import os
import time
import urllib.error
import urllib.parse
import urllib.request

import hatirlatma
import sigortali

AUTH_URL = "https://identitytoolkit.googleapis.com/v1/accounts:signInWithPassword"
TOKEN_URL = "https://securetoken.googleapis.com/v1/token"
FIRESTORE_URL = "https://firestore.googleapis.com/v1"
SNAPSHOT_YOLU = "snapshot/latest"
ISARET_YOLU = "snapshot/isaretler"  # elle "yenilendi" isaretleri: PC ve telefon ikisi de yazar
SIGORTALI_ON_EK = "snapshot/sigortali_"  # mevcut Firestore kuralı (snapshot/{doc}) bunları da kapsar
SNAPSHOT_SURUM = 1
YAKLASAN_EKSTRA_GUN = 31     # telefon, eşiği 45 güne kadar çıkarabilsin
YAKLASAN_EN_FAZLA = 1500     # Firestore doküman sınırı (1 MiB) için güvenlik


class BulutHata(Exception):
    pass


# --------------------------------------------------------------------------
# Firestore tipli JSON dönüşümü
# --------------------------------------------------------------------------

def to_fs(v):
    if v is None:
        return {"nullValue": None}
    if isinstance(v, bool):
        return {"booleanValue": v}
    if isinstance(v, int):
        return {"integerValue": str(v)}
    if isinstance(v, float):
        return {"doubleValue": v}
    if isinstance(v, str):
        return {"stringValue": v}
    if isinstance(v, (list, tuple)):
        return {"arrayValue": {"values": [to_fs(x) for x in v]} if v else {}}
    if isinstance(v, dict):
        return {"mapValue": {"fields": {k: to_fs(x) for k, x in v.items()}}}
    raise TypeError(f"Desteklenmeyen tip: {type(v)}")


def from_fs(v):
    if "nullValue" in v:
        return None
    if "booleanValue" in v:
        return v["booleanValue"]
    if "integerValue" in v:
        return int(v["integerValue"])
    if "doubleValue" in v:
        return float(v["doubleValue"])
    if "stringValue" in v:
        return v["stringValue"]
    if "timestampValue" in v:
        return v["timestampValue"]
    if "arrayValue" in v:
        return [from_fs(x) for x in v["arrayValue"].get("values", [])]
    if "mapValue" in v:
        return {k: from_fs(x) for k, x in v["mapValue"].get("fields", {}).items()}
    raise ValueError(f"Bilinmeyen Firestore değeri: {list(v)}")


def doc_to_fields(d):
    return {"fields": {k: to_fs(x) for k, x in d.items()}}


def fields_to_doc(doc):
    return {k: from_fs(x) for k, x in doc.get("fields", {}).items()}


# --------------------------------------------------------------------------
# HTTP + Firebase istemcisi
# --------------------------------------------------------------------------

_HATA_IPUCLARI = {
    "EMAIL_NOT_FOUND": "Bu e-posta ile kullanıcı bulunamadı (Firebase > Authentication > Users bölümünde kullanıcıyı oluşturdunuz mu?).",
    "INVALID_PASSWORD": "Şifre yanlış.",
    "INVALID_LOGIN_CREDENTIALS": "E-posta veya şifre yanlış.",
    "USER_DISABLED": "Bu kullanıcı Firebase'de devre dışı bırakılmış.",
    "API_KEY_INVALID": "API anahtarı geçersiz. Firebase proje ayarlarındaki 'Web API Key' değerini kontrol edin.",
    "OPERATION_NOT_ALLOWED": "Firebase'de E-posta/Şifre girişi etkin değil (Authentication > Sign-in method).",
    "TOKEN_EXPIRED": "Oturum süresi doldu, ayarlardan şifrenizle yeniden bağlanın.",
    "INVALID_REFRESH_TOKEN": "Oturum geçersiz, ayarlardan şifrenizle yeniden bağlanın.",
    "PERMISSION_DENIED": "Firestore yazma izni reddedildi. Güvenlik kurallarında (rules) e-posta adresinizin doğru yazıldığını kontrol edin.",
    "NOT_FOUND": "Firestore veritabanı bulunamadı. Firebase'de Firestore Database'i oluşturdunuz mu ve Proje Kimliği doğru mu?",
}


def _hata_cevir(kod, ham):
    for anahtar, aciklama in _HATA_IPUCLARI.items():
        if anahtar in str(kod):
            return f"{aciklama} ({kod})"
    return f"{kod or ham}"


def varsayilan_http(method, url, headers=None, body=None, timeout=25):
    req = urllib.request.Request(url, data=body, method=method, headers=headers or {})
    try:
        with urllib.request.urlopen(req, timeout=timeout) as r:
            data = r.read()
            return r.status, (json.loads(data.decode("utf-8")) if data else {})
    except urllib.error.HTTPError as e:
        raw = e.read().decode("utf-8", "replace")
        try:
            j = json.loads(raw)
        except ValueError:
            j = {"raw": raw}
        return e.code, j
    except (urllib.error.URLError, OSError) as e:
        raise BulutHata(f"İnternet bağlantısı kurulamadı: {e}")


def _firebase_hata_kodu(j):
    err = j.get("error")
    if isinstance(err, dict):
        return err.get("message") or err.get("status") or ""
    if isinstance(err, str):
        return err
    return j.get("raw", "")


class FirebaseClient:
    def __init__(self, api_key, project_id, email=None, refresh_token=None, http=None,
                 auth_url=AUTH_URL, token_url=TOKEN_URL, firestore_url=FIRESTORE_URL, saat=time.time):
        self.api_key = api_key.strip()
        self.project_id = project_id.strip()
        self.email = email
        self.refresh_token = refresh_token
        self._http = http or varsayilan_http
        self.auth_url, self.token_url, self.firestore_url = auth_url, token_url, firestore_url
        self._saat = saat
        self._id_token = None
        self._bitis = 0.0

    def _json_post(self, url, payload=None, form=None):
        if form is not None:
            body = urllib.parse.urlencode(form).encode()
            headers = {"Content-Type": "application/x-www-form-urlencoded"}
        else:
            body = json.dumps(payload).encode()
            headers = {"Content-Type": "application/json"}
        return self._http("POST", url, headers, body)

    def _token_al(self, data, kimlik_anahtari, yenile_anahtari, sure_anahtari):
        self._id_token = data[kimlik_anahtari]
        self.refresh_token = data[yenile_anahtari]
        self._bitis = self._saat() + int(data.get(sure_anahtari, 3600)) - 60

    def sign_in(self, email, password):
        durum, j = self._json_post(
            f"{self.auth_url}?key={urllib.parse.quote(self.api_key)}",
            {"email": email, "password": password, "returnSecureToken": True})
        if durum != 200:
            raise BulutHata("Giriş başarısız: " + _hata_cevir(_firebase_hata_kodu(j), j))
        self.email = email
        self._token_al(j, "idToken", "refreshToken", "expiresIn")

    def ensure_token(self):
        if self._id_token and self._saat() < self._bitis:
            return self._id_token
        if not self.refresh_token:
            raise BulutHata("Bulut bağlantısı kurulmamış. 'Bulut Ayarları'ndan bağlanın.")
        durum, j = self._json_post(
            f"{self.token_url}?key={urllib.parse.quote(self.api_key)}",
            form={"grant_type": "refresh_token", "refresh_token": self.refresh_token})
        if durum != 200:
            raise BulutHata("Oturum yenilenemedi: " + _hata_cevir(_firebase_hata_kodu(j), j))
        self._token_al(j, "id_token", "refresh_token", "expires_in")
        return self._id_token

    def _doc_url(self, yol):
        return (f"{self.firestore_url}/projects/{urllib.parse.quote(self.project_id)}"
                f"/databases/(default)/documents/{yol}")

    def _firestore(self, method, yol, payload=None, sorgu=""):
        token = self.ensure_token()
        headers = {"Authorization": f"Bearer {token}", "Content-Type": "application/json"}
        body = json.dumps(payload).encode() if payload is not None else None
        return self._http(method, self._doc_url(yol) + sorgu, headers, body)

    def put_snapshot(self, snapshot, yol=SNAPSHOT_YOLU):
        durum, j = self._firestore("PATCH", yol, doc_to_fields(snapshot))
        if durum != 200:
            raise BulutHata("Buluta yazılamadı: " + _hata_cevir(_firebase_hata_kodu(j), j))
        return j

    def put_sigortali_parcalari(self, parcalar):
        """Sigortalı listesini snapshot/sigortali_0..N-1 belgelerine yazar (her biri tek metin alanı)."""
        for i, veri in enumerate(parcalar):
            durum, j = self._firestore("PATCH", f"{SIGORTALI_ON_EK}{i}",
                                       doc_to_fields({"sira": i, "veri": veri}))
            if durum != 200:
                raise BulutHata("Sigortalı listesi yazılamadı: " + _hata_cevir(_firebase_hata_kodu(j), j))

    def put_hepsi(self, snapshot, parcalar):
        """Önce sigortalı parçalarını, en sonda ana snapshot'ı yazar (telefon eksik parça görmesin)."""
        self.put_sigortali_parcalari(parcalar)
        return self.put_snapshot(snapshot)

    def get_isaretler(self):
        """Buluttaki elle işaretler: {anahtar: (durum 1/0, zaman ms)}. Belge yoksa boş."""
        durum, j = self._firestore("GET", ISARET_YOLU)
        if durum == 404:
            return {}
        if durum != 200:
            raise BulutHata("İşaretler okunamadı: " + _hata_cevir(_firebase_hata_kodu(j), j))
        sonuc = {}
        for a, v in (fields_to_doc(j).get("map") or {}).items():
            try:
                sonuc[a] = (1 if int(v["d"]) else 0, int(v["t"]))
            except (KeyError, TypeError, ValueError):
                continue
        return sonuc

    def put_isaretler(self, isaretler):
        """Yalnızca verilen anahtarları yazar (updateMask) — telefonun yazdığı diğer işaretlere dokunmaz."""
        anahtarlar = sorted(isaretler)
        for i in range(0, len(anahtarlar), 100):
            grup = anahtarlar[i:i + 100]
            sorgu = "?" + "&".join("updateMask.fieldPaths=map." + urllib.parse.quote(a, safe="") for a in grup)
            govde = {"fields": {"map": to_fs({a: {"d": int(isaretler[a][0]), "t": int(isaretler[a][1])} for a in grup})}}
            durum, j = self._firestore("PATCH", ISARET_YOLU, govde, sorgu)
            if durum != 200:
                raise BulutHata("İşaretler yazılamadı: " + _hata_cevir(_firebase_hata_kodu(j), j))

    def get_snapshot(self, yol=SNAPSHOT_YOLU):
        durum, j = self._firestore("GET", yol)
        if durum != 200:
            raise BulutHata("Buluttan okunamadı: " + _hata_cevir(_firebase_hata_kodu(j), j))
        return fields_to_doc(j)


# --------------------------------------------------------------------------
# Ayar dosyası
# --------------------------------------------------------------------------

def ayar_yukle(yol):
    try:
        with open(yol, "r", encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return {}


def ayar_kaydet(yol, ayar):
    tmp = str(yol) + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(ayar, f, ensure_ascii=False, indent=2)
    os.replace(tmp, yol)


def client_from_ayar(ayar, http=None, **kw):
    fb = (ayar or {}).get("firebase") or {}
    if not (fb.get("api_key") and fb.get("project_id") and fb.get("refresh_token")):
        return None
    return FirebaseClient(fb["api_key"], fb["project_id"], fb.get("email"), fb["refresh_token"], http=http, **kw)


# --------------------------------------------------------------------------
# Snapshot üretimi (sqlite bağlantısından)
# --------------------------------------------------------------------------

def _r2(x):
    return round(float(x or 0), 2)


def yaklasan_satirlari(conn):
    return conn.execute(
        "SELECT unvan, police_no, plaka, sirket, police_turu, baslama_tarihi, net_prim FROM policeler"
    ).fetchall()


def build_sigortali(conn):
    """(parçalar, özet). Parçalar ayrı belgelere yazılır; özet ana snapshot'a girer."""
    gruplar = sigortali.gruplari_getir(conn)
    parcalar = sigortali.parcalara_bol(gruplar)
    return parcalar, {"parca": len(parcalar), "grup": len(gruplar), "adet": sum(g["adet"] for g in gruplar)}


def build_snapshot(conn, bugun=None, esik_gun=hatirlatma.VARSAYILAN_ESIK_GUN, simdi=None, sigortali_ozeti=None,
                   haric_turler=(), isaretler=None):
    bugun = bugun or datetime.date.today()
    simdi = simdi or datetime.datetime.now(datetime.timezone.utc)

    aylik = []
    for did, kod, ad in conn.execute("SELECT id, donem_kodu, donem_adi FROM donemler ORDER BY donem_kodu").fetchall():
        adet, net, ac, tali = conn.execute(
            "SELECT COUNT(*), COALESCE(SUM(net_prim),0), COALESCE(SUM(ac_komisyon_tutari),0), "
            "COALESCE(SUM(tali_komisyon_tutari),0) FROM policeler WHERE donem_id=?", (did,)).fetchone()

        def kirilim(sutun):
            return [{"ad": a or "(Belirsiz)", "adet": n, "net_prim": _r2(np_), "ac": _r2(a_), "tali": _r2(t_)}
                    for a, n, np_, a_, t_ in conn.execute(
                        f"SELECT {sutun}, COUNT(*), SUM(net_prim), SUM(ac_komisyon_tutari), SUM(tali_komisyon_tutari) "
                        f"FROM policeler WHERE donem_id=? GROUP BY {sutun} ORDER BY SUM(tali_komisyon_tutari) DESC",
                        (did,)).fetchall()]

        aylik.append({"kod": kod, "ad": ad or kod, "adet": adet, "net_prim": _r2(net), "ac": _r2(ac),
                      "tali": _r2(tali), "sirketler": kirilim("sirket"), "turler": kirilim("police_turu")})

    yillik = {}
    for a in aylik:
        y = yillik.setdefault(a["kod"][:4], {"yil": a["kod"][:4], "adet": 0, "net_prim": 0.0, "ac": 0.0, "tali": 0.0})
        y["adet"] += a["adet"]
        for k in ("net_prim", "ac", "tali"):
            y[k] = _r2(y[k] + a[k])
    yillik_liste = [yillik[k] for k in sorted(yillik)]

    toplam = {"adet": sum(a["adet"] for a in aylik), "net_prim": _r2(sum(a["net_prim"] for a in aylik)),
              "ac": _r2(sum(a["ac"] for a in aylik)), "tali": _r2(sum(a["tali"] for a in aylik))}

    yak = hatirlatma.yaklasan_policeler(yaklasan_satirlari(conn), bugun, esik_gun, YAKLASAN_EKSTRA_GUN,
                                        haric_turler=haric_turler, isaretler=isaretler)
    yaklasan = [{
        "anahtar": p["anahtar"], "elle": bool(p["elle"]),
        "unvan": p["unvan"], "police_no": p["police_no"], "plaka": p["plaka"], "sirket": p["sirket"],
        "tur": p["tur"], "baslama": p["baslama"].strftime("%d.%m.%Y"), "bitis": p["bitis"].strftime("%d.%m.%Y"),
        "bitis_iso": p["bitis"].isoformat(), "net_prim": _r2(p["net_prim"]), "yenilendi": bool(p["yenilendi"]),
    } for p in yak[:YAKLASAN_EN_FAZLA]]

    return {
        "surum": SNAPSHOT_SURUM,
        "guncelleme": simdi.strftime("%Y-%m-%dT%H:%M:%SZ"),
        "bugun_iso": bugun.isoformat(),
        "esik_gun": int(esik_gun),
        "toplam": toplam,
        "aylik": aylik,
        "yillik": yillik_liste,
        "yaklasan": yaklasan,
        "sigortali": sigortali_ozeti or {"parca": 0, "grup": 0, "adet": 0},
        "haric_turler": [str(x) for x in (haric_turler or ())],
    }
