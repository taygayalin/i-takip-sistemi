# Tali Komisyon Takip – PC ve Telefon Uygulaması

Bilgisayardaki **Tali Komisyon Takip** programının Firebase'e gönderdiği verileri telefonda gösterir
(yaklaşan poliçe bitişleri, aylık/yıllık komisyon, sigortalı listesi). Telefonda yalnızca görüntüleme yapılır; tek istisna, poliçe bitişlerinde **Yenilendi** kutusunu işaretlemektir (PC ile iki yönlü senkron).

Bu depo hem **bilgisayar programını (.exe)** hem **telefon uygulamasını** GitHub üzerinde otomatik derler.
Bilgisayarınıza Python kurmanız ya da cmd'de pyinstaller çalıştırmanız gerekmez.

## PC programı (Windows .exe)

1. Depoyu yükleyip (aşağıdaki 1. adım) **Actions → "Windows EXE derle" → Run workflow** deyin (`masaustu/` değişince kendiliğinden de çalışır; ~3–5 dk).
2. **Releases → "Tali Komisyon Takip (PC)" → `TaliKomisyonTakip.exe`** dosyasını indirin, bir klasöre koyup çalıştırın.
   Veritabanı (`komisyon.db`) ve ayarlar exe'nin yanında oluşur; **exe'yi güncellerken bu klasörü silmeyin**, yeni exe'yi üstüne kopyalayın.
3. Windows "SmartScreen / PC'nizi korudu" derse **Ek bilgi → Yine de çalıştır**. Antivirüs şüphelenirse dosyayı istisna ekleyin
   (imzasız PyInstaller dosyalarında olağandır).
4. Kullanım için `masaustu/KULLANIM.txt`; telefonla eşleme için aşağıdaki Firebase adımları.
   PC programı için Secret gerekmez; Firebase bilgisi programdaki ⚙ Bulut Ayarları'ndan girilir.

## Telefon uygulaması

İki kurulum yolu vardır:

1. **Web uygulaması (GitHub Pages)** – telefonda adres açılır, "Ana ekrana ekle" denir. En kolay yol.
2. **APK (GitHub Releases)** – Android'e dosya olarak indirilip kurulur.

## 0) Önce Firebase (bir kez)

Firebase projesi, e-posta/şifre kullanıcısı ve Firestore kuralları için `KURULUM_FIREBASE.txt`
dosyasındaki 1–4. adımları uygulayın (masaüstü programıyla gelen dosya).
Şunlara ihtiyacınız olacak: **Web API Anahtarı** ve **Proje Kimliği** (isteğe bağlı: **App ID**).

> `firestore.rules` dosyasındaki `BURAYA_E_POSTA` yerine **kendi e-postanızı** Firebase konsolunda
> kurala yazın. Bu depoya gerçek e-postanızı yazmanız gerekmez.

## 1) Depoyu GitHub'a yükleyin

1. github.com'da yeni bir depo açın (ör. `tali-komisyon-telefon`).
   **Public** olmalı: ücretsiz hesapta GitHub Pages yalnızca public depolarda çalışır.
   (Public olması sorun değil: API anahtarı gizli değildir, veriyi koruyan Firestore kuralıdır ve
   depoya yalnızca kod gider, komisyon verisi gitmez.)
2. Bu klasörün **içindekileri** depoya yükleyin (Add file → Upload files, sürükle-bırak; `.github`
   klasörü de dahil — gizli klasör görünmüyorsa Windows'ta "Gizli öğeleri göster"i açın) ya da:
   ```
   git init -b main
   git add .
   git commit -m "ilk sürüm"
   git remote add origin https://github.com/KULLANICI/tali-komisyon-telefon.git
   git push -u origin main
   ```

## 2) Firebase bilgilerini Secret olarak ekleyin

Depoda **Settings → Secrets and variables → Actions → New repository secret**:

| Ad | Değer |
|---|---|
| `FIREBASE_API_KEY` | Firebase Web API anahtarı (`AIza...`) |
| `FIREBASE_PROJECT_ID` | Proje kimliği |
| `FIREBASE_APP_ID` | (isteğe bağlı) Web uygulaması App ID |

## 3) Yol A – Web uygulaması (GitHub Pages)

1. **Settings → Pages → Build and deployment → Source: GitHub Actions** seçin.
2. **Actions → "Telefon uygulamasını yayınla" → Run workflow** (ya da `main`'e her push'ta kendiliğinden çalışır).
3. Bitince adres şu olur: `https://KULLANICI.github.io/tali-komisyon-telefon/`
4. Telefonda Chrome ile açın → menü (⋮) → **Ana ekrana ekle / Uygulamayı yükle**. E-posta ve şifrenizle girin.

## 4) Yol B – APK

1. **Actions → "Android APK derle" → Run workflow** (ilk derleme ~5–10 dk sürer).
2. Bitince **Releases → "Tali Komisyon APK" → `TaliKomisyon.apk`** dosyasını telefona indirin.
3. Dosyaya dokunun; Android "bilinmeyen kaynaklardan kuruluma izin ver" derse izin verin.
4. Uygulamayı açıp giriş yapın.

APK aynı anahtarla imzalanır; yeni sürümü üstüne kurabilirsiniz (veri kaybı olmaz).
Play Protect uyarı verirse "Yine de yükle" deyin (uygulama Play Store'da yayınlanmış değildir).

## Güncelleme

`telefon_pwa/` altında bir şeyi değiştirip push ederseniz web sürümü kendiliğinden yenilenir.
APK için Actions'tan "Android APK derle"yi tekrar çalıştırın.

## Sorun giderme

- **Actions kırmızı oldu:** Actions → ilgili çalıştırma → hatalı adıma tıklayıp metni kopyalayın.
- **"FIREBASE_API_KEY tanımlı değil":** 2. adımdaki Secret'ları ekleyin, iş akışını yeniden çalıştırın.
- **Pages'te 404:** Settings → Pages kaynağı "GitHub Actions" mı? İlk çalıştırma bitti mi?
- **Girişte "izin yok":** `firestore.rules` içindeki e-posta, giriş yaptığınız e-postayla aynı olmalı.
- **Veri yok:** Masaüstü programında ⚙ Bulut Ayarları'nı yapıp bir kez "Senkronla" deyin.
