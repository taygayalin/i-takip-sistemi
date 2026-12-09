// Kullanım: node scripts/hazirla.mjs <hedef-klasör>
// telefon_pwa/ içindeki izin verilen dosyaları hedef klasöre kopyalar ve
// firebase-config.js dosyasını ortam değişkenlerinden (GitHub Secrets) üretir.
import { cpSync, mkdirSync, rmSync, writeFileSync, existsSync } from "node:fs";
import { join, resolve, dirname } from "node:path";
import { fileURLToPath } from "node:url";

const kok = resolve(dirname(fileURLToPath(import.meta.url)), "..");
const kaynak = join(kok, "telefon_pwa");
const hedef = resolve(process.argv[2] || join(kok, "dist"));

const IZINLI = [
  "index.html", "sw.js", "manifest.webmanifest",
  "icon-192.png", "icon-512.png", "icon-maskable-512.png", "apple-touch-icon.png",
];

const apiKey = (process.env.FIREBASE_API_KEY || "").trim();
const projeId = (process.env.FIREBASE_PROJECT_ID || "").trim();
const appId = (process.env.FIREBASE_APP_ID || "").trim();

function hata(m) { console.error("HATA: " + m); process.exit(1); }

if (!apiKey || apiKey.startsWith("BURAYA")) hata("FIREBASE_API_KEY tanımlı değil. GitHub > Settings > Secrets and variables > Actions bölümünden ekleyin.");
if (!projeId || projeId.startsWith("BURAYA")) hata("FIREBASE_PROJECT_ID tanımlı değil. GitHub > Settings > Secrets and variables > Actions bölümünden ekleyin.");
if (!/^[a-z0-9-]+$/i.test(projeId)) hata("FIREBASE_PROJECT_ID geçersiz görünüyor (yalnızca harf, rakam ve tire olmalı).");

rmSync(hedef, { recursive: true, force: true });
mkdirSync(hedef, { recursive: true });
for (const d of IZINLI) {
  const k = join(kaynak, d);
  if (!existsSync(k)) hata("Eksik dosya: telefon_pwa/" + d);
  cpSync(k, join(hedef, d));
}

const cfg = { apiKey, authDomain: `${projeId}.firebaseapp.com`, projectId: projeId };
if (appId) cfg.appId = appId;
writeFileSync(
  join(hedef, "firebase-config.js"),
  "// Otomatik üretildi (scripts/hazirla.mjs). Elle düzenlemeyin.\n" +
    "window.FIREBASE_CONFIG = " + JSON.stringify(cfg, null, 2) + ";\n"
);
console.log("Hazır:", hedef, "->", [...IZINLI, "firebase-config.js"].join(", "));
