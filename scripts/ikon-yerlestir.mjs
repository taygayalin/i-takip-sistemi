// Kullanım: node scripts/ikon-yerlestir.mjs android-app/android
// android-app/icons/ altındaki hazır ikonları Android projesinin res/ klasörüne kopyalar.
import { cpSync, existsSync, readdirSync } from "node:fs";
import { join, resolve, dirname } from "node:path";
import { fileURLToPath } from "node:url";

const kok = resolve(dirname(fileURLToPath(import.meta.url)), "..");
const androidDizin = resolve(process.argv[2] || "android-app/android");
const res = join(androidDizin, "app", "src", "main", "res");
if (!existsSync(res)) { console.error("HATA: res klasörü yok: " + res); process.exit(1); }
const ikonlar = join(kok, "android-app", "icons");
for (const d of readdirSync(ikonlar)) cpSync(join(ikonlar, d), join(res, d), { recursive: true });
console.log("İkonlar yerleştirildi:", readdirSync(ikonlar).join(", "));
