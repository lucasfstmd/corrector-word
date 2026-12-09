// Gera o manifest.xml a partir do modelo, com o endereço onde o suplemento está hospedado.
// Uso: node configurar.mjs https://usuario.github.io/corretor-llm/word-addin
import { readFileSync, writeFileSync } from "node:fs";
import { fileURLToPath } from "node:url";
import { dirname, join } from "node:path";

const here = dirname(fileURLToPath(import.meta.url));
const raw = process.argv[2];
if (!raw) {
  console.error("Uso: node configurar.mjs https://SEU-ENDERECO/da/pasta/word-addin");
  process.exit(1);
}
let url;
try {
  url = new URL(raw);
} catch {
  console.error("Endereço inválido:", raw);
  process.exit(1);
}
if (url.protocol !== "https:") {
  console.error("O Word exige HTTPS. Use um endereço que comece com https://");
  process.exit(1);
}
const base = url.href.replace(/\/+$/, "");
const template = readFileSync(join(here, "manifest.template.xml"), "utf8");
const out = template
  .replace(/<!-- Modelo do manifest.*?-->\n/, "")
  .replaceAll("{{BASE_URL}}", base);
writeFileSync(join(here, "manifest.xml"), out);
console.log("manifest.xml gerado apontando para", base);
console.log("Confira se abre no navegador:", base + "/taskpane.html");
