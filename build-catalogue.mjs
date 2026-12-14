import { readFile, writeFile } from "node:fs/promises";
import { dirname, extname, join } from "node:path";
import { fileURLToPath } from "node:url";

const root = dirname(fileURLToPath(import.meta.url));
const cataloguePath = join(root, "materials.json");
const catalogue = JSON.parse(await readFile(cataloguePath, "utf8"));
const content = {};

for (const material of catalogue.materials) {
  if (!material.file) continue;
  if (extname(material.file).toLowerCase() === ".html") {
    content[material.id] = await readFile(join(root, material.file), "utf8");
    continue;
  }
  // Материал только в формате Word (или другой скачиваемый файл): вместо текста
  // показываем в читалке ссылку на скачивание.
  content[material.id] = `<section><p>Материал доступен для скачивания в формате Word (.docx).</p><p><a class="button" href="${encodeURI(material.file)}" download>Скачать работу в Word (.docx)</a></p></section>`;
}

const output = [
  `window.ELECTROBAZA_CATALOG = ${JSON.stringify(catalogue)};`,
  `window.ELECTROBAZA_CONTENT = ${JSON.stringify(content)};`,
  "",
].join("\n");

await writeFile(join(root, "catalogue-data.js"), output, "utf8");
console.log(`Готово: каталог и ${Object.keys(content).length} материалов собраны для index.html.`);
