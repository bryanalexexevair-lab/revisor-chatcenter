import {readFile,writeFile} from "node:fs/promises";

const value = process.argv[2];
if (!value) throw new Error("Uso: node preparar.mjs https://dominio/ruta");
const url = new URL(value);
if (url.protocol !== "https:" || url.username || url.password || url.search || url.hash) {
  throw new Error("Usa la dirección HTTPS de la carpeta, sin credenciales ni parámetros.");
}
const base = url.href.replace(/\/$/,"").replaceAll("&","&amp;").replaceAll('"',"&quot;");
const template = await readFile(new URL("./manifest.plantilla.xml",import.meta.url),"utf8");
await writeFile(new URL("./manifest.xml",import.meta.url),template.replaceAll("__HTTPS__",base));
console.log("Manifest creado. Carga manifest.xml en Excel para la web.");
