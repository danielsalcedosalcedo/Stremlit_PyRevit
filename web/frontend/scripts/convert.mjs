// Convierte un IFC al formato Fragments de That Open Company.
// Uso: node convert.mjs <entrada.ifc> <salida.frag>
import { readFile, rename, writeFile } from "node:fs/promises";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";
import { IfcImporter } from "@thatopen/fragments";

const [input, output] = process.argv.slice(2);
const here = dirname(fileURLToPath(import.meta.url));

const importer = new IfcImporter();
importer.wasm = { path: join(here, "..", "node_modules", "web-ifc") + "/", absolute: true };
const bytes = new Uint8Array(await readFile(input));
const fragments = await importer.process({ bytes });
// Se escribe aparte y se renombra, para no dejar un archivo a medias.
await writeFile(output + ".tmp", fragments);
await rename(output + ".tmp", output);
process.exit(0);
