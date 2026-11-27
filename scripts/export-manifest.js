import { readFile, writeFile } from "node:fs/promises";
import { readConfig, renderManifest } from "../server.js";

const config = readConfig(process.env);
const target = process.argv[2] ?? `peaknet-assistent-${config.channel}.xml`;
const manifest = await renderManifest(config);
try {
  await writeFile(target, manifest, { flag: "wx" });
} catch (error) {
  if (error.code !== "EEXIST") throw error;
  if ((await readFile(target, "utf8")) !== manifest) {
    throw new Error(`Manifestet ${target} findes allerede med andet indhold. Vælg et nyt filnavn som argument.`);
  }
}
console.log(`Manifest gemt i ${target}.`);
