import { cp, mkdir, readFile, readdir, writeFile } from "node:fs/promises";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";
import { zipSync } from "fflate";
import { practiceDocx } from "./practice.mjs";

const root = fileURLToPath(new URL("../", import.meta.url));
const output = join(root, "dist");
const { version } = JSON.parse(await readFile(join(root, "package.json"), "utf8"));
const assetVersion = "?v=" + encodeURIComponent(version);
const hosted = "https://thedackattack.github.io/apa7-assistant";
const office = '<script src="https://appsforoffice.microsoft.com/lib/1/hosted/office.js"></script>';
const html = await readFile(join(root, "src/web/index.html"), "utf8");
const template = await readFile(join(root, "src/word/manifest.xml"), "utf8");

async function write(file, data) {
  await mkdir(dirname(file), { recursive: true });
  await writeFile(file, data);
}

async function copyWeb(web, mode) {
  // Every HTML entry point is one level below the shared core directory.
  const core = join(web, "../core");
  await cp(join(root, "src/web"), web, { recursive: true });
  await cp(join(root, "src/core"), core, { recursive: true });
  // Give each release its own module URLs so Word loads a matching set of checker files.
  for (const [sourceFolder, targetFolder] of [["src/web", web], ["src/core", core]]) {
    const modules = (await readdir(join(root, sourceFolder))).filter(file => file.endsWith(".mjs"));
    for (const file of modules) {
      const source = await readFile(join(root, sourceFolder, file), "utf8");
      const versioned = source.replaceAll("__APP_VERSION__", version)
        .replace('from "fflate"', 'from "./vendor/fflate.mjs"')
        .replace(/(from "\.{1,2}\/[^"\r\n]+\.mjs)"/gu, "$1" + assetVersion + '"');
      await writeFile(join(targetFolder, file), versioned);
    }
  }
  const vendor = join(core, "vendor");
  await mkdir(vendor, { recursive: true });
  await cp(join(root, "node_modules/fflate/esm/browser.js"), join(vendor, "fflate.mjs"));
  await cp(join(root, "node_modules/fflate/LICENSE"), join(vendor, "LICENSE"));
  await writeFile(join(web, "index.html"), html.replace("__MODE__", mode)
    .replace("__OFFICE_SCRIPT__", mode === "word" ? office : "")
    .replace("./app.mjs", "./app.mjs" + assetVersion));
}

async function zipDirectory(folder, prefix = "") {
  const entries = {};
  for (const entry of await readdir(folder, { withFileTypes: true })) {
    const path = join(folder, entry.name);
    const archivePath = prefix + entry.name;
    if (entry.isDirectory()) Object.assign(entries, await zipDirectory(path, archivePath + "/"));
    else entries[archivePath] = await readFile(path);
  }
  return entries;
}

const chromium = join(output, "chromium");
const site = join(output, "site");
const local = join(output, "word-local");
await copyWeb(join(chromium, "web"), "extension");
const chromiumManifest = await readFile(join(root, "src/chromium/manifest.json"), "utf8");
await writeFile(join(chromium, "manifest.json"), chromiumManifest.replace("__APP_VERSION__", version));
await copyWeb(join(site, "demo"), "demo");
await copyWeb(join(site, "word"), "word");
await copyWeb(join(local, "word"), "word");

await write(join(site, ".nojekyll"), "");
await write(join(site, "index.html"), '<!doctype html><meta charset="utf-8"><title>APA 7 Assistant</title>'
  + '<meta http-equiv="refresh" content="0;url=demo/"><p><a href="demo/">Open APA 7 Assistant</a></p>\n');
await write(join(site, "word", "manifest.xml"), template.replaceAll("__WORD_URL__", hosted + "/word"));
await write(join(local, "manifest.xml"), template.replaceAll("__WORD_URL__", "https://localhost:3000/word"));
await write(join(site, "apa7-practice.docx"), practiceDocx());
await write(join(output, "release", "apa7-practice.docx"), practiceDocx());
await cp(join(site, "word", "manifest.xml"), join(output, "release", "apa7-word-manifest.xml"));

const archive = await zipDirectory(chromium);
archive["LICENSE.txt"] = await readFile(join(root, "LICENSE"));
await write(join(output, "release", "apa7-chromium.zip"), zipSync(archive, { level: 6 }));
console.log("Built dist/chromium, dist/site, dist/word-local, and dist/release.");
