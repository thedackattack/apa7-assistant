import { createServer as createHttpsServer } from "node:https";
import { createServer as createHttpServer } from "node:http";
import { readFile } from "node:fs/promises";
import { extname } from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";
import devCerts from "office-addin-dev-certs";

const demo = process.argv.includes("--demo");
const folder = fileURLToPath(new URL(demo ? "../dist/site/" : "../dist/word-local/", import.meta.url));
const port = demo ? 3001 : 3000;
const types = {
  ".html": "text/html; charset=utf-8", ".mjs": "text/javascript; charset=utf-8",
  ".css": "text/css; charset=utf-8", ".png": "image/png", ".xml": "application/xml; charset=utf-8",
  ".docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
};

async function serve(request, response) {
  if (!["GET", "HEAD"].includes(request.method)) {
    response.writeHead(405, { Allow: "GET, HEAD" }).end();
    return;
  }
  try {
    const path = new URL(request.url, "http://localhost").pathname;
    const candidate = fileURLToPath(new URL("." + (path.endsWith("/") ? path + "index.html" : path), pathToFileURL(folder)));
    const type = types[extname(candidate)];
    if (!candidate.startsWith(folder) || !type) {
      response.writeHead(404).end("File not found.");
      return;
    }
    const data = await readFile(candidate);
    response.writeHead(200, {
      "Content-Type": type, "X-Content-Type-Options": "nosniff", "Cache-Control": "no-store"
    }).end(request.method === "GET" ? data : undefined);
  } catch {
    response.writeHead(404).end("File not found. Run npm run build first.");
  }
}

const server = demo ? createHttpServer(serve) : createHttpsServer(await devCerts.getHttpsServerOptions(), serve);
server.listen(port, "localhost", () => {
  console.log((demo ? "Demo at http://localhost:3001/demo/" : "Word add-in at https://localhost:3000/word/"));
});
