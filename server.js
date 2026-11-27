import { createServer as createHttpServer } from "node:http";
import { createServer as createHttpsServer } from "node:https";
import { readFile } from "node:fs/promises";
import { pathToFileURL } from "node:url";
import { CopilotError, copilotRewrite, signInToCopilot } from "./copilot.js";
import appPackage from "./package.json" with { type: "json" };

const maxTextLength = 8_000;
const maxBodyBytes = 64 * 1024;
const publicFiles = new Map([
  ["/taskpane.html", "text/html; charset=utf-8"],
  ["/taskpane.css", "text/css; charset=utf-8"],
  ["/taskpane.js", "text/javascript; charset=utf-8"],
  ...[16, 32, 64, 80, 128].map((size) => [`/icons/icon-${size}.png`, "image/png"]),
]);

class RequestError extends Error {
  constructor(status, message) {
    super(message);
    this.status = status;
  }
}

function send(res, status, type, body) {
  res.writeHead(status, {
    "Content-Type": type,
    "Cache-Control": "no-store",
    "X-Content-Type-Options": "nosniff",
  });
  res.end(body);
}

function json(res, status, data) {
  send(res, status, "application/json; charset=utf-8", JSON.stringify(data));
}

async function readRewriteRequest(req) {
  if (req.headers["content-type"]?.split(";")[0].trim() !== "application/json") {
    throw new RequestError(415, "Anmodningen skal være i JSON-format.");
  }
  const chunks = [];
  let length = 0;
  for await (const chunk of req.iterator({ destroyOnReturn: false })) {
    length += chunk.length;
    if (length > maxBodyBytes) {
      req.resume();
      throw new RequestError(413, "Markeringen er for lang.");
    }
    chunks.push(chunk);
  }
  let data;
  try {
    data = JSON.parse(Buffer.concat(chunks).toString("utf8"));
  } catch {
    throw new RequestError(400, "Anmodningen indeholder ugyldig JSON.");
  }
  if (typeof data?.text !== "string" || !data.text.trim()) {
    throw new RequestError(400, "Markér den tekst, du vil forbedre.");
  }
  if (data.text.length > maxTextLength) {
    throw new RequestError(413, "Markér højst 8.000 tegn ad gangen.");
  }
  if (data.layout !== undefined && typeof data.layout !== "boolean") {
    throw new RequestError(400, "Layoutvalget er ugyldigt.");
  }
  return { text: data.text, layout: data.layout === true };
}

export async function createApp({ origin, rewrite, tls }) {
  const manifest = (await readFile(new URL("./manifest.xml", import.meta.url), "utf8"))
    .replaceAll("__ADDIN_ORIGIN__", origin);
  const handler = async (req, res) => {
    const path = req.url?.split("?")[0];
    try {
      if (req.method === "GET" && path === "/manifest.xml") {
        send(res, 200, "application/xml; charset=utf-8", manifest);
      } else if (req.method === "GET" && publicFiles.has(path)) {
        const file = await readFile(new URL(`./public${path}`, import.meta.url));
        const body = path === "/taskpane.html"
          ? file.toString("utf8").replace("__APP_VERSION__", appPackage.version)
          : file;
        send(res, 200, publicFiles.get(path), body);
      } else if (req.method === "POST" && path === "/api/rewrite") {
        if (req.headers.origin !== origin) throw new RequestError(403, "Anmodningen kommer fra en ukendt adresse.");
        const { text, layout } = await readRewriteRequest(req);
        const revision = await rewrite(text, { layout });
        if (typeof revision !== "string" || !revision.trim() || revision.length > maxTextLength * 2) {
          throw new Error("Invalid AI response");
        }
        json(res, 200, { text: revision });
      } else {
        json(res, 404, { error: "Siden findes ikke." });
      }
    } catch (error) {
      if (error instanceof RequestError || error instanceof CopilotError) {
        json(res, error.status, { error: error.message });
      } else {
        json(res, 502, { error: "Der kunne ikke hentes et forslag fra Microsoft 365 Copilot. Prøv igen senere." });
      }
    }
  };
  return tls ? createHttpsServer(tls, handler) : createHttpServer(handler);
}

async function main() {
  const origin = new URL(process.env.ADDIN_ORIGIN ?? "https://localhost:3445");
  if (origin.protocol !== "https:" || origin.href !== origin.origin + "/") {
    throw new Error("ADDIN_ORIGIN skal være en HTTPS-adresse uden sti.");
  }
  const port = Number(process.env.PORT ?? 3445);
  const { TLS_KEY_FILE, TLS_CERT_FILE } = process.env;
  if (Boolean(TLS_KEY_FILE) !== Boolean(TLS_CERT_FILE)) {
    throw new Error("Angiv både TLS_KEY_FILE og TLS_CERT_FILE.");
  }
  const tls = TLS_KEY_FILE ? { key: await readFile(TLS_KEY_FILE), cert: await readFile(TLS_CERT_FILE) } : undefined;
  const getAccessToken = await signInToCopilot(process.env);
  const server = await createApp({
    origin: origin.origin,
    rewrite: copilotRewrite({ getAccessToken }),
    tls,
  });
  server.listen(port, "127.0.0.1", () => {
    console.log(`Vognsen Assistent lytter på 127.0.0.1:${port} (${tls ? "HTTPS" : "HTTP bag proxy"}).`);
  });
}

if (process.argv[1] && import.meta.url === pathToFileURL(process.argv[1]).href) await main();
