import { createServer as createHttpServer } from "node:http";
import { createServer as createHttpsServer } from "node:https";
import { readFile } from "node:fs/promises";
import { pathToFileURL } from "node:url";
import graphScopes from "./graph-scopes.json" with { type: "json" };
import appPackage from "./package.json" with { type: "json" };

const channels = {
  dev: { id: "2ed2ccf1-d9b9-4a80-b062-f68b7e153230", name: "Peaknet Assistent (Udvikling)" },
  tenant: { id: "729706c0-e894-4b72-a893-7bea813a8ca2", name: "Peaknet Assistent" },
};
const publicFiles = new Map([
  ["/taskpane.html", "text/html; charset=utf-8"],
  ["/taskpane.css", "text/css; charset=utf-8"],
  ["/taskpane.js", "text/javascript; charset=utf-8"],
  ["/copilot.js", "text/javascript; charset=utf-8"],
  ["/copilot-auth.js", "text/javascript; charset=utf-8"],
  ["/vendor/msal.js", "text/javascript; charset=utf-8"],
  ...[16, 32, 64, 80, 128].map((size) => [`/icons/icon-${size}.png`, "image/png"]),
]);

function send(req, res, status, type, body) {
  res.writeHead(status, {
    "Content-Type": type,
    "Cache-Control": "no-store",
    "X-Content-Type-Options": "nosniff",
  });
  res.end(req.method === "HEAD" ? undefined : body);
}

export function readConfig(env) {
  const origin = new URL(env.ADDIN_ORIGIN || "https://localhost:3445");
  if (origin.protocol !== "https:" || origin.href !== origin.origin + "/") {
    throw new Error("ADDIN_ORIGIN skal være en HTTPS-adresse uden sti.");
  }
  const channel = env.ADDIN_CHANNEL || "dev";
  if (!Object.hasOwn(channels, channel)) throw new Error("ADDIN_CHANNEL skal være dev eller tenant.");
  const loopback = ["localhost", "127.0.0.1", "[::1]"].includes(origin.hostname);
  if (channel === "tenant" && loopback) throw new Error("Tenant-manifestet kræver en HTTPS-adresse, som pilotbrugerne kan nå.");
  if (channel === "dev" && !loopback) throw new Error("Udviklingsudgaven kræver en lokal HTTPS-adresse.");
  const guid = /^[a-f0-9]{8}-(?:[a-f0-9]{4}-){3}[a-f0-9]{12}$/i;
  const tenantId = env.COPILOT_TENANT_ID || "";
  const clientId = env.COPILOT_CLIENT_ID || "";
  if ((channel === "tenant" || tenantId || clientId) && (!guid.test(tenantId) || !guid.test(clientId))) {
    throw new Error("Angiv gyldige COPILOT_TENANT_ID og COPILOT_CLIENT_ID.");
  }
  return { origin: origin.origin, channel, tenantId, clientId };
}

export async function renderManifest({ origin, channel }) {
  return (await readFile(new URL("./manifest.xml", import.meta.url), "utf8"))
    .replaceAll("__ADDIN_ORIGIN__", origin)
    .replace("__ADDIN_ID__", channels[channel].id)
    .replaceAll("__ADDIN_NAME__", channels[channel].name);
}

export async function createApp({ origin, channel, tenantId, clientId, tls }) {
  const manifest = await renderManifest({ origin, channel });
  const handler = async (req, res) => {
    const path = req.url?.split("?")[0];
    if (req.method !== "GET" && req.method !== "HEAD") {
      return send(req, res, 405, "text/plain; charset=utf-8", "Metoden understøttes ikke.");
    }
    try {
      if (path === "/manifest.xml") {
        send(req, res, 200, "application/xml; charset=utf-8", manifest);
      } else if (path === "/config.json") {
        send(req, res, 200, "application/json; charset=utf-8", JSON.stringify({ tenantId, clientId, graphScopes }));
      } else if (publicFiles.has(path)) {
        const asset = path === "/vendor/msal.js" ? "./dist/msal.js" : `./public${path}`;
        const file = await readFile(new URL(asset, import.meta.url));
        const body = path === "/taskpane.html"
          ? file.toString("utf8").replace("__APP_VERSION__", appPackage.version).replace("__ADDIN_CHANNEL__", channel)
          : file;
        send(req, res, 200, publicFiles.get(path), body);
      } else {
        send(req, res, 404, "text/plain; charset=utf-8", "Siden findes ikke.");
      }
    } catch {
      send(req, res, 500, "text/plain; charset=utf-8", "Siden kunne ikke indlæses.");
    }
  };
  return tls ? createHttpsServer(tls, handler) : createHttpServer(handler);
}

async function main() {
  const config = readConfig(process.env);
  const port = Number(process.env.PORT || 3445);
  const host = process.env.ADDIN_HOST || "127.0.0.1";
  const { TLS_KEY_FILE, TLS_CERT_FILE } = process.env;
  if (Boolean(TLS_KEY_FILE) !== Boolean(TLS_CERT_FILE) || (config.channel === "dev" && !TLS_KEY_FILE)) {
    throw new Error("Angiv begge TLS-filer til lokal HTTPS. En tenant-host kan terminere TLS ved sin proxy.");
  }
  await readFile(new URL("./dist/msal.js", import.meta.url));
  const tls = TLS_KEY_FILE ? { key: await readFile(TLS_KEY_FILE), cert: await readFile(TLS_CERT_FILE) } : undefined;
  const server = await createApp({ ...config, tls });
  server.listen(port, host, () => {
    console.log(`Peaknet Assistent (${config.channel}) · manifest: ${config.origin}/manifest.xml`);
  });
}

if (process.argv[1] && import.meta.url === pathToFileURL(process.argv[1]).href) await main();
