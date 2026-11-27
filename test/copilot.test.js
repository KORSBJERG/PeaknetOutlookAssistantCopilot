import assert from "node:assert/strict";
import { once } from "node:events";
import { test } from "node:test";
import { copilotRewrite } from "../public/copilot.js";
import graphScopes from "../graph-scopes.json" with { type: "json" };
import { createApp, readConfig } from "../server.js";

const graph = "https://graph.microsoft.com/beta/copilot/conversations";
const origin = "https://localhost:3445";
const original = "kan i levere fredag? prisen er 18.500 kr.";
const revision = "Kan I levere fredag? Prisen er 18.500 kr.";

async function start(t, config = readConfig({})) {
  const server = await createApp(config);
  server.listen(0, "127.0.0.1");
  await once(server, "listening");
  t.after(() => new Promise((resolve) => server.close(resolve)));
  return `http://127.0.0.1:${server.address().port}`;
}

test("development and tenant manifests use distinct app identities", async (t) => {
  const dev = await start(t);
  const hostedOrigin = "https://outlook-app.peaknet.dk";
  const tenantId = "11111111-2222-4333-8444-555555555555";
  const clientId = "11111111-2222-4333-8444-aaaaaaaaaaaa";
  const tenant = await start(t, readConfig({
    ADDIN_CHANNEL: "tenant", ADDIN_ORIGIN: hostedOrigin,
    COPILOT_TENANT_ID: tenantId, COPILOT_CLIENT_ID: clientId,
  }));
  const devManifest = await (await fetch(`${dev}/manifest.xml`)).text();
  const hostedManifest = await (await fetch(`${tenant}/manifest.xml`)).text();
  assert.match(devManifest, /Peaknet Assistent \(Udvikling\)/);
  assert.match(hostedManifest, /DefaultValue="Peaknet Assistent"/);
  assert.ok(devManifest.includes(`${origin}/taskpane.html`));
  assert.ok(hostedManifest.includes(`${hostedOrigin}/taskpane.html`));
  assert.notEqual(devManifest.match(/<Id>(.*?)<\/Id>/)[1], hostedManifest.match(/<Id>(.*?)<\/Id>/)[1]);
  assert.deepEqual(await (await fetch(`${tenant}/config.json`)).json(), { tenantId, clientId, graphScopes });
  const pane = await fetch(`${tenant}/taskpane.html`);
  assert.equal(pane.headers.get("cache-control"), "no-store");
  assert.match(await pane.text(), /Version 0.2.0/);
  assert.equal((await fetch(`${tenant}/api/rewrite`, { method: "POST" })).status, 405);
});

test("pilot rewrite creates a fresh Graph conversation and returns the Copilot reply", async () => {
  const calls = [];
  const rewrite = copilotRewrite({
    getAccessToken: async () => "test-token",
    fetchImpl: async (url, options) => {
      const body = JSON.parse(options.body);
      calls.push({ url, body });
      assert.equal(options.headers.Authorization, "Bearer test-token");
      if (calls.length === 1) return Response.json({ id: "test-id" }, { status: 201 });
      return Response.json({ messages: [{ text: body.message.text }, { text: revision }] });
    },
  });
  assert.equal(await rewrite(original, { layout: true }), revision);
  assert.deepEqual(calls[0], { url: graph, body: {} });
  assert.equal(calls[1].url, `${graph}/test-id/chat`);
  assert.equal(calls[1].body.contextualResources.webContext.isWebEnabled, false);
  assert.equal(calls[1].body.locationHint.timeZone, "Europe/Copenhagen");
  assert.ok(calls[1].body.message.text.endsWith(JSON.stringify(original)));
  assert.match(calls[1].body.message.text, /punktlister/);
});

test("Graph denial is reported without exposing its response", async () => {
  const rewrite = copilotRewrite({
    getAccessToken: async () => "test-token",
    fetchImpl: async () => new Response("provider diagnostics", { status: 403 }),
  });
  await assert.rejects(rewrite(original), { status: 502, message: /Copilot-licens/ });
});

test("an echoed prompt is rejected", async () => {
  let calls = 0;
  const rewrite = copilotRewrite({
    getAccessToken: async () => "test-token",
    fetchImpl: async (url, options) => {
      if (++calls === 1) return Response.json({ id: "test-id" });
      const { message } = JSON.parse(options.body);
      return Response.json({ messages: [{ text: message.text }, { text: message.text }] });
    },
  });
  await assert.rejects(rewrite(original), /Missing Copilot reply/);
});

test("tenant hosting requires HTTPS, a hosted origin and both Entra IDs", () => {
  assert.throws(() => readConfig({ ADDIN_CHANNEL: "tenant" }), /HTTPS-adresse/);
  assert.throws(() => readConfig({
    ADDIN_CHANNEL: "tenant", ADDIN_ORIGIN: "https://outlook-app.peaknet.dk",
  }), /COPILOT_TENANT_ID/);
  assert.throws(() => readConfig({ ADDIN_ORIGIN: "http://localhost:3445" }), /HTTPS-adresse/);
});
