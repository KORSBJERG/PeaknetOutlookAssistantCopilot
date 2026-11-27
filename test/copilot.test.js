import assert from "node:assert/strict";
import { once } from "node:events";
import { test } from "node:test";
import { copilotRewrite, signInToCopilot } from "../copilot.js";
import { createApp } from "../server.js";

const graph = "https://graph.microsoft.com/beta/copilot/conversations";
const origin = "https://localhost:3445";
const original = "kan i levere fredag? prisen er 18.500 kr.";
const revision = "Kan I levere fredag? Prisen er 18.500 kr.";

async function start(t, rewrite) {
  const server = await createApp({ origin, rewrite });
  server.listen(0, "127.0.0.1");
  await once(server, "listening");
  t.after(() => new Promise((resolve) => server.close(resolve)));
  return `http://127.0.0.1:${server.address().port}`;
}

test("manifest and pane identify the separate Copilot pilot", async (t) => {
  const url = await start(t);
  const manifest = await (await fetch(`${url}/manifest.xml`)).text();
  assert.match(manifest, /Vognsen Assistent \(Copilot\)/);
  assert.doesNotMatch(manifest, /a23fe1c0-3be7-46c0-a7fc-b6abfbe3eae9/);
  assert.ok(manifest.includes(`${origin}/taskpane.html`));
  assert.match(await (await fetch(`${url}/taskpane.html`)).text(), /Copilot-pilot · Version 0.1.0/);
});

test("pilot rewrite creates a fresh Graph conversation and returns the Copilot reply", async (t) => {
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
  const url = await start(t, rewrite);
  const response = await fetch(`${url}/api/rewrite`, {
    method: "POST",
    headers: { Origin: origin, "Content-Type": "application/json" },
    body: JSON.stringify({ text: original, layout: true }),
  });
  assert.equal(response.status, 200);
  assert.deepEqual(await response.json(), { text: revision });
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

test("missing tenant configuration does not start interactive login", async () => {
  await assert.rejects(signInToCopilot({}), /COPILOT_TENANT_ID/);
});
