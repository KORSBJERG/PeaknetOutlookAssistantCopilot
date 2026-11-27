const preview = document.querySelector("#preview");
const apply = document.querySelector("#apply");
const comparison = document.querySelector("#comparison");
const status = document.querySelector("#status");
const layout = document.querySelector("#layout");
const revisionOutput = document.querySelector("#revision");
let suggestion;

function officeCall(invoke) {
  return new Promise((resolve, reject) => {
    invoke((result) => {
      if (result.status === Office.AsyncResultStatus.Succeeded) {
        resolve(result.value);
      } else {
        reject(new Error("Outlook kunne ikke behandle markeringen. Markér teksten igen."));
      }
    });
  });
}

async function readSelection(item) {
  const selection = await officeCall((done) =>
    item.getSelectedDataAsync(Office.CoercionType.Text, done));
  if (selection?.sourceProperty !== "body" || !selection.data?.trim()) {
    throw new Error("Markér den tekst i mailens brødtekst, du vil forbedre.");
  }
  return selection.data;
}

function setBusy(busy) {
  preview.disabled = busy;
  apply.disabled = busy;
  layout.disabled = busy;
}

function clearSuggestion() {
  suggestion = undefined;
  comparison.hidden = true;
  document.querySelector("#original").textContent = "";
  revisionOutput.textContent = "";
}

function renderLayout(text) {
  const container = document.createElement("div");
  let block;
  for (const line of text.split(/\r?\n/)) {
    if (!line.trim()) {
      block = undefined;
      continue;
    }
    const bullet = line.match(/^\s*-\s+(.+)$/);
    const tag = bullet ? "UL" : "P";
    if (block?.tagName !== tag) {
      block = document.createElement(tag.toLowerCase());
      container.append(block);
    }
    if (bullet) {
      const entry = document.createElement("li");
      entry.textContent = bullet[1];
      block.append(entry);
    } else {
      if (block.hasChildNodes()) block.append(document.createElement("br"));
      block.append(line);
    }
  }
  return container;
}

async function showSuggestion() {
  clearSuggestion();
  setBusy(true);
  status.textContent = "Henter forslag…";
  try {
    const item = Office.context.mailbox.item;
    const original = await readSelection(item);
    const withLayout = layout.checked;
    const html = withLayout && item.body?.getTypeAsync &&
      (await officeCall((done) => item.body.getTypeAsync(done))) === Office.CoercionType.Html;
    const response = await fetch("/api/rewrite", {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ text: original, ...(withLayout && { layout: true }) }),
    }).catch(() => {
      throw new Error("Der er ingen forbindelse til Vognsen Assistent. Prøv igen.");
    });
    const result = await response.json().catch(() => null);
    if (!response.ok || typeof result?.text !== "string") {
      throw new Error(result?.error || "Forslaget kunne ikke hentes. Prøv igen.");
    }
    const formatted = html ? renderLayout(result.text) : null;
    suggestion = { item, original, revision: result.text, html: formatted?.innerHTML };
    document.querySelector("#original").textContent = original;
    if (formatted) revisionOutput.replaceChildren(...formatted.childNodes);
    else revisionOutput.textContent = result.text;
    comparison.hidden = false;
    status.textContent = "Læs forslaget, før du vælger at erstatte teksten.";
  } catch (error) {
    status.textContent = error.message;
  } finally {
    setBusy(false);
  }
}

async function applySuggestion() {
  if (!suggestion) return;
  setBusy(true);
  try {
    const { item, original, revision, html } = suggestion;
    const useHtml = html && (await officeCall((done) => item.body.getTypeAsync(done))) === Office.CoercionType.Html;
    if (item !== Office.context.mailbox.item || (await readSelection(item)) !== original) {
      throw new Error("Markeringen er ændret. Markér den oprindelige tekst igen, eller hent et nyt forslag.");
    }
    const coercionType = useHtml ? Office.CoercionType.Html : Office.CoercionType.Text;
    await officeCall((done) => item.setSelectedDataAsync(useHtml ? html : revision, { coercionType }, done));
    clearSuggestion();
    status.textContent = "Den markerede tekst er erstattet i kladden.";
  } catch (error) {
    status.textContent = error.message;
  } finally {
    setBusy(false);
  }
}

function connect() {
  if (!globalThis.Office?.onReady) {
    status.textContent = "Forbindelsen til Outlook kunne ikke oprettes.";
    return;
  }
  Office.onReady(({ host }) => {
    if (host !== Office.HostType.Outlook || !Office.context.mailbox.item?.getSelectedDataAsync) {
      status.textContent = "Åbn Vognsen Assistent fra en mailkladde i Outlook.";
      return;
    }
    preview.addEventListener("click", showSuggestion);
    apply.addEventListener("click", applySuggestion);
    layout.addEventListener("change", () => {
      if (!suggestion) return;
      clearSuggestion();
      status.textContent = "Vælg Se forslag for at bruge det nye layoutvalg.";
    });
    preview.disabled = false;
    layout.disabled = false;
    status.textContent = "";
  });
}

connect();
