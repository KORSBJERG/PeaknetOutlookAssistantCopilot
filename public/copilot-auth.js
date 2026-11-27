import { createNestablePublicClientApplication, InteractionRequiredAuthError } from "/vendor/msal.js";

export async function initializeCopilot() {
  const response = await fetch("/config.json");
  if (!response.ok) throw new Error("Peaknet Assistent kunne ikke hente sin konfiguration.");
  const { tenantId, clientId, graphScopes } = await response.json();
  if (!tenantId || !clientId) throw new Error("Microsoft-login er endnu ikke konfigureret for Peaknet Assistent.");
  if (!Office.context.requirements.isSetSupported("NestedAppAuth", "1.1")) {
    throw new Error("Denne Outlook-version understøtter ikke Microsoft-login i panelet. Prøv Outlook på web eller en opdateret klient.");
  }
  const scopes = graphScopes.map((scope) => `https://graph.microsoft.com/${scope}`);
  const client = await createNestablePublicClientApplication({
    auth: { clientId, authority: `https://login.microsoftonline.com/${tenantId}` },
    cache: { cacheLocation: "memoryStorage" },
  });

  return async () => {
    let session;
    try {
      session = await client.acquireTokenSilent({ scopes });
    } catch (error) {
      if (!(error instanceof InteractionRequiredAuthError)) {
        throw new Error("Microsoft-login kunne ikke gennemføres. Genåbn panelet, og prøv igen.");
      }
      try {
        session = await client.acquireTokenPopup({ scopes });
      } catch {
        throw new Error("Microsoft-login blev ikke gennemført. Kontrollér konto og samtykke i Peaknet.");
      }
    }
    if (session.tenantId?.toLowerCase() !== tenantId.toLowerCase() || !session.accessToken) {
      throw new Error("Log ind med din Microsoft 365-konto i Peaknet.");
    }
    return session.accessToken;
  };
}
