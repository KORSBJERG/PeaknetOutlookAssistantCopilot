# Vognsen Assistent (Copilot)

Lokal Outlook-pilot til en testpostkasse i **peaknet.dk**. Tilføjelsen bruger Microsoft 365 Copilot Chat API via Microsoft Graph. Medarbejderen markerer mailtekst, ser et forslag og vælger, om markeringen skal erstattes. Panelet har også valgfrie afsnit og punktopstilling. Mailen sendes manuelt i Outlook.

## 1. Klargør peaknet.dk

Brug en Exchange Online-testpostkasse med **Microsoft 365 Copilot-tilføjelseslicens**. I Microsoft Entra for peaknet.dk skal en administrator:

1. Oprette en **Appregistrering** med kontotypen **Kun konti i denne organisationsmappe**. Kopiér **Directory (tenant) ID** og **Application (client) ID**.
2. Åbne **Authentication → Advanced settings** og slå **Allow public client flows** til for device code-login.
3. Tilføje følgende **delegerede** tilladelser under **API permissions → Microsoft Graph** og give administrator­samtykke i test-tenanten.

   - `Sites.Read.All`
   - `Mail.Read`
   - `People.Read.All`
   - `OnlineMeetingTranscript.Read.All`
   - `Chat.Read`
   - `ChannelMessage.Read.All`
   - `ExternalItem.Read.All`

4. Begrænse virksomhedsapplikationen til pilotbrugeren via **Assignment required** og **Users and groups**, hvis test-tenantens opsætning understøtter det.

Brug en testkonto med syntetisk data. Microsoft kræver alle syv rettigheder for denne preview-API. Serveren sender kun den markerede tekst og instruktioner til Graph, og webjording er slået fra i anmodningen. Copilot kan fortsat bruge arbejdsdata, som den indloggede bruger har adgang til. Brug tenantens eksisterende loginpolitik for device code-flowet. [Microsofts dokumentation om Chat API](https://learn.microsoft.com/en-us/microsoft-365-copilot/extensibility/api/ai-services/chat/overview) · [Krav til Graph-rettigheder](https://learn.microsoft.com/en-us/microsoft-365-copilot/extensibility/api/ai-services/chat/copilotconversation-chat)

## 2. Start lokalt

Brug Node.js 24, Bash og OpenSSL. Kør i roden af dette repository:

```sh
npm ci
npm run setup:local
npm test
```

Udfyld `COPILOT_TENANT_ID`, `COPILOT_CLIENT_ID` og `COPILOT_PILOT_UPN` i den oprettede, Git-ignorerede `.env`. UPN skal være den faktiske konto, som har Copilot-licensen. Serveren opbevarer sessionen i hukommelsen og bruger hverken klienthemmelighed eller OpenAI-nøgle.

Kør `npm start`. Åbn Microsofts loginadresse fra terminalen, indtast den viste kode, og log ind med pilotkontoen. Vent på, at serveren lytter på port `3445`. Kør klienten på samme computer som serveren. Brug kun piloten til én bruger på en lokal udviklingscomputer.

Hvis UCRT64 på Windows mangler `node` og `npm` på sin PATH, kan du køre `npm ci` i Windows PowerShell. Kør derefter `bash scripts/setup-local.sh` i UCRT64 og start med:

```sh
"/c/Program Files/nodejs/node.exe" --env-file=.env server.js
```

## 3. Installér og test i Outlook

Tilføj det lokale offentlige udviklingscertifikat `.certs/localhost.pem` til den relevante certifikattillid på testcomputeren. I Windows kan certifikatet importeres under **Aktuel bruger → Rodcertifikater, der er tillid til**. Hent manifestet over HTTPS:

```sh
curl --fail --silent --show-error --cacert .certs/localhost.pem \
  https://localhost:3445/manifest.xml -o vognsen-copilot-pilot.xml
```

Log ind i Outlook på web som peaknet.dk-pilotbrugeren. Åbn [Mine tilføjelsesprogrammer](https://aka.ms/olksideload), og upload XML-filen via **Tilføj et brugerdefineret tilføjelsesprogram → Tilføj fra fil**. Exchange-rollepolitikken skal tillade **My Custom Apps**. Det nye manifest har sit eget id og kan eksistere side om side med den tidligere pilot. [Microsofts installationsvejledning](https://learn.microsoft.com/office/dev/add-ins/outlook/sideload-outlook-add-ins-for-testing)

Åbn **Vognsen Assistent (Copilot)** under **Apps** i en kladde uden modtager. Brug fx teksten *kan i levere fredag? prisen er 18.500 kr. hvis vi bestiller inden onsdag.* Vælg **Se forslag**, og kontrollér at dato, pris og betingelse er bevaret. Vælg **Erstat markeret tekst**, og kontrollér at kun markeringen blev ændret.

Efter piloten kan du fjerne tilføjelsen fra testpostkassen, stoppe serveren og fjerne udviklingscertifikatet fra certifikattilliden. Fjern testbrugerens apptildeling eller tilbagekald samtykket, når appregistreringen ikke længere er i brug.
