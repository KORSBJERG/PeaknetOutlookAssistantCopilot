# Peaknet Assistent til Outlook

En Peaknet.dk-brandet skriveassistent til Microsoft 365 Copilot. Markér tekst i en mailkladde, se forslaget med valgfrit layout, og erstat markeringen efter gennemgang. Brugeren sender selv mailen.

Appen bruger Outlooks **Nested App Authentication (NAA)** til at logge den aktuelle bruger ind med Microsoft. Panelet kalder Microsoft Graph direkte med brugerens delegerede token. Den statiske server modtager hverken mailtekst eller brugertokens. Microsoft 365 Copilot Chat API er i preview og kræver en Microsoft 365 Copilot-licens pr. bruger. Brug Outlook på web eller en opdateret klient med NAA-understøttelse.

## Opsæt med PowerShell

Åbn PowerShell 7 i repositoryets rod. Installér Microsoft Graph-modulet én gang, hvis du mangler det. Du kan se de planlagte Entra-indstillinger, før du anvender dem.

```powershell
Install-Module Microsoft.Graph.Authentication -Scope CurrentUser
./scripts/Set-PeaknetEntraApp.ps1
$ids = ./scripts/Set-PeaknetEntraApp.ps1 -Apply
```

`-Apply` logger ind mod `peaknet.dk` med `Application.ReadWrite.All`. Scriptet opretter eller genbruger sin appregistrering og tilføjer de nødvendige SPA broker-URI'er og delegerede rettigheder. Brug `-ClientId` for at genbruge en bestemt eksisterende single-tenant appregistrering og `-HostedOrigin` for at tilføje den faktiske HTTPS-vært til tenant-udgaven. Giv administratorsamtykke under **Appregistreringer → Peaknet Assistent til Outlook → API permissions** efter scriptet. Hvis du genbrugte en registrering med et andet navn, skal du finde den på dens client-id.

Kør derefter den lokale opsætning. På Windows kan du tilføje `-TrustCertificate` for at importere det lokale, offentlige udviklingscertifikat i din egen certifikattillid. Scriptet bruger Node.js 24 og Git for Windows med Bash og OpenSSL.

```powershell
./scripts/Initialize-PeaknetOutlook.ps1 -TenantId $ids.TenantId -ClientId $ids.ClientId
npm run dev
```

Den lokale opsætning installerer pakker, bygger loginbiblioteket, gemmer Entra-id'erne i `.env` og genererer `peaknet-assistent-dev.xml`. Upload XML-filen én gang via [Mine tilføjelsesprogrammer](https://aka.ms/olksideload) i testpostkassen. Åbn derefter **Peaknet Assistent (Udvikling)** i en kladde.

## Microsoft Entra i peaknet.dk

1. Opret en **Appregistrering** med kontotypen **Kun konti i denne organisationsmappe**. Gem **Directory (tenant) ID** og **Application (client) ID**. Hvis du genbruger appregistreringen fra device code-piloten, er det de samme id'er.
2. Under **Authentication → Add a platform → Single-page application** tilføj de relevante broker-URI'er. Til udvikling er det `brk-multihub://localhost:3445`. Til tenantens udgave bruges værtsnavnet, fx `brk-multihub://outlook-app.peaknet.dk`. Brug den faktiske vært og eventuel port uden sti.
3. Tilføj Microsoft Graphs **delegerede** tilladelser nedenfor og giv administratorsamtykke. Preview-API'et kræver alle syv.

   - `Sites.Read.All`
   - `Mail.Read`
   - `People.Read.All`
   - `OnlineMeetingTranscript.Read.All`
   - `Chat.Read`
   - `ChannelMessage.Read.All`
   - `ExternalItem.Read.All`

4. Tildel tilføjelsen til en lille gruppe med licens i første omgang. Hvis organisationens Entra-opsætning understøtter det, kan virksomhedsappen også begrænses til den gruppe med **Assignment required**.

NAA bruger ingen klienthemmelighed, API-nøgle eller device code. Microsoft Graph modtager instruktionen og den markerede tekst. Websøgning er slået fra for hvert kald. Copilots arbejdsjording kan stadig bruge indhold, brugeren har adgang til. Test først med syntetisk tekst og en testkonto. [Konfiguration af NAA](https://learn.microsoft.com/office/dev/add-ins/develop/enable-nested-app-authentication-in-your-add-in) · [Copilot API og rettigheder](https://learn.microsoft.com/en-us/microsoft-365-copilot/extensibility/api/ai-services/chat/copilotconversation-chat)

## Udvikling og test direkte i Outlook

Brug Node.js 24, Bash og OpenSSL på den maskine, hvor Outlook kører.

```sh
npm ci
npm run build
npm run setup:local
```

Indsæt `COPILOT_TENANT_ID` og `COPILOT_CLIENT_ID` i `.env`. Brug `ADDIN_CHANNEL=dev`, `ADDIN_ORIGIN=https://localhost:3445` og den tilsvarende SPA broker-URI i Entra. Importér det lokalt genererede offentlige certifikat `.certs/localhost.pem` i den relevante lokale certifikattillid. På Windows er den typiske placering **Aktuel bruger → Rodcertifikater, der er tillid til**.

```sh
npm run dev
```

Hent udviklingsmanifestet fra `https://localhost:3445/manifest.xml`. Åbn [Mine tilføjelsesprogrammer](https://aka.ms/olksideload) i Outlook på web med testpostkassen, og vælg **Tilføj et brugerdefineret tilføjelsesprogram → Tilføj fra fil**. Postkassens Exchange-rollepolitik skal tillade **My Custom Apps**. Hvis den tidligere Copilot-pilot stadig vises under sit gamle navn, fjern den og tilføj det nye udviklingsmanifest én gang.

Åbn **Peaknet Assistent (Udvikling)** i en kladde. Gem ændringer til panelets HTML, CSS eller JavaScript, og klik **Genindlæs udviklingspanelet**. Serveren læser panelfilerne ved hver anmodning, og `npm run dev` genstarter Node ved ændringer i serverkoden. Kør `npm run build` igen, hvis MSAL-afhængigheden eller vendor-buildet ændres. Tilføj manifestet igen ved ændringer af fx navn, ikon, rettigheder eller vært.

På Windows kan `npm ci`, `npm run build` og `npm run dev` køres i PowerShell. Kør `bash scripts/setup-local.sh` i UCRT64 eller Git Bash, hvis Bash og OpenSSL ikke findes i PowerShell.

## Installér tenantens udgave

1. Kør appen på en fast, betroet HTTPS-adresse, som Outlook-klienterne kan nå. Opdatér Entra broker-URI'en til denne adresse. Der er en `Dockerfile` til en containerhost med HTTPS-terminering. Eksempel på runtime-konfiguration:

   ```dotenv
   ADDIN_CHANNEL=tenant
   ADDIN_ORIGIN=https://outlook-app.peaknet.dk
   COPILOT_TENANT_ID=<directory-id>
   COPILOT_CLIENT_ID=<application-id>
   ```

   Byg imaget med `docker build -t peaknet-assistent .`. Containeren lytter på HTTP-port 8080 bag hostens HTTPS-terminering. Hvis buildmiljøet bruger en intern TLS-proxy, kan du montere dens betroede CA-fil med `--secret id=build_ca,src=/sti/til/ca.pem`. På en Node-host kan du bruge `npm ci && npm run build`, sætte miljøvariablerne og starte med `npm start`. Sæt `ADDIN_HOST=0.0.0.0`, hvis hosten kræver det. Brug den faktiske HTTPS-adresse i `ADDIN_ORIGIN`.

2. Hent `/manifest.xml` fra den hostede adresse, eller kør `npm run manifest` med tenantens miljøvariabler for at skrive `peaknet-assistent-tenant.xml`. Det genererede tenant-manifest hedder **Peaknet Assistent** og har sit eget id, så det kan være installeret ved siden af udviklingsudgaven.
3. Gå til [Microsoft 365 Administration](https://admin.microsoft.com/) → **Indstillinger → Integrerede apps → Upload brugerdefinerede apps**. Upload XML-manifestet, tildel det først til en testbruger eller pilotgruppe, og vælg udrulning. [Microsofts vejledning til central udrulning](https://learn.microsoft.com/microsoft-365/admin/manage/centralized-deployment-of-add-ins)
4. Åbn en ny kladde i Outlook på web som den tildelte bruger. Test først med syntetisk tekst som *kan i levere fredag? prisen er 18.500 kr. hvis vi bestiller inden onsdag.* Kontrollér forslaget, layoutet og indsættelsen.

Fremtidige kodeopdateringer kan udrulles til samme HTTPS-adresse. Brugerne henter det nye panel, når de genåbner det. Ændringer i manifestets metadata, tilladelser eller adresser kræver et nyt manifest og en opdatering i **Integrerede apps**. Versionsnummeret vises nederst i panelet.

## Automatiske kontroller

```sh
npm run build
npm test
```

Testene bruger simulerede Graph-svar. Test den faktiske NAA-loginoplevelse, licensen og indsættelsen i en Outlook-klient før bredere udrulning.
