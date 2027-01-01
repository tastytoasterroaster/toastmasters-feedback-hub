# Toastmasters Feedback Hub (v1.3.0)

Free, offline-first, bilingual (English / Dutch) anonymous feedback PWA backed by a private Google Sheet and Google Apps Script.

## Architecture (Zero Recurring Cost)
- **Member PWA (`pwa/`)**: Static HTML/CSS/JS + Service Worker (3s navigation timeout fallback for flaky venue Wi-Fi) + IndexedDB (`submissions`, `configs`, `meta`). Hosted free on GitHub Pages or Cloudflare Pages.
- **Database & Committee Admin (`apps-script/`)**: Private Google Sheet shared only with authorised committee members as Editors, plus a container-bound **Feedback Hub → Open Admin Panel** sidebar (with optional `Committee Emails` allowlist in `Settings`). The same admin page also runs on a phone through a second, sign-in-only deployment (see *Committee phone page* below).
- **Sync & Security**:
  - Public endpoint uses standard JSON CORS (`GET` + `POST text/plain;charset=utf-8` with `credentials: "omit"`), batched uploads, `LockService` write locking, client UUID deduplication, automatic Sheet row-capacity expansion past 1,000 rows, Plain Text (`@`) ID formatting, and spreadsheet formula-injection neutralization.
  - Public `?action=config` never exposes recipient email addresses.
  - QR codes are generated locally inside the committee sidebar (meeting keys are never sent to third-party QR sites).

## Committee Operating Guide (English)
### Before the meeting (2 minutes)
1. Open the private **Toastmasters Feedback Hub** Google Sheet → **Feedback Hub → Open Admin Panel**.
2. Expand **+ New meeting**, verify the Meeting ID (defaults to today's date), date, and title. Leave *Copy people from the current meeting* ticked to reuse the speaker list, or tick this evening's speakers under **+ Add speakers**. Speakers are the only people who receive feedback reports.
3. Download the generated QR code (**PNG** or **SVG**) and show it on screen or print it for the room.
4. Remind members to scan the QR code **while online** at the start of the evening so their phone caches the app and speaker list.

### After the meeting (2 minutes)
1. Once members have synced, click **Close collection** in the Admin Panel.
2. Click **Preview** on any recipient to check formatting.
3. Click **Send all unsent** to email each recipient their private report (sent via the signed-in committee member's Google account with sender name *Toastmasters Feedback*). Check the status badges and **Delivery Log** tab; if any email fails, click **Retry failed** (already-sent recipients are skipped automatically). A report stuck on *In progress* for more than 10 minutes gets a **Release stuck report** button: first check with that person that the email did not arrive; after the release it counts as failed and can be sent again.

## Handleiding voor het bestuur (Nederlands)
### Voor de vergadering (2 minuten)
1. Open het besloten Google-rekenblad **Toastmasters Feedback Hub** → **Feedback Hub → Open Admin Panel**.
2. Klik op **+ Nieuwe vergadering**, controleer Vergader-ID, datum en titel, en vink de sprekers van de avond aan via **+ Sprekers toevoegen**. Alleen sprekers krijgen een feedbackrapport.
3. Download de QR-code (**PNG** of **SVG**) en toon deze in de zaal.
4. Vraag leden de QR-code **met internet** te openen aan het begin van de avond; daarna werkt inzenden ook offline.

### Na de vergadering (2 minuten)
1. Klik op **Close collection** zodra alle inzendingen zijn gesynchroniseerd.
2. Controleer eventueel een rapport via **Preview** en klik op **Send all unsent**.
3. Controleer de status en het tabblad **Delivery Log**; mislukte e-mails kunnen veilig opnieuw worden verstuurd met **Retry failed** zonder dubbele e-mails. Een rapport dat langer dan 10 minuten op *Bezig* staat, krijgt een knop **Vastgelopen rapport vrijgeven**: vraag eerst na of de e-mail echt niet is aangekomen; daarna telt het als mislukt en kan het opnieuw worden verstuurd.

## Committee phone page (English)
The admin page also works on your phone. It shows the same things as the sidebar, in English or Dutch (switch **EN / NL** at the top; your phone remembers the choice).
1. Open **the admin link the committee received** on your phone and sign in with the Google account that has edit access to the Feedback Hub Sheet. Other accounts see "Access denied".
2. **Members**: add each club member once (name + email). You may also type members straight into the Sheet's `Members` tab (Name and Email; leave Member ID empty): they get a Member ID, and an empty Active becomes TRUE, the next time the admin page opens. Rows without a valid email, or with an email another active member already uses, get no ID and are listed in the Members card. Tap a name to fix a typo; **Deactivate** hides someone from new meetings without touching old reports. Changing a name or email also updates that person in meetings whose report has not been sent yet; sent reports never change.
3. **+ Add speakers**: tick one or more members (use the search box to find them), then tap **Add N speakers**; they are added in the order you ticked them. A guest speaker who is not a member: fill in name + email under *Guest speaker* and tap **Add guest speaker**. Use **↑ / ↓** to set the order members see in the feedback form.
4. **Remove** takes someone off this meeting only; feedback already given stays saved.
5. After the meeting: **Close collection**, then **Preview** and **Send** per person, or **Send all unsent** and **Retry failed**. The yellow banner shows when Dry Run or Test Email Override is on.

## Beheerpagina op je telefoon (Nederlands)
De beheerpagina werkt ook op je telefoon, met dezelfde functies als de zijbalk, in het Engels of Nederlands (kies **EN / NL** bovenaan; je telefoon onthoudt de keuze).
1. Open **de beheerlink die het bestuur heeft gekregen** op je telefoon en meld je aan met het Google-account dat het Feedback Hub-rekenblad mag bewerken. Andere accounts zien "Access denied".
2. **Leden**: voeg elk clublid één keer toe (naam + e-mail). Je mag leden ook direct in het tabblad `Members` van het rekenblad typen (Name en Email; laat Member ID leeg): ze krijgen een Member ID, en een lege Active wordt TRUE, zodra de beheerpagina weer opent. Rijen zonder geldig e-mailadres, of met een e-mailadres dat een ander actief lid al gebruikt, krijgen geen ID en staan vermeld in het blok Leden. Tik op een naam om een typfout te herstellen; **Deactiveren** verbergt iemand voor nieuwe vergaderingen zonder oude rapporten te wijzigen. Een nieuwe naam of e-mail geldt ook in vergaderingen waarvan het rapport nog niet is verstuurd; verstuurde rapporten veranderen nooit.
3. **+ Sprekers toevoegen**: vink een of meer leden aan (zoek ze met het zoekveld) en tik op **N sprekers toevoegen**; ze komen erbij in de volgorde waarin je ze aanvinkte. Een gastspreker die geen lid is: vul naam + e-mail in onder *Gastspreker* en tik op **Gastspreker toevoegen**. Met **↑ / ↓** bepaal je de volgorde in het feedbackformulier.
4. **Verwijderen** haalt iemand alleen uit deze vergadering; al gegeven feedback blijft bewaard.
5. Na de vergadering: **Inzamelen sluiten**, daarna **Voorbeeld** en **Versturen** per persoon, of **Alle onverzonden versturen** en **Mislukte opnieuw versturen**. De gele balk laat zien wanneer Proefrun of het test-e-mailadres aan staat.

## Install wizard (new club's copy only)
For a new club: make a copy of a **blank template Sheet** (never of a Sheet with real feedback), open it, then **Feedback Hub → Install wizard** (owner only; Google asks to allow new permissions first). The window shows 5 steps:
1. **Clear old data** empties Meetings, Recipients, Responses, Delivery Log and Members and resets Settings, after a yes/no that shows the counts. Other tabs are never touched. Do not run it on a live club Sheet.
2. **Member address**: in the Apps Script window click Deploy > New deployment > gear "Web app" > Execute as **Me** > Who has access **Anyone** > Deploy (Authorize access if asked), copy the Web app URL, paste it and press Save. It fills `Public Backend URL`. Only `.../exec` addresses are accepted (a Workspace `.../a/macros/<domain>/s/.../exec` address is turned into the plain form).
3. **Committee address**: the same clicks as a second New deployment, but Execute as **User accessing the web app** and Who has access **Anyone with Google account**. Paste and Save; it must differ from the member address. The committee link opens it with `?view=admin`.
4. **Member app**: press **Use the shared member app**. That is all: nothing to type and no account needed. It fills `PWA Base URL`, and your club's feedback stays in your own Sheet. **Other options** offers two other ways. **Make our own copy on GitHub**: paste a fine-grained GitHub key once (your account, All repositories, shortest expiry; Administration, Pages = read and write, Contents = read only). The key is kept only in hidden script storage and thrown away when the step ends; it never goes in a cell. The first Pages build takes 1 to 10 minutes. **I host the app myself**: paste the address of an app you host yourself.
5. **Finish** shows the committee link (send it privately) and a QR code of the member app address with SVG and PNG download.

## Installatiewizard (alleen kopie voor een nieuwe club)
Voor een nieuwe club: maak een kopie van een **lege sjabloon-Sheet** (nooit van een Sheet met echte feedback), open die en kies **Feedback Hub → Install wizard** (alleen de eigenaar; Google vraagt eerst om nieuwe rechten). Het venster toont 5 stappen:
1. **Oude gegevens wissen** maakt Meetings, Recipients, Responses, Delivery Log en Members leeg en zet Settings terug, na een ja/nee met de aantallen. Andere tabbladen blijven onaangeroerd. Gebruik dit niet op de Sheet van een draaiende club.
2. **Ledenadres**: klik in het Apps Script-venster op Implementeren > Nieuwe implementatie > tandwiel "Web-app" > Uitvoeren als **Ik** > Wie heeft toegang **Iedereen** > Implementeren (Toegang autoriseren als Google erom vraagt), kopieer de URL van de web-app, plak die en druk op Bewaar. Dit vult `Public Backend URL`. Alleen `.../exec`-adressen worden geaccepteerd (een Workspace-adres `.../a/macros/<domein>/s/.../exec` wordt de gewone vorm).
3. **Bestuursadres**: dezelfde klikken als tweede Nieuwe implementatie, maar Uitvoeren als **Gebruiker die de web-app opent** en Wie heeft toegang **Iedereen met een Google-account**. Plakken en bewaren; het moet een ander adres zijn dan het ledenadres. De bestuurslink opent het met `?view=admin`.
4. **Ledenapp**: druk op **Gebruik de gedeelde ledenapp**. Dat is alles: je hoeft niets te typen en hebt geen account nodig. Dit vult `PWA Base URL`, en de feedback van je club blijft in jullie eigen Sheet. **Andere opties** biedt twee andere manieren. **Maak onze eigen kopie op GitHub**: plak eenmalig een fine-grained GitHub-sleutel (je account, All repositories, kortste looptijd; Administration en Pages = lezen en schrijven, Contents = alleen lezen). De sleutel staat alleen in verborgen scriptopslag, wordt weggegooid als de stap klaar is en komt nooit in een cel. De eerste Pages-build duurt 1 tot 10 minuten. **Ik host de app zelf**: plak het adres van een app die je zelf host.
5. **Afronden** toont de bestuurslink (privé sturen) en een QR-code van het adres van de ledenapp met SVG- en PNG-download.

## Move to another GitHub account
The member app needs no code edits to run from another GitHub account. **Feedback Hub → Setup / Verify Tabs** writes the same steps into the Sheet tab `Move to another GitHub`:
1. On GitHub, open the app's repository and click **Fork**. Untick *Copy the main branch only* so the `gh-pages` branch is copied too.
2. In your fork, open **Settings → Pages**, pick *Deploy from a branch*, branch `gh-pages`, folder `/ (root)`, and save.
3. Copy the new app address (`https://<your-name>.github.io/<repo-name>/`) into `Settings` → `PWA Base URL`.
4. Put this Sheet's public web app `/exec` address (the deployment with access *Anyone*) into `Settings` → `Public Backend URL`.
5. Print new QR codes. Each QR link then carries `&api=<deployment id>` (the id part of that `/exec` address; the app rebuilds the address from it), and the app sends that meeting's feedback (also offline-queued feedback) there. Links without `api` keep using `pwa/config.js`.

## Privacy, Retention & Quotas
- The form collects no submitter login, name, email address, or phone number, and requests are sent without browser cookies (`credentials: "omit"`).
- Standard web hosting (GitHub/Cloudflare Pages) and Google infrastructure logs may briefly process network metadata, and writing style or specific comments can indirectly identify an author.
- Committee members with Sheet access can view raw submissions; individual recipients receive only their own report.
- Run **Feedback Hub → Purge Old Responses…** periodically (default: 365 days in `Settings`) to remove old feedback rows, and the names and email addresses in `Recipients` and `Delivery Log` of meetings older than that without newer feedback. The active meeting keeps its people and log, but its old feedback is removed too. A meeting without a readable date keeps its names. The `Members` list stays.
- Personal Gmail accounts typically allow **100 MailApp recipients/day** (displayed live in the Admin Panel via `MailApp.getRemainingDailyQuota()`).
