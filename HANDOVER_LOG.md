# Handover log

## 2026-12-12
- `npm test`: PASS, all 7 groups.
- Drive check: no existing "Toastmasters" / "Feedback Hub" files (search returned empty).
- Google connectors: Drive, Sheets, Docs, Gmail connected; no Apps Script connector exists, so deploy uses `@google/clasp`.
- Hosting decision (owner, TM002): GitHub Pages, public repo `Micho77/toastmasters-feedback-hub`.
  - `main` = whole project; `gh-pages` = `git subtree split --prefix pwa` (no Actions used).
  - Live: https://micho77.github.io/toastmasters-feedback-hub/ (HTTP 200). `config.js` still has the placeholder apiUrl.
  - Republish after a pwa change: commit on `main`, then `git push origin $(git subtree split --prefix pwa):gh-pages`.
- Waiting on owner: TM001 (enable Apps Script API + `npx @google/clasp login`), TM003 (kit onboarding).
- Backend (TM001 done by owner): `clasp create` made Sheet https://docs.google.com/spreadsheets/d/17AFE3IJQm-FzSHMpBp5IdVVJKQDOTMgQm6039g_20Jg and its script.
  - Gotcha: `clasp create` overwrote `apps-script/appsscript.json` with Google's default; restored from git before `clasp push`.
  - Deployed @1 "MVP v1.1.1"; exec URL set in `pwa/config.js`. Ping returns a Google sign-in page until the owner runs Feedback Hub > Setup / Verify Tabs once (OAuth grant).
- Setup run by owner from the script editor (menu had not shown yet). Ping: PASS `{"ok":true,"service":"toastmasters-feedback-hub","version":"1.1.1"}`. All 5 tabs exist.
- Settings: PWA Base URL = https://micho77.github.io/toastmasters-feedback-hub/ ; Test Email Override = owner's own address (clear before go-live).
- Test meeting `2026-12-test` (written straight into Meetings/Recipients via the Sheets connector), 6 placeholder recipients on example.invalid.
- Live E2E (scratch script against /exec), all PASS:
  config returns 6 recipients and zero emails; wrong key rejected; 40 submissions in 2 batches (25+15) all SAVED;
  replay of 10 -> 10 DUPLICATE; checkBatch confirms 40; Responses has exactly 40 rows; `=HYPERLINK(...)` stored as text (guard apostrophe).
  Closed: config and POST both return MEETING_CLOSED. Meeting reopened afterwards for the owner's phone test.
- Hosted PWA in the built-in browser: meeting label + 6 people load (CORS OK). Service worker did NOT register there
  ("unknown error occurred when fetching the script", though fetch of sw.js is 200 JS) - most likely the embedded browser; confirm on a real phone (offline test).
- NOT RUN yet: Preview and Send all unsent (need the owner in the Admin Panel; Test Email Override routes all 6 to the owner).
- Owner ran Preview + Send all unsent (TM006): PASS. Delivery Log has 7 TEST_SENT rows (one single send, then all 6), every one redirected to the owner's own address by Test Email Override; "production status unchanged" (nothing marked SENT). Owner replaced test recipient 1 with a real member name/address for the test; she received nothing because of the override.
- 2026-12-12 card RJ7cmlCC landed (538eb10). Deployed: public deployment updated to @3 (v1.2.0, ping 1.2.0), admin deployment updated to @4 (USER_ACCESSING/ANYONE, redirects to Google sign-in). Public ?view=admin returns ACCESS_DENIED JSON. Live config: 6 recipients, no emails. Admin URL kept out of the repo.

## 2026-12-12 deploy v1.3.0 (card v6lwlblB, main a219e0e)
- Public web app deployment @5, admin deployment @6, PWA gh-pages 36a8c64 (cache v4).
- No live check run: owner rule 12 Dec, no testing by default; Michael checks it himself.

## 2026-12-13 deploy (card 4E37Of35, main 3ee9b77)
- Admin page auto-refresh every 30 s. Public deployment @7, admin @8. No PWA change. No live check (owner rule).

## 2026-12-13 deploy (cards OidupAjC, PWEGpXoV, XgynQymX, UEDfM5kg, main b2444c4)
- Backend first: public @9, admin @10; then PWA gh-pages da29ccc (cache v5). No live check (owner rule).

## 2026-12-13 deploy (card pyFm3xH9, main a9c3079)
- Portable app. Public @11, admin @12, PWA gh-pages 16a4a17. Owner: run Setup / Verify Tabs, fill Public Backend URL. No live check (owner rule).

## 2026-12-13 deploy (card OidupAjC reopen, main 5b06f86)
- PWA only (no backend change): gh-pages 72c0e9a, cache v6. Android Enter jumps to next box; paste keeps words. No live check (owner rule).

## 2026-12-13 deploy (card JGK3TU3a, main ec0bf7d) and move to new GitHub account
- Repo moved to tastytoasterroaster/toastmasters-feedback-hub (origin; old Micho77 kept as remote oldhome, its site still serves). PWA gh-pages 72c0e9a on new Pages; Settings PWA Base URL set to the new site.
- Install wizard: admin @13, owner allowed new scopes, then public @14. Public config call answers JSON (no auth error). No live wizard run (owner rule).

## 2026-12-13 deploy (card JGK3TU3a fix, main b3e1223)
- Wizard and admin sidebar were blank (QR code include parsed as HTML). Admin rolled back to @12 at once, then fix: admin @15, public @16.

## 2026-12-13 deploy (card l8nlNvGy, main 88baf1c)
- Wizard step 2 is now a guided paste-in of the two web addresses (automatic deploys need Google Cloud terms). Admin @17, public @18. Public config call answers JSON. New blank template Sheet made from this code.

## 2026-12-13 deploy (card CnCidDyg, main 086c5d6)
- Wizard links to the script window in steps 2 and 3; Finish shows done. Admin @19, public @20. Public config call answers JSON. Blank template remade from this code.

## 2026-12-27 deploy (card AUWplIkt, main 866b11a)
- Report emails go out without blocking member submits; purge deletes only expired rows; Responses and Delivery Log warn before hand edits (after Setup / Verify Tabs). Admin @21, public @22. Public config call answers JSON. Blank template not remade yet (waits for the next two backend cards).

## 2026-12-27 deploy (card TOYEV2VG, main ad4fe12)
- The manual purge also removes Recipients and Delivery Log rows of old meetings without feedback left. Admin @23, public @24. Public config call answers JSON. Blank template not remade yet (waits for LA3i917r).

## 2026-12-27 deploy (card LA3i917r, main 8235071)
- Admin panel: button to release a report stuck on SENDING for more than 10 minutes; Sheet writers flush before they release the lock. Admin @25, public @26. Public config call answers JSON. Blank template remade from this code and read back empty.

## 2026-12-30 deploy (card 2q5vAMgd, main 03d5ed0)
- Six audit bug fixes (wizard reset/.html, locked/non-overwriting auto-refresh, QR v11-14 up to 362 bytes, per-submission backend id in PWA, admin polish).
- Admin @27, public @28 (ping JSON OK); PWA gh-pages 0078d24 (cache v7). Blank template remade (1CXC1DXh..) and card w6ijh6VC updated; older templates kept. No live E2E test (owner rule).

## 2027-01-01 deploy (card 1fBvChJH, main d2a0502)
- Committee check always confirms the person is still an editor; clear message when phone storage fails; same-day clubs kept apart; wizard build note only for an own GitHub copy; backend split into Code, Admin, Email and Helpers.
- Admin @29, public @30 (ping JSON OK); PWA gh-pages 8f9a032 (cache v8, all files compared). Blank template 1CXC1DXh.. updated in place with `clasp push` to its own script, so the link on card w6ijh6VC stays the same. No live E2E test (owner rule).

## 2027-01-01 deploy (card Zbfckxoe, main 33c6cb0)
- Install wizard step 4: the shared member app is the one-click default; own GitHub copy and self-hosting sit under "Other options".
- Admin @31, public @32 (ping JSON OK). PWA unchanged. Template 1CXC1DXh.. updated in place, card w6ijh6VC step 4 rewritten. No live E2E test (owner rule).
