# Lead Gathering Survey

A mobile-friendly React survey that sends submissions through a Cloudflare Pages Function to a Google Apps Script Web App, which appends each lead to Google Sheets. The Google webhook URL remains server-side.

## Run locally

Requirements: Node.js 20.19+ (or 22.12+) and npm.

```bash
npm install
npm run dev
```

Run the Cloudflare Function tests with:

```bash
npm test
```

Vite alone serves the frontend but does not emulate Pages Functions. To test the complete flow locally, install Wrangler, build, and run Pages locally:

```bash
npm install
npm run build
npx wrangler pages dev dist
```

For local full-flow testing, create an uncommitted `.dev.vars` file:

```dotenv
GOOGLE_SHEETS_WEBHOOK_URL=https://script.google.com/macros/s/YOUR_DEPLOYMENT_ID/exec
```

## Set up Google Sheets and Apps Script

1. Create or open the destination Google Sheet.
2. Use the target tab `GE General Form`. This installation also verifies its configured tab ID, `1141860031`.
3. Add these headers to row 1 in this exact order:

   1. Date
   2. Roadshow Location
   3. Roadshow State
   4. Full Name
   5. Mobile Number
   6. IC Num (last 4 digits)
   7. Agent Name
   8. Agent ID
   9. Agent Email
   10. GM Name
   11. Current Insurance Company
   12. Age Band
   13. Marital Status
   14. Employment Type
   15. Monthly Income
   16. Existing Insurance Plan
   17. Financial Priorities in the next 12 months
   18. Presentation Done
   19. Potential Follow Up
   20. On the Spot Close Case
   21. ANP
   22. Submission Timestamp
   23. Submission ID
   24. Email Sent Timestamp

4. In the Sheet, select **Extensions → Apps Script**.
5. Replace the editor contents with [`google-apps-script/Code.gs`](google-apps-script/Code.gs) and save.
6. Select **Deploy → New deployment**, choose **Web app**, execute as yourself, and set access to **Anyone**.
7. Authorize the script and copy the deployed Web App URL ending in `/exec`. Keep it private.

The first button, **Continue**, validates the main form and opens the outcome popup locally. It makes no submission request and saves no partial lead. **Confirm & Submit** sends both sections in one `action: "submit"` request. Apps Script verifies the 24 headers and writes one complete row to `GE General Form` (tab ID `1141860031`): 17 lead fields, four outcome fields, the server-generated timestamp and Submission ID, and a blank Email Sent Timestamp. It flushes once and verifies the outcomes, timestamp, and ID in one range read before reporting success; it does not scan existing Submission IDs. Row 1 is never modified. The `Submission ID` and `Email Sent Timestamp` columns can be hidden.

Keep the popup open until the final save succeeds. Errors preserve both sections' answers; **Back** returns to the main form for corrections. Refreshing or closing before final submission loses the in-memory draft. Confirmation is disabled while saving. A timeout does not prove the row was not saved: check with the administrator before resubmitting. The app does not automatically retry writes.

The legacy `create` and `complete` actions remain for previously opened forms: create writes a partial row and returns its ID; complete finds that ID and updates the outcomes. Keep these handlers during rollout. The new UI uses only `submit`.

### Sharing the Apps Script project with Leadlane

`Code.gs` supplies the project's single global `doPost(e)` and `doGet(e)` dispatcher. Remove the old global wrappers that call `LeadlaneScript.handlePost(e)` or `LeadlaneScript.handleGet(e)` directly, and remove or rename any other duplicate global web handlers. Keep the `LeadlaneScript` service implementation/library in place.

Cloudflare automatically adds `route=general` to the configured Apps Script URL for both survey submits and health checks. Unqualified requests with action `submit`, `create`, or `complete` also use the survey writer. Other requests without a route (or with `route=leadlane`) still use Leadlane when it is installed. Other integrations with separate web handlers need their own explicit dispatcher routes before being used in this shared project. This file also works as a standalone survey project without Leadlane.

Deploy Apps Script first as a new version of the existing deployment, then deploy the Cloudflare Function and frontend together. Otherwise the new frontend's `submit` action could reach an old backend that does not support it. The existing `GOOGLE_SHEETS_WEBHOOK_URL` can retain its `/exec` URL. Open `/exec?route=general` to check service `GE Survey Lead Submission` and build `2026-12-21-single-submit-v8`. Health checks verify access to the destination and its headers. No Sheet-column migration is needed.

Google Sheets tables may have typed columns that reject `setNumberFormat()`. `Code.gs` writes values without changing any column formats, including email timestamps. Phone/IC/Agent ID values use literal-text entries to retain leading zeroes. ANP is saved as a number and verified using raw `getValues()` rather than formatted currency text. The existing table controls date, timestamp, and currency display.

New submissions write `Submission Timestamp` at final confirmation as an explicit `yyyy-MM-dd HH:mm:ss` string in `Asia/Kuala_Lumpur` time and verify it after flushing. If the column converts that string to a Date, verification normalizes the Date to the same timezone and pattern. The legacy completion handler leaves its original timestamp unchanged. Existing blank timestamps are not backfilled because their exact submission times are unknown.

Google Sheets is the source of truth for lead records. The sibling `Leads_Tracker` project's `apps-script/main.ts` resolves permitted surveys/locations from `Roadshow Analytics`, and `SheetStore.readTabs()` reads the survey rows directly on lookup. It does not import survey submissions into a separate lead store or modify survey rows. Its authentication features have separate writes to `Login and Password` and Script Properties (credentials/session handling); those are not lead-data writes. Keep that implementation in place when replacing the shared dispatcher. Email reports also read the survey tabs and stamp only `Email Sent Timestamp` after delivery.

Verification: `node --test tests/app-submit-flow.test.mjs tests/submit-lead.test.mjs tests/apps-script-routing.test.mjs tests/leadlane-sheet-integration.test.mjs tests/roadshow-locations.test.mjs`. Component-handler tests exercise Continue without a submission request, combined confirmation, retained answers after errors, and double-click protection. Native browser required/pattern validation needs a browser check. The Leadlane integration test uses the actual sibling generated bundle when present and skips explicitly otherwise. It verifies that a single-submit row is visible through an authenticated lookup, Sheet edits appear on the next lookup, and lookups perform no sheet writes. All tests use simulated Sheets; no real leads or emails are created.

## Send grouped agent reports

After saving the Apps Script, reload the Google Sheet. An **Agent Reports** menu will appear next to **Extensions**. Select **Install/reinstall daily midnight sending** once to create the daily time-driven trigger at approximately 12:00 AM in the `Asia/Kuala_Lumpur` timezone. Apps Script trigger times are approximate rather than exact. The **Send unsent agent reports now** menu item remains available as a manual fallback.

Both automatic and manual sending scan `GDG Form`, `GE General Form`, `Baby Fair Survey`, `Hospital Survey`, and `Wedding Expo Survey`, then send one consolidated email to each unique Agent Email. Leads for the same agent are combined even when they came from different tabs, with a separate table for each Roadshow Location. Every table includes a `Survey` column containing the source tab name.

Each configured tab must contain `Agent Email`, `Presentation Done`, `Potential Follow Up`, `On the Spot Close Case`, and `Email Sent Timestamp` headers. Column positions and header capitalization may differ between tabs. The report function does not require or validate ANP. Only completed popup submissions with a valid Agent Email and a blank `Email Sent Timestamp` are included. If a tab contains `3 month / 6 month PA?`, that answer must also be completed. After each agent's email succeeds, the included rows are stamped in their source tabs so they are not sent again. Automatic failures are recorded in Apps Script **Executions**; the manual fallback sends only the rows still left unstamped. The first run will ask the Google account that owns the script to authorize email sending. Agent report delivery does not send WhatsApp notifications.

### Two-hour roadshow lead-count updates

[`google-apps-script/RoadshowWhatsAppUpdater.gs`](google-apps-script/RoadshowWhatsAppUpdater.gs) is a **separate, optional Apps Script project** for the WhatsApp lead-count message. Do not paste it alongside the survey web-app `Code.gs`; agent report delivery in `Code.gs` is email-only. It reads the `GE Survey Form` and `Hospital Survey` tabs in the Leads Gathering spreadsheet and uses the `Master Roadshow Listing` tab (`Roadshow Venue`, `Start Date`, `End Date`) as its date authority. Enter a separate schedule row for each run of a repeated venue. Undated rows are ignored.

The message keeps all-time `Total leads` and the previous `New since last update` count-difference behavior. `Roadshow Status` shows up to four current/recent or nearest upcoming runs. `By Roadshow Location` shows both the total and the increase since the last successful update for each ongoing run or one that ended within the last three calendar days. It counts only leads dated within that run; a previous run at the same venue is not mixed into a newer run. The per-location increase uses the same existing per-survey row baselines as the general increase, so it needs no extra Script Properties. The updater stays silent when there are no new leads, unless `SKIP_IF_NO_NEW_LEADS` is changed to `false`.

In the standalone Apps Script project's **Project Settings → Script Properties**, set `WHAPI_TOKEN` and `WHAPI_CHAT_ID` (the WhatsApp group ID). Rotate the old token if it was pasted or shared. Save the replacement script, run `sendRoadshowUpdate` once to authorize and test it, then run `createTwoHourTrigger` once. The installer replaces only the updater's own trigger; the existing `lastCount_GE Survey Form` and `lastCount_Hospital Survey` Script Properties are retained, so the next message reports only leads added since its last successful send. A failed Whapi request leaves those counts unchanged for the next run.

## Deploy to Cloudflare Pages

1. Push this project to a Git provider and create a Cloudflare Pages project for the repository.
2. Use `npm run build` as the build command and `dist` as the output directory.
3. In the Pages project, open **Settings → Environment variables** and add this encrypted variable for Production (and Preview if needed):
   - `GOOGLE_SHEETS_WEBHOOK_URL`: the Apps Script `/exec` URL.
4. Redeploy after adding or changing variables.

The browser posts survey answers only to `/api/submit-lead`, once after both sections are complete. Cloudflare validates and cleans all fields together and forwards `action: "submit"` to Apps Script. Existing `create`/`complete` API requests remain supported during rollout. All questions in `Your Profile` and GM Name are optional. ANP appears and is required only when `On the Spot Close Case` is `Yes`; it remains blank when the answer is `No`.

## Test a submission

1. Open the deployed Pages URL.
2. Complete the required fields and accept consent. Profile answers, including insurance plans and priorities, are optional.
3. Click **Continue**; confirm the popup opens immediately and no `/api/submit-lead` request occurs yet. No row should exist for this draft.
4. Answer the popup, click **Confirm & Submit**, and wait for success. Verify one `/api/submit-lead` POST and one complete row in `GE General Form`. Compare network request counts and measured latency with the previous two-step flow; final-save time still includes Google's service latency and lock waits.
5. For a negative test, omit a required field and confirm that the form prevents submission.

Never commit `.dev.vars`, `.env`, or a real webhook URL. `.env.example` documents the variable name only.

## Admin-managed roadshow locations

The form loads its location options from the shared workbook via GET /api/roadshow-locations. Set the Cloudflare Pages server variable LEADLANE_APPS_SCRIPT_URL to the deployed Leads_Tracker Apps Script /exec URL (the account/configuration backend, not this survey webhook). Publish the location-management Code.gs in that project first. Redeploy this website once after setting the variable. GOOGLE_SHEETS_WEBHOOK_URL continues to point to this survey's existing submission script.

Manage GE General Form options in the Leads_Tracker admin page. Refresh/open the form to see changes. Failed configuration reads show Retry; inactive locations are excluded and no hardcoded dropdown fallback is used. Existing submissions are not edited.
