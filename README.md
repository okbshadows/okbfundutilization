# OKB Fund Utilization — back end

Back end of the nationwide **Oplan Kontra Baha (OKB) fund utilization monitor**
(OKB Secretariat, Bureau of Equipment, DPWH).

- **Database:** Google Sheet *OKB Fund Utilization Database (backend)*, in the Drive folder *OKB Fund Utilization of Regions 2026*
- **Engine:** Google Apps Script (`Code.gs`) bound to that sheet
- **Front end (next step):** GitHub Pages, reading the script's web-app URL

## What it keeps
- All 17 regions and every Regional Office / DEO (from the PGD *DPWH DEOs* list)
- Every regional report version since Dec 2, 2026, with the figures of each fund line
- **Who sent each file:** sender name, email, position and office, plus the email's date and time
- Every file, linked to its copy in Google Drive
- A tamper-evident audit log of every change

## Rules the script enforces
1. **Nothing is overwritten.** A new figure is a new row in `line_entries` that points to the row it replaces.
2. **Every change has a reference.** Each entry must point to a document, each document to a Drive file, and each document to the email that brought it.
3. **Corrections and adjustments need a reason.**
4. **Auditable.** Every write adds a row to `audit_log`, chained by SHA-256. Use *OKB Database → Verify audit chain* to check it.

The tables are listed in [SCHEMA.md](SCHEMA.md).

## Setup (one time)
1. Open the database sheet → **Extensions → Apps Script**.
2. Replace the contents of `Code.gs` with this repo's `Code.gs`.
3. Project Settings → tick **Show "appsscript.json"**, then replace it with this repo's `appsscript.json`.
4. Run the function **`setup`** once and allow the permissions. It:
   - checks the audit chain,
   - builds the two view tabs,
   - locks the append-only tabs,
   - starts the inbox check every 5 minutes.
5. Reload the sheet → **OKB Database → Set API token…** (any secret of 24+ characters).
6. **Deploy → New deployment → Web app** · Execute as **Me** · Who has access **Anyone** → copy the URL.

## How a new report gets in
1. A report arrives in the OKB Outlook mailbox.
2. The data manager (Claude) reads it, saves the file to the region's Drive folder (`yyyy.mm.dd name`), and drops a change request (`.json`) into Drive → *00 Database inbox (change requests)*.
3. Within 5 minutes the script applies it:
   - It moves the request to `processed` and writes a result file beside it.
   - If the request has a problem, the script moves it to `failed` with the error.

Example change request (the steps run in order; `$msg.message_id` uses the result of the step named `msg`):

```json
{
  "action": "batch",
  "actor": "Claude (data manager) for the OKB Secretariat",
  "steps": [
    { "action": "registerMessage", "ref": "msg", "message": {
        "channel": "OKB email (Outlook)", "received_at": "2026-12-08T08:42:00+08:00",
        "subject": "OKB fund utilization – Region IV-A", "outlook_item_id": "AAMk…", "region_id": "IV-A",
        "sender": { "name": "Juan Dela Cruz", "email": "jdc@dpwh.gov.ph",
                    "position": "Engineer III", "office": "DPWH Regional Office IV-A" } } },
    { "action": "registerDocument", "ref": "doc", "document": {
        "message_id": "$msg.message_id", "region_id": "IV-A", "date_received": "2026-12-08",
        "drive_file_id": "1AbC…" } },
    { "action": "recordReport", "report": {
        "region_id": "IV-A", "report_as_of": "2026-12-08", "primary_document_id": "$doc.document_id",
        "reason": "Newer regional submission", "close_missing_lines": false,
        "entries": [ { "office_id": "IV-A-01", "line_label": "", "allotment_php": 7500000,
                       "obligated_php": 7100000, "disbursed_php": 0, "stage_code": 4,
                       "status_remarks": "Contract signed Dec 5, 2026" } ] } }
  ]
}
```

A batch is not all-or-nothing. If a step fails, the steps before it stay recorded, and the error file says which step failed.

## Read API (no token)
`GET <web-app URL>?action=…`

| action | returns |
|---|---|
| `summary` | totals per region and nationwide |
| `regions`, `offices&region=IV-A` | reference lists |
| `current&region=IV-A` | latest figures of every open line |
| `region&region=IV-A` | one region: lines (with Drive links), notes, reports, follow-ups |
| `history&line=LN-0182` | every entry of a line, with its document and audit rows |
| `reports`, `documents`, `messages`, `followups` (each `&region=` optional) | logs |
| `audit&limit=200` | latest audit rows |
| `verify` | audit chain check |

Add `&callback=fn` for JSONP.

## Write API (token)
Send `POST` with JSON `{ "token": "…", "action": "…", … }`. The actions are the same as the inbox:
- `registerMessage`
- `registerDocument`
- `recordReport`
- `recordEntry` (CORRECTION / ADJUSTMENT / UPDATE, reason required)
- `closeLine`
- `addFollowUp`
- `batch`

## Known gaps in the history
- **Senders before Dec 8, 2026 were not captured.** Those files came through the Secretariat's chat or the Messenger group, so their `inbound_messages` rows have no sender.
- **The Dec 4 Region I baseline** came from a group-chat consolidation that is not yet in Drive.
- **History times are monitor update times.** For entries before the email workflow, `recorded_at` is when the monitor was updated.
