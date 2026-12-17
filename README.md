# Email campaign reply watcher

Runs on GitHub Actions every 30 minutes, so it works while every office computer is off.

1. Reads the campaign Gmail mailboxes (read-only access).
2. Keeps only replies to our campaign emails (same email thread), so warm-up emails and other mail are ignored.
3. Keeps only real replies: "stop", "no", not interested, wrong person, out of office and bounces are left out.
4. Adds new replies as lines in the replies Excel on SharePoint/OneDrive. Replies already in the Excel are skipped.
5. Posts each new reply to a Teams group chat or channel (optional, Teams Workflows webhook).

The run history shows counts only, never names, addresses or reply text. All keys are GitHub secrets; none are in the code.
Until every key is in place, each run just reports what is missing and ends without failing.

## Excel columns
Received (Texas time) | Mailbox | From name | From email | Landlord or partner | Subject | Reply |
Who follows up | Next step | Status | Gmail message id

The table in the Excel must be named `Replies`, with these column headings in this order.

## Secrets (Settings > Secrets and variables > Actions)
| Secret | What |
|---|---|
| `GMAIL_SALES_ADDRESS`, `GMAIL_SALES_CLIENT_ID`, `GMAIL_SALES_CLIENT_SECRET`, `GMAIL_SALES_REFRESH_TOKEN` | first mailbox |
| `GMAIL_ASAD_ADDRESS`, `GMAIL_ASAD_CLIENT_ID`, `GMAIL_ASAD_CLIENT_SECRET`, `GMAIL_ASAD_REFRESH_TOKEN` | second mailbox |
| `MS_TENANT_ID`, `MS_CLIENT_ID`, `MS_CLIENT_SECRET` | Microsoft app (Graph, application permission `Sites.Selected` with write on the Excel's site) |
| `EXCEL_SITE` | e.g. `contoso.sharepoint.com:/sites/SiteName` |
| `EXCEL_PATH` | path of the Excel inside the site's document library |
| `TEAMS_WEBHOOK_URL` | optional: from Teams > the group chat > Workflows > "Send webhook alerts to a chat" |

## Run by hand
Actions > Watch campaign replies > Run workflow.

## Local test (no Excel)
`OUTPUT=csv:replies_test.csv python watcher.py` with the Gmail variables set: writes a local CSV instead.
