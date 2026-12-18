# Email campaign reply watcher

Company rule (17 Dec 2026): no automation or cloud connection to the shared OneDrive/SharePoint. So it runs in two places:

- **GitHub Actions, every 30 minutes** (works while every office computer is off): posts each new real reply to the
  Teams group chat. It remembers what it already posted in a small file of scrambled message ids (Actions cache).
- **The marketing PC, every 30 minutes while it is on**: adds each new real reply as a line in the replies Excel on that
  PC (it catches up after the PC was off). Someone copies that Excel to the shared drive by hand.

Each run:
1. Reads the campaign Gmail mailboxes (read-only access).
2. Keeps only replies to our campaign emails (same email thread, or a reply whose subject the sender's mail server
   tagged, from someone we emailed), so warm-up emails and other mail are ignored.
3. Keeps only real replies: "stop", "no", not interested, wrong person, out of office and bounces are left out.
4. Teams (GitHub) or the Excel (PC) for the new ones; ones already done are skipped.

The run history shows counts only, never names, addresses or reply text. All keys are GitHub secrets (or the PC's
local settings file); none are in the code.

## Excel columns (the PC's file)
Received (Texas time) | Mailbox | From name | From email | Landlord or partner | Subject | Reply |
Who follows up | Next step | Status | Gmail message id

The table in the Excel is named `Replies`, with these column headings in this order.

## Secrets (Settings > Secrets and variables > Actions)
| Secret | What |
|---|---|
| `GMAIL_SALES_ADDRESS`, `GMAIL_SALES_CLIENT_ID`, `GMAIL_SALES_CLIENT_SECRET`, `GMAIL_SALES_REFRESH_TOKEN` | first mailbox |
| `GMAIL_ASAD_ADDRESS`, `GMAIL_ASAD_CLIENT_ID`, `GMAIL_ASAD_CLIENT_SECRET`, `GMAIL_ASAD_REFRESH_TOKEN` | second mailbox |
| `TEAMS_WEBHOOK_URL` | the Power Automate flow "Send webhook alerts to a chat" for the group chat |

## Run by hand
Actions > Watch campaign replies > Run workflow.

## Local test
`OUTPUT=csv:replies_test.csv python watcher.py` with the Gmail variables set: writes a local CSV.
