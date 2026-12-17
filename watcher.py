"""Email campaign reply watcher (runs on GitHub Actions every 30 minutes).

Every run:
  1. signs in to each campaign Gmail mailbox (read-only),
  2. finds replies to our campaign emails only (same thread as an email we sent with a campaign subject), so warm-up
     emails and anything else in the inbox are ignored,
  3. keeps only real replies: "stop", "no", not interested, wrong person, out of office and bounces are left out,
  4. adds the new ones as lines in the replies Excel (Microsoft Graph), skipping ones already there,
  5. posts each new reply to a Teams group chat or channel (Teams "Workflows" webhook), if TEAMS_WEBHOOK_URL is set.

Standard library only. Prints counts only, never names, addresses or reply text (the run history of a public repository
can be read by anyone). All keys come from environment variables (GitHub secrets), never from this file. Until every key
is in place, a run just reports what is missing and ends without failing.

Environment:
  MAILBOXES                      e.g. "sales,asad" (names used below)
  GMAIL_<NAME>_ADDRESS           the mailbox address (shown in the Excel's Mailbox column)
  GMAIL_<NAME>_CLIENT_ID / GMAIL_<NAME>_CLIENT_SECRET / GMAIL_<NAME>_REFRESH_TOKEN
  MS_TENANT_ID / MS_CLIENT_ID / MS_CLIENT_SECRET   Microsoft app (Graph, application permission)
  EXCEL_SITE                     SharePoint site of the Excel, e.g. "contoso.sharepoint.com:/sites/Marketing"
                                 (or EXCEL_OWNER = a user principal name, for a personal OneDrive)
  EXCEL_PATH                     path of the Excel inside that library, e.g. "Marketing/Replies.xlsx"
  EXCEL_TABLE                    table name inside the Excel (default "Replies")
  LOOKBACK_DAYS                  how far back to look each run (default 3; already-logged replies are skipped)
  TEAMS_WEBHOOK_URL              optional: Teams Workflows webhook ("Send webhook alerts to a chat/channel")
  OUTPUT                         "excel" (default) or "csv:<path>" for a local test run
"""
import base64
import csv
import datetime as dt
import json
import os
import re
import sys
import urllib.error
import urllib.parse
import urllib.request
from email.utils import parseaddr, parsedate_to_datetime

# 1st-email subjects of the 17 Dec 2026 sequence calendar (December, January and February versions). [City] and the
# like are matched as "anything". Follow-ups thread under the same subject, so "Re: <subject>" matches too.
CAMPAIGN_SUBJECTS = [
    ("Landlord", r".+ rentals and your 2026 taxes"),
    ("Landlord", r"your .+ rentals in the new year"),
    ("Landlord", r"before you file: your .+ rentals"),
    ("Partner", r"your clients' rentals before busy season"),
    ("Partner", r"your clients' rentals in the new year"),
    ("Partner", r"your clients' rentals this tax season"),
]
COLUMNS = ["Received (Texas time)", "Mailbox", "From name", "From email", "Landlord or partner", "Subject", "Reply",
           "Who follows up", "Next step", "Status", "Gmail message id"]
REAL = "Needs a reply"       # the only kind that is logged and posted to Teams
STOP_WORDS = re.compile(r"\b(stop|unsubscribe|remove me|take me off|not interested|no thanks|no thank you|"
                        r"do not (email|contact)|don't (email|contact))\b", re.I)
OOO_WORDS = re.compile(r"\b(out of (the )?office|automatic reply|auto(matic)?[- ]?reply|on vacation|away from (my|the) "
                       r"(desk|office)|limited access to email)\b", re.I)
NOT_LEAD = re.compile(r"\b(wrong (person|email|address|number)|not me|no longer (own|have|live)|(sold|don't own|do not own) "
                      r"(the|that|this|those|these|my) (house|home|homes|property|properties)|deceased|passed away|"
                      r"retired)\b", re.I)
JUST_NO = re.compile(r"^\s*(no|nope|n|no\.|not now|not interested|pass|no thanks?( you)?)[\s.!]*$", re.I)
TEXAS = dt.timezone(dt.timedelta(hours=-6))       # CST; display only


def http(method, url, data=None, headers=None, form=False):
    body = None
    headers = dict(headers or {})
    if data is not None:
        if form:
            body = urllib.parse.urlencode(data).encode()
            headers["Content-Type"] = "application/x-www-form-urlencoded"
        else:
            body = json.dumps(data).encode()
            headers["Content-Type"] = "application/json"
    req = urllib.request.Request(url, data=body, headers=headers, method=method)
    try:
        with urllib.request.urlopen(req, timeout=60) as r:
            raw = r.read()
            return json.loads(raw) if raw else {}
    except urllib.error.HTTPError as e:
        # status and Google/Microsoft error code only; the body can echo request details
        try:
            err = json.loads(e.read() or b"{}")
            code = err.get("error", {}).get("status") if isinstance(err.get("error"), dict) else err.get("error")
        except ValueError:
            code = "?"
        raise RuntimeError(f"{method} {urllib.parse.urlsplit(url).netloc} failed: HTTP {e.code} {code}") from None


# ---------- Gmail ----------
def gmail_token(name):
    p = f"GMAIL_{name.upper()}_"
    r = http("POST", "https://oauth2.googleapis.com/token", {
        "client_id": os.environ[p + "CLIENT_ID"], "client_secret": os.environ[p + "CLIENT_SECRET"],
        "refresh_token": os.environ[p + "REFRESH_TOKEN"], "grant_type": "refresh_token"}, form=True)
    return r["access_token"]


def gmail(token, path, **params):
    q = ("?" + urllib.parse.urlencode(params, doseq=True)) if params else ""
    return http("GET", f"https://gmail.googleapis.com/gmail/v1/users/me/{path}{q}",
                headers={"Authorization": f"Bearer {token}"})


def header(msg, name):
    for h in msg.get("payload", {}).get("headers", []):
        if h["name"].lower() == name.lower():
            return h["value"]
    return ""


def campaign_kind(subject):
    s = re.sub(r"^\s*((re|fw|fwd|aw)\s*:\s*)+", "", subject or "", flags=re.I).strip()
    for kind, pat in CAMPAIGN_SUBJECTS:
        if re.fullmatch(pat, s, flags=re.I):
            return kind
    return None


TAG_PREFIX = re.compile(r"^\s*(re|fw|fwd|aw|automatic reply|auto[- ]?reply|autoreply|out of office|undeliverable|"
                        r"\*{1,3}\s*spam\s*\*{1,3}|\[(spam|external|ext|caution|suspicious)\]|external|caution)\s*:?\s*",
                        re.I)


def campaign_kind_in(subject):
    """Some mail servers rewrite a reply's subject ("***Spam*** ...", "[EXTERNAL] ...", "Automatic reply: ...") and
    Gmail then files the reply in a new thread without our email: strip those known tags, then match exactly."""
    s = (subject or "")[:300]
    for _ in range(6):
        t = TAG_PREFIX.sub("", s, count=1)
        if t == s:
            break
        s = t
    return campaign_kind(s)


def we_emailed(token, address):
    """True only if one of our campaign emails went to this address (keeps strangers from posing as replies)."""
    if not re.fullmatch(r"[^\s\"'@()<>]+@[^\s\"'@()<>]+", address or ""):
        return False
    sent = gmail(token, "messages", q=f'in:sent to:"{address}" newer_than:120d', maxResults=20).get("messages", [])
    for m in sent:
        msg = gmail(token, f"messages/{m['id']}", format="metadata", metadataHeaders=["Subject"])
        if campaign_kind(header(msg, "Subject")):
            return True
    return False


def plain_text(payload):
    """The text/plain part of a message (falls back to stripped HTML)."""
    def walk(p):
        if p.get("mimeType") == "text/plain" and p.get("body", {}).get("data"):
            yield "plain", p["body"]["data"]
        if p.get("mimeType") == "text/html" and p.get("body", {}).get("data"):
            yield "html", p["body"]["data"]
        for c in p.get("parts", []) or []:
            yield from walk(c)
    parts = list(walk(payload))
    for want in ("plain", "html"):
        for kind, data in parts:
            if kind == want:
                txt = base64.urlsafe_b64decode(data + "=" * (-len(data) % 4)).decode("utf-8", "replace")
                if kind == "html":
                    txt = re.sub(r"<br\s*/?>|</p>|</div>", "\n", txt, flags=re.I)
                    txt = re.sub(r"<[^>]+>", "", txt)
                return txt
    return ""


def new_text(txt):
    """The reply's own words: drop the quoted email below "On ... wrote:" / "From:" / "> " lines."""
    out = []
    for line in txt.replace("\r", "").split("\n"):
        if re.match(r"\s*(On .+wrote:|-----\s*Original Message|From:\s|Sent from my )", line):
            break
        if line.lstrip().startswith(">"):
            continue
        out.append(line)
    return re.sub(r"\n{3,}", "\n\n", "\n".join(out)).strip()[:1000]


def sort_reply(msg, from_email, text):
    subj = header(msg, "Subject")
    if re.search(r"mailer-daemon|postmaster", from_email, re.I) or re.search(r"undeliver|delivery (status|failure)",
                                                                              subj, re.I):
        return "Bounced"
    auto = header(msg, "Auto-Submitted").lower()
    if (auto and auto != "no") or header(msg, "X-Autoreply") or header(msg, "X-Autorespond") or OOO_WORDS.search(subj) \
            or OOO_WORDS.search(text[:300]):
        return "Out of office"
    if JUST_NO.match(text) or STOP_WORDS.search(text[:400]):
        return "Stop or not interested"
    if NOT_LEAD.search(text[:400]):
        return "Not a lead"
    return REAL


def replies_in(name, lookback_days):
    token = gmail_token(name)
    me = gmail(token, "profile")["emailAddress"].lower()
    found, seen_threads, page = [], {}, None
    while True:
        params = {"q": f"newer_than:{lookback_days}d -from:me", "maxResults": 100, "includeSpamTrash": "true"}
        if page:
            params["pageToken"] = page
        res = gmail(token, "messages", **params)
        for m in res.get("messages", []):
            tid = m["threadId"]
            if tid not in seen_threads:      # is this a thread we started with a campaign email?
                th = gmail(token, f"threads/{tid}", format="metadata", metadataHeaders=["Subject", "From"])
                kind = None
                for tm in th.get("messages", []):
                    if "SENT" in tm.get("labelIds", []) and parseaddr(header(tm, "From"))[1].lower() == me:
                        kind = kind or campaign_kind(header(tm, "Subject"))
                if not kind:                 # a reply whose subject the sender's server rewrote (new thread)
                    for tm in th.get("messages", []):
                        sender = parseaddr(header(tm, "From"))[1].lower()
                        if sender != me and not kind:
                            k = campaign_kind_in(header(tm, "Subject"))
                            if k and we_emailed(token, sender):
                                kind = k
                seen_threads[tid] = kind
            kind = seen_threads[tid]
            if not kind:
                continue
            msg = gmail(token, f"messages/{m['id']}", format="full")
            from_name, from_email = parseaddr(header(msg, "From"))
            if from_email.lower() == me:
                continue
            text = new_text(plain_text(msg.get("payload", {})))
            try:
                when = parsedate_to_datetime(header(msg, "Date")).astimezone(TEXAS)
            except (TypeError, ValueError):
                when = dt.datetime.fromtimestamp(int(msg.get("internalDate", "0")) / 1000, TEXAS)
            found.append({
                "Received (Texas time)": when.strftime("%Y-%m-%d %H:%M"),
                "Mailbox": os.environ.get(f"GMAIL_{name.upper()}_ADDRESS", me),
                "From name": from_name, "From email": from_email, "Landlord or partner": kind,
                "Subject": header(msg, "Subject"),
                "Reply": text + (" [found in spam]" if "SPAM" in msg.get("labelIds", []) else ""),
                "Type": sort_reply(msg, from_email, text), "Who follows up": "", "Next step": "", "Status": "New",
                "Gmail message id": m["id"],
            })
        page = res.get("nextPageToken")
        if not page:
            break
    return found


def as_text(v):
    """Cells come from outside senders: never let Excel read one as a formula."""
    v = "" if v is None else str(v)
    return "'" + v if v[:1] in ("=", "+", "-", "@", "\t", "\r") else v


def as_row(r):
    return [as_text(r[c]) for c in COLUMNS]


# ---------- Excel on OneDrive (Microsoft Graph) ----------
def graph_token():
    r = http("POST", f"https://login.microsoftonline.com/{os.environ['MS_TENANT_ID']}/oauth2/v2.0/token", {
        "client_id": os.environ["MS_CLIENT_ID"], "client_secret": os.environ["MS_CLIENT_SECRET"],
        "scope": "https://graph.microsoft.com/.default", "grant_type": "client_credentials"}, form=True)
    return r["access_token"]


_BASE = {}


def excel_base(token):
    if "url" not in _BASE:
        g = "https://graph.microsoft.com/v1.0"
        if os.environ.get("EXCEL_SITE"):
            site = http("GET", f"{g}/sites/{os.environ['EXCEL_SITE']}?$select=id",
                        headers={"Authorization": f"Bearer {token}"})["id"]
            drive = f"{g}/sites/{site}/drive"
        else:
            drive = f"{g}/users/{urllib.parse.quote(os.environ['EXCEL_OWNER'])}/drive"
        path = urllib.parse.quote(os.environ["EXCEL_PATH"].strip("/"))
        table = urllib.parse.quote(os.environ.get("EXCEL_TABLE", "Replies"))
        _BASE["url"] = f"{drive}/root:/{path}:/workbook/tables/{table}"
    return _BASE["url"]


def excel_logged_ids(token):
    col = urllib.parse.quote("Gmail message id")
    r = http("GET", f"{excel_base(token)}/columns/{col}?$select=values",
             headers={"Authorization": f"Bearer {token}"})
    return {str(v[0]) for v in r.get("values", [])[1:] if v and v[0]}


def excel_add(token, rows):
    auth = {"Authorization": f"Bearer {token}"}
    values = [as_row(r) for r in rows]
    # a new table starts with one empty line: fill that line first instead of leaving it blank above the replies
    existing = http("GET", f"{excel_base(token)}/rows?$top=2", headers=auth).get("value", [])
    if len(existing) == 1 and not any(str(v).strip() for v in existing[0]["values"][0]):
        http("PATCH", f"{excel_base(token)}/rows/itemAt(index=0)", {"values": [values[0]]}, headers=auth)
        values = values[1:]
    if values:
        http("POST", f"{excel_base(token)}/rows/add", {"values": values}, headers=auth)


# ---------- Teams ----------
def plain_line(label, value, subtle=False):
    """Outside text (sender, reply) goes in TextRuns, which Teams shows literally: no markdown, no disguised links."""
    value = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", str(value or ""))
    inlines = ([{"type": "TextRun", "text": label, "weight": "Bolder"}] if label else []) + \
              [{"type": "TextRun", "text": value, "isSubtle": subtle}]
    return {"type": "RichTextBlock", "inlines": inlines}


def teams_notify(rows):
    url = os.environ.get("TEAMS_WEBHOOK_URL", "")
    if not url or not rows:
        return
    sent = 0
    for r in rows:
        card = {"type": "AdaptiveCard", "version": "1.4", "$schema": "http://adaptivecards.io/schemas/adaptive-card.json",
                "body": [
                    {"type": "TextBlock", "size": "Medium", "weight": "Bolder", "wrap": True,
                     "text": "New reply from a landlord" if r["Landlord or partner"] == "Landlord"
                     else "New reply from a referral partner"},
                    plain_line("From: ", f"{r['From name']} <{r['From email']}>"),
                    plain_line("To mailbox: ", r["Mailbox"]),
                    plain_line("Received: ", r["Received (Texas time)"] + " Texas time"),
                    plain_line("", r["Reply"][:500] or "(no text)"),
                    {"type": "TextBlock", "wrap": True, "isSubtle": True, "size": "Small",
                     "text": "Logged in AICD_Email_Campaign_Replies.xlsx (Marketing folder). Answer from the mailbox it "
                             "came to."}]}
        msg = {"type": "message", "attachments": [{"contentType": "application/vnd.microsoft.card.adaptive",
                                                   "content": card}]}
        try:
            http("POST", url, msg)
            sent += 1
        except Exception as e:                 # Teams failing must not undo the Excel lines
            print(f"teams: a message could not be posted ({e})")
    print(f"teams: {sent} message(s) posted")


# ---------- local test output ----------
def csv_logged_ids(path):
    if not os.path.exists(path):
        return set()
    with open(path, encoding="utf-8-sig", newline="") as f:
        return {r["Gmail message id"] for r in csv.DictReader(f)}


def csv_add(path, rows):
    new = not os.path.exists(path)
    with open(path, "a", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        if new:
            w.writerow(COLUMNS)
        w.writerows(as_row(r) for r in rows)


def main():
    lookback = int(os.environ.get("LOOKBACK_DAYS", "3"))
    output = os.environ.get("OUTPUT", "excel")
    names = [n.strip() for n in os.environ.get("MAILBOXES", "").split(",") if n.strip()]
    if not names:
        sys.exit("MAILBOXES is not set")
    need = [f"GMAIL_{n.upper()}_{k}" for n in names for k in ("CLIENT_ID", "CLIENT_SECRET", "REFRESH_TOKEN")]
    if not output.startswith("csv:"):
        need += ["MS_TENANT_ID", "MS_CLIENT_ID", "MS_CLIENT_SECRET", "EXCEL_PATH"]
        if not (os.environ.get("EXCEL_SITE") or os.environ.get("EXCEL_OWNER")):
            need.append("EXCEL_SITE")
    missing = [k for k in need if not os.environ.get(k)]
    if missing:
        print(f"Not set up yet, nothing checked. Missing: {', '.join(missing)}")
        return
    rows, failed = [], 0
    for n in names:
        try:
            got = replies_in(n, lookback)
            print(f"mailbox {n}: {len(got)} campaign replies in the last {lookback} days")
            rows += got
        except Exception as e:                      # one mailbox failing must not stop the others
            failed += 1
            print(f"mailbox {n}: could not be read ({e})")
    skipped = {}
    for r in rows:
        if r["Type"] != REAL:
            skipped[r["Type"]] = skipped.get(r["Type"], 0) + 1
    rows = [r for r in rows if r["Type"] == REAL]
    if skipped:
        print(f"left out (not real replies): {skipped}")
    if output.startswith("csv:"):
        path = output[4:]
        logged = csv_logged_ids(path)
        new = [r for r in rows if r["Gmail message id"] not in logged]
        if new:
            csv_add(path, sorted(new, key=lambda r: r["Received (Texas time)"]))
    else:
        token = graph_token()
        logged = excel_logged_ids(token)
        new = [r for r in rows if r["Gmail message id"] not in logged]
        if new:
            excel_add(token, sorted(new, key=lambda r: r["Received (Texas time)"]))
    print(f"new lines added: {len(new)}")
    teams_notify(new)
    if failed == len(names):
        sys.exit("no mailbox could be read")


if __name__ == "__main__":
    main()
