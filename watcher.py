"""Email campaign reply watcher.

Two ways it runs (company rule, 17 Dec 2026: no automation or cloud connection to the shared OneDrive/SharePoint):
  - GitHub Actions, every 30 minutes (OUTPUT=teams): posts each new real reply to the Teams group chat. Remembers which
    replies it already posted in a small file of scrambled (hashed) message ids, kept in the GitHub Actions cache.
  - The marketing PC, every 30 minutes while it is on (OUTPUT=xlsx:<path>): adds each new real reply as a line in the
    replies Excel on that PC. Someone copies that Excel to the shared drive by hand.

Every run:
  1. signs in to each campaign Gmail mailbox (read-only),
  2. finds replies to our campaign emails only (same thread as an email we sent with a campaign subject, or a reply
     whose subject the sender's mail server tagged, from someone we emailed), so warm-up mail and the rest are ignored,
  3. keeps only real replies: "stop", "no", not interested, wrong person, out of office and bounces are left out,
  4. Teams (GitHub) or Excel (PC) for the new ones, skipping ones already done.

Standard library only (the PC's Excel mode also needs openpyxl). Prints counts only, never names, addresses or reply
text (the run history of a public repository can be read by anyone). Keys come from environment variables (GitHub
secrets, or the PC's .env), never from this file. Until every key is in place, a run reports what is missing and ends.

Environment:
  MAILBOXES                      e.g. "sales,asad" (names used below)
  GMAIL_<NAME>_ADDRESS           the mailbox address (shown in the Excel's Mailbox column)
  GMAIL_<NAME>_CLIENT_ID / GMAIL_<NAME>_CLIENT_SECRET / GMAIL_<NAME>_REFRESH_TOKEN
  LOOKBACK_DAYS                  how far back to look each run (default 3; replies already done are skipped)
  OUTPUT                         "teams" (GitHub), "xlsx:<path>" (the PC's Excel) or "csv:<path>" (a local test)
  TEAMS_WEBHOOK_URL              teams mode: Teams Workflows webhook ("Send webhook alerts to a chat")
  SEEN_FILE                      teams mode: file of hashed ids already posted (default state/seen.txt)
"""
import base64
import csv
import datetime as dt
import hashlib
import json
import os
import re
import sys
import time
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
    """Gmail answers 403 or 429 when a mailbox is read too fast (e.g. the PC and GitHub at the same moment, seen
    18 Dec 2026): wait and try again a few times before giving up on that mailbox."""
    q = ("?" + urllib.parse.urlencode(params, doseq=True)) if params else ""
    for wait in (2, 5, 10, 20, 0):
        try:
            return http("GET", f"https://gmail.googleapis.com/gmail/v1/users/me/{path}{q}",
                        headers={"Authorization": f"Bearer {token}"})
        except RuntimeError as e:
            if not wait or not re.search(r"HTTP (403|429)", str(e)):
                raise
            time.sleep(wait)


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


# ---------- what the GitHub run already posted (hashed ids only: nothing readable about the sender) ----------
def hashed(msg_id):
    return hashlib.sha256(f"aicd-replies:{msg_id}".encode()).hexdigest()[:32]


def seen_load(path):
    if not os.path.exists(path):
        return set()
    with open(path, encoding="utf-8") as f:
        return {ln.strip() for ln in f if ln.strip()}


def seen_save(path, ids):
    os.makedirs(os.path.dirname(path) or ".", exist_ok=True)
    with open(path, "w", encoding="utf-8") as f:
        f.write("\n".join(sorted(ids)) + "\n")


# ---------- the replies Excel on the marketing PC (openpyxl) ----------
def xlsx_logged_ids(path):
    from openpyxl import load_workbook
    ws = load_workbook(path, read_only=True)["Replies"]
    col = COLUMNS.index("Gmail message id")
    return {str(r[col]) for r in ws.iter_rows(min_row=2, values_only=True) if r and r[col]}


def xlsx_add(path, rows):
    """Adds lines to the "Replies" table (fills its empty first line first) and stretches the table over them."""
    from openpyxl import load_workbook
    from openpyxl.styles import Alignment
    wb = load_workbook(path)
    ws = wb["Replies"]
    table = ws.tables["Replies"]
    first, last = table.ref.split(":")
    last_col = re.match(r"[A-Z]+", last).group(0)
    end = int(re.search(r"\d+", last).group(0))
    nxt = 2 if end == 2 and not any(ws.cell(row=2, column=c).value for c in range(1, len(COLUMNS) + 1)) else end + 1
    wrap = COLUMNS.index("Reply") + 1
    for r in rows:
        for c, v in enumerate(as_row(r), 1):
            ws.cell(row=nxt, column=c, value=v)
        ws.cell(row=nxt, column=wrap).alignment = Alignment(wrap_text=True, vertical="top")
        nxt += 1
    table.ref = f"{first}:{last_col}{max(nxt - 1, 2)}"
    wb.save(path)


# ---------- Teams ----------
def plain_line(label, value, subtle=False):
    """Outside text (sender, reply) goes in TextRuns, which Teams shows literally: no markdown, no disguised links."""
    value = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", str(value or ""))
    inlines = ([{"type": "TextRun", "text": label, "weight": "Bolder"}] if label else []) + \
              [{"type": "TextRun", "text": value, "isSubtle": subtle}]
    return {"type": "RichTextBlock", "inlines": inlines}


def teams_notify(rows):
    """Posts one card per reply; returns the replies that were posted (a failed one is tried again next run)."""
    url = os.environ.get("TEAMS_WEBHOOK_URL", "")
    if not url or not rows:
        return []
    sent = []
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
                     "text": "Answer from the mailbox it came to. It also goes into the replies Excel on the "
                             "marketing PC at its next check."}]}
        msg = {"type": "message", "attachments": [{"contentType": "application/vnd.microsoft.card.adaptive",
                                                   "content": card}]}
        try:
            http("POST", url, msg)
            sent.append(r)
        except Exception as e:
            print(f"teams: a message could not be posted ({e})")
    print(f"teams: {len(sent)} message(s) posted")
    return sent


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


def run_summary(read_ok, lookback, total, skipped, new, posted):
    """A small table on the GitHub run page (counts only), so the run history reads like a dashboard."""
    path = os.environ.get("GITHUB_STEP_SUMMARY")
    if not path:
        return
    now = dt.datetime.now(TEXAS).strftime("%a %d %b %Y, %H:%M")
    boxes = ", ".join(f"{n}: {'read' if ok else 'COULD NOT BE READ'}" for n, ok in read_ok.items())
    left = ", ".join(f"{v} {k.lower()}" for k, v in skipped.items()) or "none"
    lines = [f"## Reply check, {now} Texas time", "", "| Step | Result |", "|---|---|",
             f"| Campaign mailboxes checked (read-only) | {boxes} |",
             f"| Replies to our campaign emails, last {lookback} days | {total} |",
             f"| Left out (not real replies) | {left} |",
             f"| New real replies | {new} |",
             f"| Alerts posted to the Teams chat | {posted} |", "",
             "Warm-up emails and other mail are ignored. Names, addresses and reply text are never shown here."]
    with open(path, "a", encoding="utf-8") as f:
        f.write("\n".join(lines) + "\n")


def main():
    lookback = int(os.environ.get("LOOKBACK_DAYS", "3"))
    output = os.environ.get("OUTPUT", "teams")
    if not (output == "teams" or output.startswith(("xlsx:", "csv:"))):
        sys.exit('OUTPUT must be "teams", "xlsx:<path>" or "csv:<path>"')
    names = [n.strip() for n in os.environ.get("MAILBOXES", "").split(",") if n.strip()]
    if not names:
        sys.exit("MAILBOXES is not set")
    need = [f"GMAIL_{n.upper()}_{k}" for n in names for k in ("CLIENT_ID", "CLIENT_SECRET", "REFRESH_TOKEN")]
    if output == "teams":
        need.append("TEAMS_WEBHOOK_URL")
    missing = [k for k in need if not os.environ.get(k)]
    if missing:
        print(f"Not set up yet, nothing checked. Missing: {', '.join(missing)}")
        return
    rows, failed, read_ok = [], 0, {}
    for n in names:
        try:
            got = replies_in(n, lookback)
            print(f"mailbox {n}: {len(got)} campaign replies in the last {lookback} days")
            rows += got
            read_ok[n] = True
        except Exception as e:                      # one mailbox failing must not stop the others
            failed += 1
            read_ok[n] = False
            print(f"mailbox {n}: could not be read ({e})")
    total = len(rows)
    skipped = {}
    for r in rows:
        if r["Type"] != REAL:
            skipped[r["Type"]] = skipped.get(r["Type"], 0) + 1
    rows = [r for r in rows if r["Type"] == REAL]
    if skipped:
        print(f"left out (not real replies): {skipped}")
    rows.sort(key=lambda r: r["Received (Texas time)"])
    if output == "teams":                           # GitHub: Teams alerts only
        path = os.environ.get("SEEN_FILE", "state/seen.txt")
        seen = seen_load(path)
        new = [r for r in rows if hashed(r["Gmail message id"]) not in seen]
        posted = teams_notify(new)
        seen |= {hashed(r["Gmail message id"]) for r in posted}
        seen_save(path, seen)
        print(f"new replies: {len(new)}, posted to Teams: {len(posted)}")
        run_summary(read_ok, lookback, total, skipped, len(new), len(posted))
    elif output.startswith("xlsx:"):                # the marketing PC: the replies Excel only
        path = output[5:]
        new = [r for r in rows if r["Gmail message id"] not in xlsx_logged_ids(path)]
        if new:
            try:
                xlsx_add(path, new)
            except PermissionError:
                sys.exit("the replies Excel is open in Excel: its new lines are added at the next check")
        print(f"new lines added to the Excel: {len(new)}")
    else:                                           # local test
        path = output[4:]
        new = [r for r in rows if r["Gmail message id"] not in csv_logged_ids(path)]
        if new:
            csv_add(path, new)
        print(f"new lines added: {len(new)}")
    if failed == len(names):
        sys.exit("no mailbox could be read")


if __name__ == "__main__":
    main()
