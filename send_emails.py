#!/usr/bin/env python3
"""
Sales Coach Auto-Mailer (Excel version)

Reads agents.xlsx (sheet "Agents"): weekly/monthly target + achieved sales per agent.
Calculates the percentages, decides a status from the WEEKLY result, and emails each agent
a personal message built from their exact numbers, ending with a motivational closing line.
Also sends YOU (the coach) a one-page summary of who needs attention.

Set two environment variables (never write the password in this file):
    GMAIL_ADDRESS       = telesalesahmed2811@gmail.com
    GMAIL_APP_PASSWORD  = your 16-character Google App Password

Usage:
    python send_emails.py --dry-run                 # preview only, nothing sent (also saves HTML to ./preview)
    python send_emails.py --test-to me@x.com        # send ONE agent's email to yourself (no summary)
    python send_emails.py                           # send to all active agents + coach summary
    python send_emails.py --no-summary              # same, without the coach summary
"""
import argparse
import datetime as dt
import json
import os
import smtplib
import ssl
import sys
import time
from email.message import EmailMessage
from email.utils import formataddr
from html import escape
from pathlib import Path

from openpyxl import load_workbook

BASE = Path(__file__).parent
AGENTS_FILE = BASE / "agents.xlsx"
TIPS_FILE = BASE / "tips.json"
PREVIEW_DIR = BASE / "preview"

SENDER_NAME = os.environ.get("SENDER_NAME", "Ahmed | Sales Coach")
GMAIL_ADDRESS = os.environ.get("GMAIL_ADDRESS", "telesalesahmed2811@gmail.com")
GMAIL_APP_PASSWORD = "".join(os.environ.get("GMAIL_APP_PASSWORD", "").split())  # remove spaces
DELAY_SECONDS = 3  # pause between emails so Gmail doesn't flag the account


# ------------------------------------------------------------------ reading the sheet
def num(v):
    """Turn a cell value into a number (blank / text -> 0)."""
    if v is None or v == "":
        return 0.0
    try:
        return float(str(v).replace(",", ".").strip())
    except ValueError:
        return 0.0


def fmt(n):
    """3.0 -> '3', 2.5 -> '2.5'"""
    return str(int(n)) if float(n).is_integer() else f"{n:g}"


def pct(achieved, target):
    """Whole-number percentage, e.g. 1 of 3 -> 33. Never divides by zero."""
    if target <= 0:
        return 0
    return int(achieved / target * 100 + 0.5)


def load_agents():
    if not AGENTS_FILE.exists():
        sys.exit(f"Cannot find {AGENTS_FILE.name}. Put it in the same folder as this script.")
    wb = load_workbook(AGENTS_FILE, data_only=True)
    ws = wb["Agents"] if "Agents" in wb.sheetnames else wb.worksheets[0]
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        sys.exit("agents.xlsx is empty.")
    head = [str(h or "").strip().lower().replace(" ", "_").replace("%", "pct") for h in rows[0]]
    need = ["name", "email", "weekly_target", "weekly_achieved"]
    missing = [c for c in need if c not in head]
    if missing:
        sys.exit(f"agents.xlsx is missing column(s): {', '.join(missing)}. Keep the titles in row 1.")
    agents = []
    for r in rows[1:]:
        d = {head[i]: r[i] for i in range(len(head)) if head[i]}
        name = str(d.get("name") or "").strip()
        email = str(d.get("email") or "").strip()
        if not name and not email:
            continue
        if str(d.get("active") or "yes").strip().lower() in ("no", "n", "false", "0"):
            continue
        if not email:
            print(f"WARNING: no email for {name} - skipped")
            continue
        wt, wa = num(d.get("weekly_target")), num(d.get("weekly_achieved"))
        mt, ma = num(d.get("monthly_target")), num(d.get("monthly_achieved"))
        if wt <= 0:
            print(f"WARNING: {name} has no weekly target - skipped")
            continue
        agents.append(dict(
            name=name, first=name.split()[0], email=email,
            unit=str(d.get("unit") or "sales").strip(),
            wt=wt, wa=wa, wp=pct(wa, wt),
            mt=mt, ma=ma, mp=pct(ma, mt),
        ))
    return agents


def load_tips():
    with open(TIPS_FILE, encoding="utf-8") as f:
        return json.load(f)["tips"]


# ------------------------------------------------------------------ decision + wording
def decide(a):
    """Decision based on the weekly percentage. Returns (key, label, colour, closing line)."""
    p, first = a["wp"], a["first"]
    left = max(a["wt"] - a["wa"], 0)
    u = a["unit"]
    if p >= 100:
        return ("achieved", "Target achieved 🏆", "#16a34a",
                f"You achieved {p}% of this week's target. Outstanding work, {first}! "
                f"Let's keep the momentum and go even higher next week.")
    if p >= 80:
        return ("almost", "Almost there 🔥", "#0d9488",
                f"You achieved {p}% of the target, just {fmt(left)} {u} left to reach 100% of this week. "
                f"You can do that, {first}!")
    if p >= 50:
        return ("on_track", "On track 💪", "#1f6feb",
                f"You achieved {p}% of the target, let's push to get the 100% of this week. "
                f"You can do that, {first}!")
    if p > 0:
        return ("needs_push", "Needs a push ⚡", "#d97706",
                f"You achieved {p}% of the target, let's push to get the 100% of this week. "
                f"You can do that, {first}!")
    return ("fresh", "Fresh start 🚀", "#dc2626",
            f"You are at 0% of this week's target so far, but the week is not over. "
            f"Let's get your first one today and build from there. You can do that, {first}!")


def action_line(a, key):
    left, u = fmt(max(a["wt"] - a["wa"], 0)), a["unit"]
    return {
        "achieved": "You've hit your weekly target. That's the standard. Keep your quality high and share one winning habit with a teammate.",
        "almost": f"You are only {left} {u} away. One focused push on your warmest leads gets you there.",
        "on_track": f"You are past halfway. Keep your calls steady and close the {left} {u} still open.",
        "needs_push": f"You still need {left} {u} this week. Start with your warmest leads and ask for the sale on every call.",
        "fresh": "Your scoreboard is still empty this week, so let's change that today. I'm here to support you, so message me if you need help with a lead.",
    }[key]


# ------------------------------------------------------------------ building the email
def bar(percent, colour):
    w = max(0, min(percent, 100))
    if w <= 0:
        cells = '<td style="background:#e5e7eb;height:12px;border-radius:6px;"></td>'
    elif w >= 100:
        cells = f'<td style="background:{colour};height:12px;border-radius:6px;"></td>'
    else:
        cells = (f'<td width="{w}%" style="background:{colour};height:12px;border-radius:6px 0 0 6px;"></td>'
                 f'<td style="background:#e5e7eb;height:12px;border-radius:0 6px 6px 0;"></td>')
    return f'<table width="100%" cellpadding="0" cellspacing="0" style="border-collapse:collapse;"><tr>{cells}</tr></table>'


def build_message(a, idx, tips, today):
    key, label, colour, closing = decide(a)
    tip = tips[(today.toordinal() + idx) % len(tips)]
    u = a["unit"]
    first = a["first"]
    action = action_line(a, key)

    wk_line = (f"This week's target: {fmt(a['wt'])} {u}\n"
               f"You achieved: {fmt(a['wa'])} {u} ({a['wp']}%)")
    mo_line = ""
    if a["mt"] > 0:
        mo_line = f"This month: {fmt(a['ma'])} of {fmt(a['mt'])} {u} ({a['mp']}%)"

    subject = f"📊 {first}, you're at {a['wp']}% of your weekly target"
    if key == "achieved":
        subject = f"🏆 {first}, weekly target achieved!"

    text = (f"Hi {first},\n\n{wk_line}\n"
            + (f"{mo_line}\n" if mo_line else "")
            + f"\nStatus: {label}\n{action}\n\nTip of the day:\n{tip}\n\n{closing}\n\n{SENDER_NAME}\n")

    month_html = ""
    if mo_line:
        month_html = f"""
    <p style="margin:18px 0 6px;font-size:14px;color:#444;"><b>This month:</b> {fmt(a['ma'])} of {fmt(a['mt'])} {escape(u)} &nbsp;·&nbsp; <b>{a['mp']}%</b></p>
    {bar(a['mp'], '#6b7280')}"""

    html = f"""\
<html><body style="margin:0;padding:0;background:#f4f6f8;font-family:Arial,Helvetica,sans-serif;color:#222;">
<table width="100%" cellpadding="0" cellspacing="0"><tr><td align="center" style="padding:20px;">
<table width="560" cellpadding="0" cellspacing="0" style="background:#fff;border-radius:10px;overflow:hidden;">
  <tr><td style="background:{colour};color:#fff;padding:18px 24px;">
     <div style="font-size:20px;">Hi {escape(first)} 👋</div>
     <div style="font-size:14px;margin-top:4px;opacity:.95;">Your weekly status: <b>{escape(label)}</b></div>
  </td></tr>
  <tr><td style="padding:22px 24px;font-size:16px;line-height:1.6;">
    <p style="margin:0 0 6px;font-size:14px;color:#444;"><b>This week:</b> {fmt(a['wa'])} of {fmt(a['wt'])} {escape(u)} &nbsp;·&nbsp; <b style="color:{colour};font-size:18px;">{a['wp']}%</b></p>
    {bar(a['wp'], colour)}{month_html}
    <p style="margin:22px 0 0;">{escape(action)}</p>
    <h3 style="margin:22px 0 6px;">💡 Tip of the day</h3>
    <p style="margin:0;">{escape(tip)}</p>
    <div style="margin:26px 0 0;padding:14px 16px;background:#f3f6ff;border-left:4px solid {colour};border-radius:4px;">
      <i><b>{escape(closing)}</b></i>
    </div>
    <p style="margin:22px 0 0;color:#555;">{escape(SENDER_NAME)}</p>
  </td></tr>
</table></td></tr></table></body></html>"""

    msg = EmailMessage()
    msg["Subject"] = subject
    msg["From"] = formataddr((SENDER_NAME, GMAIL_ADDRESS))
    msg["To"] = a["email"]
    msg.set_content(text)
    msg.add_alternative(html, subtype="html")
    return msg, key, label


def build_summary(agents, keys, today):
    order = {"fresh": 0, "needs_push": 1, "on_track": 2, "almost": 3, "achieved": 4}
    rows = sorted(zip(agents, keys), key=lambda t: (order[t[1][0]], t[0]["wp"]))
    attn = [a for a, k in rows if k[0] in ("fresh", "needs_push")]
    lines = [f"Weekly coaching summary - {today.strftime('%A %d %b %Y')}", "",
             f"Agents below 50% of weekly target (need attention): {len(attn)}", ""]
    for a, k in rows:
        lines.append(f"{a['first']:<12} {a['wp']:>3}%  ({fmt(a['wa'])}/{fmt(a['wt'])})   month {a['mp']:>3}%   {k[1]}")
    body = "\n".join(lines) + "\n"
    msg = EmailMessage()
    msg["Subject"] = f"📋 Weekly summary: {len(attn)} agent(s) need attention"
    msg["From"] = formataddr((SENDER_NAME, GMAIL_ADDRESS))
    msg["To"] = GMAIL_ADDRESS
    msg.set_content(body)
    return msg


# ------------------------------------------------------------------ sending
def connect():
    """Log in to Gmail. Tries port 465 (SSL) then 587 (STARTTLS); retries once each."""
    ctx = ssl.create_default_context()
    last_err = None
    for attempt in range(2):
        for port in (465, 587):
            try:
                if port == 465:
                    srv = smtplib.SMTP_SSL("smtp.gmail.com", 465, context=ctx, timeout=30)
                else:
                    srv = smtplib.SMTP("smtp.gmail.com", 587, timeout=30)
                    srv.ehlo()
                    srv.starttls(context=ctx)
                    srv.ehlo()
                srv.login(GMAIL_ADDRESS, GMAIL_APP_PASSWORD)
                print(f"Connected to Gmail on port {port}")
                return srv
            except smtplib.SMTPAuthenticationError as e:
                sys.exit(
                    "Gmail rejected the login (wrong App Password?).\n"
                    "- Make sure 2-Step Verification is ON for the account.\n"
                    "- Create a NEW App Password at myaccount.google.com/apppasswords and use that.\n"
                    "- Use the App Password, not your normal Gmail password.\n"
                    f"Details: {e}"
                )
            except (smtplib.SMTPException, OSError) as e:
                last_err = e
                print(f"Port {port} failed ({type(e).__name__}: {e}); trying next option...")
        time.sleep(3)
    sys.exit(
        "Could not connect to Gmail on ports 465 or 587.\n"
        "Likely a network block: turn off any VPN/proxy, try another network (e.g. phone hotspot),\n"
        "or check that your firewall allows outgoing connections to smtp.gmail.com.\n"
        f"Last error: {last_err}"
    )


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--dry-run", action="store_true", help="print emails instead of sending")
    ap.add_argument("--test-to", help="send only the first agent's email, to this address")
    ap.add_argument("--no-summary", action="store_true", help="don't send the coach summary")
    args = ap.parse_args()

    today = dt.date.today()
    agents = load_agents()
    tips = load_tips()
    if not agents:
        sys.exit("No active agents found in agents.xlsx")

    if args.test_to:
        agents = [dict(agents[0], email=args.test_to)]

    if not args.dry_run and not GMAIL_APP_PASSWORD:
        sys.exit("Set GMAIL_APP_PASSWORD (your Google App Password) first. See README.md.")

    server = None
    if not args.dry_run:
        server = connect()
    else:
        PREVIEW_DIR.mkdir(exist_ok=True)

    sent = failed = 0
    keys = []
    try:
        for i, a in enumerate(agents):
            msg, key, label = build_message(a, i, tips, today)
            keys.append((key, label))
            if args.dry_run:
                print(f"--- To: {msg['To']} | {a['wp']}% weekly | {label}")
                print(f"Subject: {msg['Subject']}")
                print(msg.get_body(("plain",)).get_content())
                html = msg.get_body(("html",)).get_content()
                (PREVIEW_DIR / f"{a['first']}_{i+1}.html").write_text(html, encoding="utf-8")
                continue
            try:
                server.send_message(msg)
                sent += 1
                print(f"Sent -> {a['email']} ({a['wp']}% weekly)")
            except Exception as e:  # keep going if one address fails
                failed += 1
                print(f"FAILED -> {a['email']}: {e}")
            time.sleep(DELAY_SECONDS)

        if not args.test_to and not args.no_summary:
            summary = build_summary(agents, keys, today)
            if args.dry_run:
                print("--- Coach summary ---")
                print(summary.get_content())
            else:
                try:
                    server.send_message(summary)
                    print("Sent coach summary")
                except Exception as e:
                    print(f"FAILED coach summary: {e}")
    finally:
        if server:
            server.quit()

    if not args.dry_run:
        print(f"Done. Sent: {sent}, Failed: {failed}")
        if failed:
            sys.exit(1)


if __name__ == "__main__":
    main()
