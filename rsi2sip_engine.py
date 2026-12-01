#!/usr/bin/env python3
# =============================================================================
# RSI(2) MONTHLY ETF SIP — heads-up the day before, approval button, Telegram
# Works with the Tradetron strategy "RSI2 Monthly ETF SIP" (16 NSE ETFs, CNC, never sells).
#
# Tradetron buys an ETF only on the LAST NSE trading day of the month, 15:01-15:15 IST, when
#   (a) last completed month's RSI(2) < 10, (b) this month's RSI(2) > 10, AND
#   (c) you approved that ETF for this month (this script sends ok_<ETF> = YYYYMM to Tradetron).
#
#   python rsi2sip_engine.py daily              (timer: 10:00, 12:00, 14:00 and 16:15 IST on weekdays)
#       16:15 on the day BEFORE the last trading day -> Telegram heads-up (ETFs, amount, priority).
#       On the last trading day before 15:05       -> sends your approvals to Tradetron.
#   python rsi2sip_engine.py approve all         ("Approve" button) approve every ETF in the heads-up
#   python rsi2sip_engine.py approve NIFTYBEES,GOLDBEES   approve only these
#   python rsi2sip_engine.py approve none        withdraw approval for this month
#   python rsi2sip_engine.py status              ("Status" button) where every ETF stands now
#   python rsi2sip_engine.py test                ("Status" button, choice "test") one sample message
#
# Secrets (GitHub > Settings > Secrets and variables > Actions):
#   TRADETRON_TOKEN_RSI2SIP, TELEGRAM_BOT_TOKEN, TELEGRAM_CHAT_ID
# GitHub keeps a small record in rsi2sip/state.json; the workflows save it back.
# This file is separate from the other engines and changes none of their files.
# Never type a token in this file.
# Team Infinity is an algorithm / technology provider only and is not SEBI-registered. Not investment advice.
# =============================================================================
import os, sys, json, time, urllib.request, urllib.error
from datetime import datetime, date, timedelta
from zoneinfo import ZoneInfo
from pathlib import Path

if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8", errors="replace")

NAME = "RSI2 Monthly ETF SIP"
STATE_FILE = Path(os.getenv("RSI2SIP_STATE", Path(__file__).parent / "rsi2sip" / "state.json"))
TOKEN_ENV = "TRADETRON_TOKEN_RSI2SIP"
TT_WEBHOOK_URL = "https://api.tradetron.tech/api?"
DRY = os.getenv("RSI2SIP_DRY") == "1"
IST = ZoneInfo("Asia/Kolkata")

ETFS = ["NIFTYBEES", "BANKBEES", "JUNIORBEES", "MID150BEES", "MOM100", "ALPHA", "AUTOBEES", "CONSUMBEES",
        "CPSEETF", "DIVOPPBEES", "FMCGIETF", "GOLDBEES", "HDFCSML250", "ITBEES", "MOREALTY", "PSUBNKBEES"]
FIRST = "NIFTYBEES"                  # spec 4.6: NIFTYBEES first, then lowest last-month RSI(2)
THRESH = 10.0
BASE_YEAR, BASE_AMT = 2026, 100000   # Rs 1,00,000 per ETF in 2026, +10% a year, rounded to Rs 1,000
PUSH_WINDOW = (920, 1455)            # approvals are sent to Tradetron only inside this IST window
SPLITS = {}                          # ETF -> True if a unit split happened this month or last month

# NSE trading holidays (weekdays only). Source: Tradetron market calendar / NSE circular.
# ADD THE 2027 LIST when NSE publishes it (usually mid-December). The script warns on Telegram when it is missing.
NSE_HOLIDAYS = {
    "2026-12-25",
}
HOLIDAYS_KNOWN_UNTIL = date(2026, 12, 31)


# ----------------------------------------------------------------------------- amounts and dates
def amount_for_year(year):
    """Rs per ETF: 2026 = 1,00,000; each later year = previous year x 1.10, rounded to the nearest Rs 1,000."""
    amt = BASE_AMT
    for _ in range(BASE_YEAR + 1, year + 1):
        amt = int(amt * 1.1 / 1000.0 + 0.5) * 1000
    return amt


def now_ist():
    if os.getenv("RSI2SIP_NOW"):                      # testing only: "2026-12-30 16:15"
        return datetime.strptime(os.getenv("RSI2SIP_NOW"), "%Y-%m-%d %H:%M").replace(tzinfo=IST)
    return datetime.now(IST)


def is_trading_day(d):
    return d.weekday() <= 4 and d.isoformat() not in NSE_HOLIDAYS


def trading_days_of_month(d):
    first = d.replace(day=1)
    nxt = (first + timedelta(days=32)).replace(day=1)
    out, x = [], first
    while x < nxt:
        if is_trading_day(x):
            out.append(x)
        x += timedelta(days=1)
    return out


def last_trading_day(d):
    return trading_days_of_month(d)[-1]


def ym(d):
    return d.year * 100 + d.month


def nice(d):
    return f"{d:%a %d %b %Y}"


def rupees(x):
    s = f"{int(round(x)):d}"
    if len(s) <= 3:
        return "Rs " + s
    head, tail = s[:-3], s[-3:]
    parts = []
    while len(head) > 2:
        parts.insert(0, head[-2:])
        head = head[:-2]
    if head:
        parts.insert(0, head)
    return "Rs " + ",".join(parts) + "," + tail


# ----------------------------------------------------------------------------- record, Telegram, Tradetron
def load_state():
    if STATE_FILE.exists():
        return json.loads(STATE_FILE.read_text())
    return {}


def save_state(st):
    STATE_FILE.parent.mkdir(parents=True, exist_ok=True)
    STATE_FILE.write_text(json.dumps(st, indent=2, sort_keys=True))


def telegram(text):
    """Send to every chat in TELEGRAM_CHAT_ID (comma-separated). True if all got it."""
    tok, chats = os.getenv("TELEGRAM_BOT_TOKEN", "").strip(), os.getenv("TELEGRAM_CHAT_ID", "").strip()
    print("\n----- Telegram -----\n" + text + "\n--------------------")
    if DRY:
        return True
    ids = [c.strip() for c in chats.split(",") if c.strip()]
    if not tok or not ids:
        print("Telegram secrets missing — message not sent")
        return False
    ok = True
    for chat in ids:
        sent = _telegram_one(tok, chat, text)
        print(f"chat ending ...{chat[-4:]}: {'sent' if sent else 'NOT sent'}")
        ok = ok and sent
    return ok


def _telegram_one(tok, chat, text):
    data = json.dumps({"chat_id": chat, "text": text}).encode()
    for attempt in range(3):
        try:
            req = urllib.request.Request(f"https://api.telegram.org/bot{tok}/sendMessage", data=data,
                                         headers={"Content-Type": "application/json"}, method="POST")
            with urllib.request.urlopen(req, timeout=20) as r:
                if r.status == 200:
                    return True
        except urllib.error.HTTPError as e:
            try:
                why = json.loads(e.read().decode()).get("description", "")
            except Exception:
                why = ""
            print(f"Telegram error: HTTP {e.code} {why}")
            if e.code in (400, 401, 403, 404):
                return False
        except Exception as e:
            print(f"Telegram error: {type(e).__name__}")
        time.sleep(5)
    return False


def tt_send(pairs):
    """Send [(variable, value), ...] to the Tradetron strategy, 8 pairs per call. True if every call worked."""
    if DRY:
        for k, v in pairs:
            print(f"   [dry] {k} = {v}")
        return True
    token = os.getenv(TOKEN_ENV, "").strip()
    if not token:
        print(f"{TOKEN_ENV} secret is missing")
        return False
    for start in range(0, len(pairs), 8):
        if not _tt_call(token, pairs[start:start + 8]):
            return False
        time.sleep(1)
    return True


def _tt_call(token, pairs):
    body = {"auth-token": token}
    for i, (k, v) in enumerate(pairs):
        sfx = "" if i == 0 else str(i)
        body["key" + sfx] = str(k)
        body["value" + sfx] = str(v)
    data = json.dumps(body).encode()
    for attempt in range(1, 4):
        try:
            req = urllib.request.Request(TT_WEBHOOK_URL, data=data, method="POST",
                                         headers={"Content-Type": "application/json", "User-Agent": "tt-webhook/1.0"})
            with urllib.request.urlopen(req, timeout=20) as resp:
                text = resp.read().decode(errors="replace")
                if resp.status == 200 and '"success":false' not in text.replace(" ", "").lower():
                    return True
                print(f"   Tradetron replied {resp.status}: {text[:200]}")
        except urllib.error.HTTPError as e:
            print(f"   Tradetron HTTP error {e.code} (attempt {attempt}/3)")
        except Exception as e:
            print(f"   Could not reach Tradetron: {type(e).__name__} (attempt {attempt}/3)")
        time.sleep(6 * attempt)
    return False


# ----------------------------------------------------------------------------- prices and RSI(2)
def wilder_rsi_state(closes, n=2):
    """TradingView ta.rsi: RMA (alpha 1/n) seeded with the simple average of the first n changes.
    Returns (rsi list aligned to closes, avg_gain list, avg_loss list); None before warm-up."""
    rsi, ag, al = [None] * len(closes), [None] * len(closes), [None] * len(closes)
    g_sum = l_sum = 0.0
    for i in range(1, len(closes)):
        ch = closes[i] - closes[i - 1]
        g, l = max(ch, 0.0), max(-ch, 0.0)
        if i < n:
            g_sum += g; l_sum += l
            continue
        if i == n:
            a_g, a_l = (g_sum + g) / n, (l_sum + l) / n
        else:
            a_g = (ag[i - 1] * (n - 1) + g) / n
            a_l = (al[i - 1] * (n - 1) + l) / n
        ag[i], al[i] = a_g, a_l
        rsi[i] = 100.0 if a_l == 0 else 100.0 - 100.0 / (1.0 + a_g / a_l)
    return rsi, ag, al


def trigger_price(prev_close, a_g, a_l):
    """Lowest price this month at which RSI(2) is above 10, from the Wilder state at last month's close."""
    if a_l > 9 * a_g:
        return prev_close + a_l / 9.0 - a_g          # needs an up-move this month
    return prev_close - (9 * a_g - a_l)              # even a fall down to here keeps RSI above 10


def monthly_closes(sym, today):
    """Unadjusted month-end closes from Yahoo daily data; the last row is the month in progress."""
    if os.getenv("RSI2SIP_FAKE"):                     # testing only: JSON file {"SYM": [[\"YYYY-MM\", close], ...]}
        rows = json.loads(Path(os.getenv("RSI2SIP_FAKE")).read_text()).get(sym, [])
        return [r[0] for r in rows], [float(r[1]) for r in rows], today
    import yfinance as yf
    import pandas as pd
    df = None
    asks = [dict(period="max"), dict(period="10y"), dict(start="2015-01-01"), dict(period="5y")]
    for attempt in range(4):                          # Yahoo's "max" sometimes returns nothing for a symbol
        try:
            df = yf.Ticker(sym + ".NS").history(interval="1d", auto_adjust=False, **asks[attempt])
            if df is not None and len(df):
                break
        except Exception as e:
            print(f"   price error for {sym}: {type(e).__name__}")
        time.sleep(3)
    if df is None or not len(df):
        return None, None, None
    c = df["Close"].dropna()
    c.index = c.index.tz_localize(None) if c.index.tz is None else c.index.tz_convert(IST).tz_localize(None)
    m = c.groupby(c.index.to_period("M")).last()
    if "Stock Splits" in df.columns:                  # remember a unit split in this month or last month
        sp = df["Stock Splits"]
        sp = sp[sp.fillna(0) != 0]
        this_p = pd.Timestamp(today).to_period("M")
        recent = [d for d in sp.index if (d.tz_convert(IST) if d.tz else d).to_period("M") >= this_p - 1]
        SPLITS[sym] = bool(recent)
    return [str(p) for p in m.index], [float(x) for x in m.values], c.index[-1].date()


def scan(today):
    """One row per ETF: last-month RSI, RSI now, trigger price, price now. Missing data -> 'error'."""
    rows = []
    this_m = f"{today.year:04d}-{today.month:02d}"
    for sym in ETFS:
        months, closes, last_day = monthly_closes(sym, today)
        row = {"sym": sym}
        if not closes or len(closes) < 4:
            row["error"] = "no price data"
        elif months[-1] != this_m:
            row["error"] = f"no price yet for {this_m}"
        elif SPLITS.get(sym):
            row["error"] = "PAUSED: unit split this month or last month (Tradetron also skips it)"
        else:
            rsi, ag, al = wilder_rsi_state(closes)
            if rsi[-2] is None:
                row["error"] = "not enough months (warm-up)"
            else:
                row.update(prev_rsi=rsi[-2], rsi_now=rsi[-1], price=closes[-1], price_day=str(last_day),
                           trigger=trigger_price(closes[-2], ag[-2], al[-2]))
        rows.append(row)
    return rows


def candidates(rows):
    """ETFs whose last completed month closed with RSI(2) below 10, in buying priority order."""
    c = [r for r in rows if "error" not in r and r["prev_rsi"] < THRESH]
    return sorted(c, key=lambda r: (r["sym"] != FIRST, r["prev_rsi"]))


def describe(r, amt):
    above = r["rsi_now"] > THRESH
    shares = int(amt // r["price"])
    verdict = ("BUYS if it stays here" if above else "buys ONLY if the price rises")
    return (f"{r['sym']}: last month RSI {r['prev_rsi']:.1f}, now {r['rsi_now']:.1f} → {verdict}.\n"
            f"   Needs at least Rs {r['trigger']:,.2f} at 3:01 pm (now Rs {r['price']:,.2f}); "
            f"about {shares:,} units for {rupees(amt)}")


# ----------------------------------------------------------------------------- modes
def mode_daily(st, now):
    today = now.date()
    if today > HOLIDAYS_KNOWN_UNTIL and st.get("holiday_warned") != today.isoformat()[:7]:
        st["holiday_warned"] = today.isoformat()[:7]
        telegram(f"{NAME} — please ask Claude to add the NSE holiday list for {today.year} to rsi2sip_engine.py. "
                 "Until then the day-before heads-up may come on the wrong day. Tradetron itself still buys on "
                 "the correct last trading day.")
    if not is_trading_day(today):
        print(f"{nice(today)} is not an NSE trading day — nothing to do.")
        return None
    hhmm = now.hour * 100 + now.minute
    days = trading_days_of_month(today)
    ltd = days[-1]
    key = str(ym(today))

    # 1) On the last trading day: send this month's approvals to Tradetron (once), before 15:05.
    if today == ltd and PUSH_WINDOW[0] <= hhmm <= PUSH_WINDOW[1]:
        return push_approvals(st, now, reason="last trading day")

    # 2) The trading day before the last one, after the close: heads-up.
    if len(days) >= 2 and today == days[-2] and hhmm >= 1540:
        if st.get("headsup_sent") == key:
            print("Heads-up already sent this month.")
            return True
        return send_headsup(st, now, ltd)
    print(f"Nothing due now ({nice(today)} {now:%H:%M} IST; last trading day {nice(ltd)}).")
    return None


def send_headsup(st, now, ltd):
    today, key = now.date(), str(ym(now.date()))
    amt = amount_for_year(today.year)
    rows = scan(today)
    cand = candidates(rows)
    bad = [r for r in rows if "error" in r]
    st.setdefault("months", {})[key] = {"candidates": [r["sym"] for r in cand], "approved": [], "pushed": False,
                                       "headsup_at": now.isoformat(timespec="minutes")}
    lines = [f"{NAME} — heads-up for TOMORROW, {nice(ltd)} (last trading day of the month)", ""]
    if not cand:
        lines += ["No ETF closed last month with RSI(2) below 10, so NOTHING can be bought tomorrow. "
                  "No money needed, nothing to approve."]
    else:
        lines += [f"Amount per ETF in {today.year}: {rupees(amt)}.",
                  f"These {len(cand)} ETF(s) may be bought tomorrow between 3:01 and 3:15 pm "
                  "(priority order if money is short):", ""]
        for i, r in enumerate(cand, 1):
            lines.append(f"{i}. " + describe(r, amt))
        likely = [r for r in cand if r["rsi_now"] > THRESH]
        lines += ["",
                  f"Money needed: {rupees(amt * len(likely))} if prices stay as they are today "
                  f"({len(likely)} ETF), up to {rupees(amt * len(cand))} if all {len(cand)} qualify. "
                  "Put it in the Zerodha account as CASH (pledged LIQUIDBEES does not pay for delivery buys).",
                  "",
                  "TO SAY GO: GitHub → Actions → 'RSI2 SIP: approve' → Run workflow → type  all  "
                  "(or only some, e.g. NIFTYBEES,GOLDBEES) → Run workflow.",
                  f"Approve by {nice(ltd)} 3:00 pm. NO APPROVAL = NOTHING IS BOUGHT."]
    if bad:
        lines += ["", "Could not check: " + ", ".join(f"{r['sym']} ({r['error']})" for r in bad) +
                  ". Tradetron still checks these itself."]
    if telegram("\n".join(lines)):
        st["headsup_sent"] = key
        return True
    return False


def push_approvals(st, now, reason):
    key = str(ym(now.date()))
    m = st.get("months", {}).get(key)
    if not m or not m.get("approved"):
        if m is not None and not m.get("no_approval_warned") and m.get("candidates"):
            m["no_approval_warned"] = True
            telegram(f"{NAME} — today is the last trading day and you have NOT approved any ETF. Nothing will be "
                     f"bought at 3:01 pm. To buy, press 'RSI2 SIP: approve' in GitHub before 2:55 pm.")
        print("No approvals to send.")
        return True
    if m.get("pushed"):
        print("Approvals already sent to Tradetron this month.")
        return True
    pairs = [(f"ok_{s}", key) for s in m["approved"]]
    if not tt_send(pairs):
        telegram(f"{NAME} — your approval of {', '.join(m['approved'])} could NOT reach Tradetron. "
                 "Please press 'RSI2 SIP: approve' again now (before 2:55 pm).")
        return False
    m["pushed"] = True
    m["pushed_at"] = now.isoformat(timespec="minutes")
    telegram(f"{NAME} — approval sent to Tradetron ({reason}): {', '.join(m['approved'])}. "
             f"Tradetron buys each one at 3:01–3:15 pm today only if its RSI(2) is still above 10 then. "
             "You will get Tradetron's own message for every order.")
    return True


def mode_approve(st, now, arg):
    today = now.date()
    ltd = last_trading_day(today)
    key = str(ym(today))
    word = (arg or "").strip().upper().replace(" ", "")
    m = st.setdefault("months", {}).setdefault(key, {"candidates": [], "approved": [], "pushed": False})
    if today == ltd and now.hour * 100 + now.minute > PUSH_WINDOW[1]:
        telegram(f"{NAME} — too late for today: approvals must reach Tradetron before 3:05 pm on the last "
                 "trading day. Nothing changed.")
        return False
    if word in ("NONE", "CANCEL", "NO"):
        was = m.get("approved", [])
        m["approved"] = []
        if m.get("pushed") and was:
            tt_send([(f"ok_{s}", 1) for s in was])
        m["pushed"] = False
        telegram(f"{NAME} — approval for {nice(ltd)} WITHDRAWN. Nothing will be bought this month-end.")
        return True
    if word == "ALL":
        chosen = m.get("candidates") or [r["sym"] for r in candidates(scan(today))]
        if not chosen:
            telegram(f"{NAME} — no ETF can buy this month-end (none closed last month with RSI(2) below 10). "
                     "Nothing to approve.")
            return True
    else:
        chosen = [s for s in word.split(",") if s]
        wrong = [s for s in chosen if s not in ETFS]
        if wrong or not chosen:
            telegram(f"{NAME} — I did not understand '{arg}'. Type all, none, or names from: {', '.join(ETFS)}. "
                     "Nothing changed.")
            return False
    m["approved"] = sorted(set(m.get("approved", [])) | set(chosen), key=ETFS.index)
    m["pushed"] = False
    amt = amount_for_year(today.year)
    msg = [f"{NAME} — APPROVED for {nice(ltd)}: {', '.join(m['approved'])}.",
           f"{rupees(amt)} each, up to {rupees(amt * len(m['approved']))} in total if all still qualify at 3:01 pm.",
           "Keep that much CASH in Zerodha."]
    hhmm = now.hour * 100 + now.minute
    if is_trading_day(today) and PUSH_WINDOW[0] <= hhmm <= PUSH_WINDOW[1]:
        telegram("\n".join(msg))
        return push_approvals(st, now, reason="your button")
    msg.append("I will send it to Tradetron on the last trading day at about 10:00 am (Tradetron accepts it only "
               "while the market is open). To cancel, run the approve button with  none.")
    return telegram("\n".join(msg))


def mode_status(st, now):
    today = now.date()
    ltd = last_trading_day(today)
    amt = amount_for_year(today.year)
    rows = scan(today)
    cand = candidates(rows)
    m = st.get("months", {}).get(str(ym(today)), {})
    lines = [f"{NAME} — status {nice(today)} {now:%H:%M} IST", "",
             f"Next possible buy day: {nice(ltd)}, 3:01–3:15 pm. Amount per ETF in {today.year}: {rupees(amt)}.",
             f"Approved for this month: {', '.join(m.get('approved', [])) or 'nothing yet'}"
             + (" (sent to Tradetron)" if m.get("pushed") else ""), ""]
    if cand:
        lines.append("Can buy this month-end (last month RSI below 10), priority order:")
        lines += [f"{i}. " + describe(r, amt) for i, r in enumerate(cand, 1)]
    else:
        lines.append("No ETF closed last month with RSI(2) below 10: nothing can be bought this month-end.")
    lines += ["", "All ETFs — last month RSI / now:"]
    for r in rows:
        lines.append(f"{r['sym']}: {r['error']}" if "error" in r
                     else f"{r['sym']}: {r['prev_rsi']:.1f} / {r['rsi_now']:.1f}")
    return telegram("\n".join(lines))


def mode_test(now):
    ok = telegram("TEST MESSAGE — nothing to do, this is only a sample.\n\n"
                  f"{NAME} — heads-up for TOMORROW, Thu 31 Dec 2026 (last trading day of the month)\n\n"
                  "Amount per ETF in 2026: Rs 1,00,000.\n"
                  "These 2 ETF(s) may be bought tomorrow between 3:01 and 3:15 pm (priority order if money is short):\n\n"
                  "1. NIFTYBEES: last month RSI 6.2, now 31.5 → BUYS if it stays here.\n"
                  "   Needs at least Rs 262.40 at 3:01 pm (now Rs 271.10); about 368 units for Rs 1,00,000\n"
                  "2. PSUBNKBEES: last month RSI 3.9, now 8.7 → buys ONLY if the price rises.\n"
                  "   Needs at least Rs 81.30 at 3:01 pm (now Rs 80.95); about 1,235 units for Rs 1,00,000\n\n"
                  "TO SAY GO: GitHub → Actions → 'RSI2 SIP: approve' → Run workflow → type  all → Run workflow.")
    print("sample sent" if ok else "sample NOT sent")
    return ok


def main():
    mode = sys.argv[1] if len(sys.argv) > 1 else "daily"
    st = load_state()
    now = now_ist()
    if st.get("active", True) is False and mode != "test":
        print(f"{NAME} is switched off in its record (active = false) — nothing done.")
        return
    print(f"{NAME} — {mode} — {now:%Y-%m-%d %H:%M} IST")
    if mode == "daily":
        ok = mode_daily(st, now)
    elif mode == "approve":
        ok = mode_approve(st, now, sys.argv[2] if len(sys.argv) > 2 else "")
    elif mode == "status":
        ok = mode_status(st, now)
    elif mode == "test":
        if not mode_test(now):
            sys.exit(1)
        return
    else:
        print("unknown mode"); sys.exit(2)
    save_state(st)
    if ok is False:
        sys.exit(1)


if __name__ == "__main__":
    main()
