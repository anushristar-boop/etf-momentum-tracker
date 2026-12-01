#!/usr/bin/env python3
# =============================================================================
# MANJU RANA DUAL ENGINE — daily check, Telegram alerts and buttons
# Works with the Tradetron strategies "Manju Rana Dual Engine" (Shoonya, e-DIS before every sale) and
# "Abhishek Dual Engine" (Zerodha with DDPI, no e-DIS). Pick the client with CLIENT=manju / CLIENT=abhishek.
#
#   python manju_engine.py daily          (scheduled ~9:35 am; "Check now" button)
#       Works out today's sales (stop-losses, monthly rotation / regime, Nifty:Gold reshuffle),
#       sends the sale flags + month-end rankings to Tradetron, and a Telegram message listing
#       what to authorise with e-DIS before 3:00 pm.
#   python manju_engine.py confirm        ("e-DIS done" button)  -> sales go through at 3:05 / 3:10 pm today
#   python manju_engine.py oldgold        ("Old gold sold" button) -> her 3,418 old GOLDBEES sold by hand
#   python manju_engine.py topup 200000   ("Top-up" button)      -> new money: 49% Part A, 49% Part B, 2% cash
#
# Secrets (GitHub > Settings > Secrets and variables > Actions):
#   TRADETRON_TOKEN_MANJU, TRADETRON_TOKEN_ABHISHEK, TELEGRAM_BOT_TOKEN, TELEGRAM_CHAT_ID
# GitHub keeps a small record per client (manju/state.json, clients/abhishek/state.json); the workflows save it back.
# Never type a token in this file.
# =============================================================================
import os, sys, json, time, urllib.request, urllib.error
from datetime import datetime
from zoneinfo import ZoneInfo
from pathlib import Path

import ETF_Momentum_Live_Tracker as T   # same rankings, regime and webhook code as the 1L strategy
import pandas as pd

# One engine, several clients. CLIENT picks whose record, Tradetron key and wording are used (default: Manju).
CLIENTS = {
    "manju":    {"name": "Manju Rana Dual Engine", "short": "Manju", "state": "manju/state.json",
                 "token": "TRADETRON_TOKEN_MANJU", "edis": True, "broker": "Shoonya", "old": 3418},
    "abhishek": {"name": "Abhishek Dual Engine", "short": "Abhishek", "state": "clients/abhishek/state.json",
                 "token": "TRADETRON_TOKEN_ABHISHEK", "edis": False, "broker": "Zerodha", "old": 666},
}
CLIENT = (os.getenv("CLIENT", "").strip().lower() or "manju")
if CLIENT not in CLIENTS:
    raise SystemExit(f"Unknown CLIENT '{CLIENT}'. Known: {', '.join(CLIENTS)}")
C = CLIENTS[CLIENT]
NAME, SHORT, EDIS, BROKER, OLD = C["name"], C["short"], C["edis"], C["broker"], C["old"]
STATE_FILE = Path(os.getenv("MANJU_STATE", Path(__file__).parent / C["state"]))
DRY = os.getenv("MANJU_DRY") == "1"
FORCE = os.getenv("MANJU_FORCE") == "1"
IST = ZoneInfo("Asia/Kolkata")
SL_PCT, TRAIL_PCT, HOLD_RANK, N_SLOTS, TOPN = 0.15, 0.20, 10, 6, 6
NG_STEP = 1.0
NG_MIN, NG_MAX = 1.25, 6.25   # same band as the Tradetron strategy
CONFIRM_LAST = 1504          # e-DIS done must be clicked by 3:04 pm (sales run 3:05 / 3:10 pm)
SESSION = (920, 1504)        # Tradetron only accepts signals while the market is open


# ----------------------------------------------------------------------------- helpers
def now_ist():
    if os.getenv("MANJU_NOW"):                       # testing only: "2026-10-13 09:35"
        return datetime.strptime(os.getenv("MANJU_NOW"), "%Y-%m-%d %H:%M").replace(tzinfo=IST)
    return datetime.now(IST)


def load_state():
    return json.loads(STATE_FILE.read_text())


def save_state(st):
    STATE_FILE.parent.mkdir(parents=True, exist_ok=True)
    STATE_FILE.write_text(json.dumps(st, indent=2, sort_keys=True))


def telegram(text):
    """Send to every chat in TELEGRAM_CHAT_ID (comma-separated: her own chat, a group, ...). True if all got it."""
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
    """Send [(variable, value), ...] to her Tradetron strategy, 3 per call."""
    if DRY:
        for k, v in pairs:
            print(f"   [dry] {k} = {v}")
        return True
    token = os.getenv(C["token"], "").strip()
    if not token:
        print(f"{C['token']} secret is missing")
        return False
    for i in range(0, len(pairs), 3):
        if not T._tt_post(token, pairs[i:i + 3]):
            return False
        time.sleep(2.5)
    return True


def in_session(now):
    hhmm = now.hour * 100 + now.minute
    return now.weekday() <= 4 and SESSION[0] <= hhmm <= SESSION[1]


def latest(series):
    return float(series.iloc[-1])


def fmt_units(sym):
    return f"ALL your {sym} units"


# ----------------------------------------------------------------------------- unit record
# st["units"]     = {"A_NIFTYBEES": n, "A_GOLDBEES": n, "B_GOLDBEES": n}   (total units, all multipliers)
# st["etf_units"] = {symbol: n}   Part B ETFs
# st["units_est"] = [keys]        units GitHub only estimated (e.g. after a top-up or a buy at 3:05 pm)
def U(st, key):
    return int((st.get("units") or {}).get(key, 0))


def EU(st, sym):
    v = (st.get("etf_units") or {}).get(sym)
    return None if v is None else int(v)


def is_est(st, key):
    return key in (st.get("units_est") or [])


def set_units(st, key, n, est):
    st.setdefault("units", {})[key] = int(max(n, 0))
    e = set(st.get("units_est") or [])
    (e.add if est else e.discard)(key)
    st["units_est"] = sorted(e)


def set_etf(st, sym, n, est):
    if n is None:
        st.setdefault("etf_units", {}).pop(sym, None)
    else:
        st.setdefault("etf_units", {})[sym] = int(n)
    e = set(st.get("units_est") or [])
    (e.add if (est and n is not None) else e.discard)("ETF_" + sym)
    st["units_est"] = sorted(e)


def n_txt(n, est):
    return ("about " if est else "") + f"{n:,}"


def mult(st):
    return max(int(st.get("multiplier") or 1), 1)


def safe(n, m):
    """An estimate plus a small margin (5%, at least one unit per 1X), rounded up to the multiplier."""
    extra = max(m, int(n * 0.05))
    return int(-(-(n + extra) // m) * m)


def gold_weight(ratio):
    return min(max((ratio - NG_MIN) / (NG_MAX - NG_MIN), 0.0), 1.0)


# ----------------------------------------------------------------------------- the daily decision
def decide(st, prices, regime, now):
    """Returns (plan, signal_pairs, problem). plan = what to sell today and why."""
    sig, ranks, regime_on, problem = T.month_end_signal(prices, regime, now)
    if problem:
        return None, None, problem
    if len(ranks) < T.TT_MIN_SCORED:
        return None, None, f"only {len(ranks)} ETFs could be ranked"
    stamp = now.year * 100 + now.month
    rank_of = {r["symbol"]: int(r["rank"]) for _, r in ranks.iterrows()}
    month_due = st.get("month_applied") != stamp
    today = now.date()

    # fill entry prices of ETFs bought on an earlier day (the close of the buy day)
    for sym, h in st["holdings"].items():
        if h.get("entry") is None and sym in prices:
            s = prices[sym]
            bd = pd.Timestamp(h["buy_date"])
            on = s.loc[s.index.normalize() == bd]
            if len(on) and bd.date() < today:
                h["entry"] = round(float(on.iloc[-1]), 4)

    sells = []          # (symbol, reason)
    for sym, h in sorted(st["holdings"].items()):
        s = prices.get(sym)
        if s is None or h.get("entry") is None:
            continue
        cur = latest(s)
        peak = float(s.loc[s.index >= pd.Timestamp(h["buy_date"])].max())
        rk = rank_of.get(sym)
        if month_due and not regime_on:
            sells.append((sym, "Nifty 50 closed the month below its 200-day average, so all Part B ETFs move into GOLDBEES"))
        elif cur <= h["entry"] * (1 - SL_PCT):
            sells.append((sym, f"down {abs(cur / h['entry'] - 1) * 100:.1f}% from its buy price (15% stop-loss hit)"))
        elif cur <= peak * (1 - TRAIL_PCT):
            sells.append((sym, f"down {abs(cur / peak - 1) * 100:.1f}% from its highest price since buying (20% trailing stop hit)"))
        elif month_due and (rk is None or rk > HOLD_RANK):
            sells.append((sym, f"monthly ranking: now ranked {rk if rk else 'below the list'}, outside the top {HOLD_RANK}"))

    gold_sale = bool(month_due and regime_on and st["park"] and st["park_tt"])
    old_gold_by_hand = bool(month_due and regime_on and st["park"] and st["adopt"])

    ng = None
    pn, pg = latest(prices["NIFTYBEES"]), latest(prices["GOLDBEES"])
    ratio = pn / pg
    if st.get("ng_ref") is None:
        st["ng_ref"] = round(ratio, 4)
    elif abs(ratio - st["ng_ref"]) >= NG_STEP:
        ng = "NIFTYBEES" if ratio > st["ng_ref"] else "GOLDBEES"

    # buys Tradetron will make at the monthly rebalance (mirror only)
    held_after = [s for s in st["holdings"] if s not in {x for x, _ in sells}]
    buys = []
    if month_due and regime_on:
        elig = ranks[(ranks["rank"] <= TOPN) & ranks["above_dma"] & (ranks["ret_3m"] > 0)]
        for _, r in elig.sort_values("rank").iterrows():
            if len(held_after) + len(buys) >= N_SLOTS:
                break
            if r["symbol"] not in held_after:
                buys.append(r["symbol"])

    # unit estimates (Tradetron works in whole units per 1X, times the multiplier)
    m = mult(st)
    est = {"buys": {}, "ng_sell": 0, "ng_buy": 0, "ng_tn": None, "ng_tg": None, "park": None}
    px = {s: latest(prices[s]) for s in list(st["holdings"]) + buys + ["NIFTYBEES", "GOLDBEES"] if s in prices}
    sold = {s for s, _ in sells}
    pb_value = (U(st, "B_GOLDBEES") * pg if gold_sale else 0.0)
    pb_value += sum((EU(st, s) or 0) * px.get(s, 0) for s in st["holdings"])
    if buys and pb_value > 0:
        slot = pb_value / m / N_SLOTS
        for b in buys:
            if px.get(b):
                est["buys"][b] = int(slot / px[b]) * m
    if month_due and not regime_on and sold:
        est["park"] = int(sum((EU(st, s) or 0) * px.get(s, 0) for s in sold) / m / pg) * m
    if ng:
        nh, gh = U(st, "A_NIFTYBEES") / m, U(st, "A_GOLDBEES") / m
        ngv, w = nh * pn + gh * pg, gold_weight(ratio)
        tn, tg = int(ngv * (1 - w) / pn), int(ngv * w / pg)
        est["ng_tn"], est["ng_tg"] = tn * m, tg * m
        if ng == "NIFTYBEES":
            est["ng_sell"], est["ng_buy"] = int(round(nh - tn)) * m, int(round(tg - gh)) * m
        else:
            est["ng_sell"], est["ng_buy"] = int(round(gh - tg)) * m, int(round(tn - nh)) * m

    plan = {"date": today.isoformat(), "stamp": stamp, "month_due": month_due, "regime_on": regime_on,
            "sells": sells, "gold_sale": gold_sale, "old_gold_by_hand": old_gold_by_hand,
            "ng": ng, "ratio": round(ratio, 3), "buys": buys, "signal_date": str(sig.date()),
            "est": est, "b_gold": U(st, "B_GOLDBEES"), "b_gold_est": is_est(st, "B_GOLDBEES"), "mult": m,
            "etf_units": {s: [EU(st, s), is_est(st, "ETF_" + s)] for s in sold}}
    pairs = T.build_tt_pairs(ranks, regime_on)
    return plan, pairs, None


def edis_list(plan):
    items = [f"• {fmt_units(s)} — {why}" for s, why in plan["sells"]]
    if plan["gold_sale"]:
        items.append(("• Part B's GOLDBEES (the regime-off gold" + (", incl. her old 3,418 now in Tradetron" if CLIENT == "manju" else "") + ") — regime is ON again. Part A's GOLDBEES are NOT sold: " + ("e-DIS" if EDIS else "sell") + " only the quantity in Tradetron's Part B GOLDBEES sell order"))
    if plan["ng"]:
        items.append(f"• PART of the {plan['ng']} — Nifty:Gold ratio now {plan['ratio']} "
                     f"(moved 1.0 from the last reshuffle): Part A reshuffles and sells ONLY the extra units "
                     f"above the new target (Tradetron's sell order shows the exact quantity; "
                     + ("e-DIS that quantity or more)" if EDIS else "sell that quantity)"))
    return items


def needs_confirm(plan):
    return bool(plan["sells"] or plan["gold_sale"] or plan["ng"])


def apply_plan(st, plan, now, confirmed):
    """Update GitHub's record the way Tradetron will act this afternoon."""
    sold = {s for s, _ in plan["sells"]}
    est = plan.get("est") or {}
    if confirmed:
        for s in sold:
            st["holdings"].pop(s, None)
            set_etf(st, s, None, False)
        if plan["ng"]:
            st["ng_ref"] = plan["ratio"]
            if est.get("ng_tn") is not None:
                set_units(st, "A_NIFTYBEES", est["ng_tn"], True)
                set_units(st, "A_GOLDBEES", est["ng_tg"], True)
        if plan["gold_sale"]:
            st["park_tt"] = False
            set_units(st, "B_GOLDBEES", 0, False)
    month_done = False
    if plan["month_due"] and (confirmed or not needs_confirm(plan)):
        if not plan["regime_on"]:
            st["park"], st["park_tt"] = True, True
            if est.get("park"):
                set_units(st, "B_GOLDBEES", U(st, "B_GOLDBEES") + est["park"], True)
            month_done = True
        else:
            st["park"] = bool(st["park"] and (st["park_tt"] or st["adopt"]))
            if not st["park"]:
                for b in plan["buys"]:
                    st["holdings"][b] = {"buy_date": now.date().isoformat(), "entry": None}
                    if b in (est.get("buys") or {}):
                        set_etf(st, b, est["buys"][b], True)
                month_done = True
    if month_done:
        st["month_applied"] = plan["stamp"]
    return month_done


# ----------------------------------------------------------------------------- modes
def mode_daily(st, now, from_button=False):
    if st.get("last_daily") == now.date().isoformat() and not FORCE and not from_button:
        print("Already checked today — nothing to do.")
        if os.getenv("MANJU_MANUAL") == "1":
            lp = st.get("last_plan") or {}
            pend = st.get("pending")
            if pend:
                telegram(f"{NAME}: today's check is done. Still waiting for e-DIS on:\n" + "\n".join(edis_list(pend)) +
                         f"\nThen press '{SHORT}: e-DIS done' by 3:04 pm.")
            else:
                telegram(f"{NAME}: today's check is done" + (": nothing waiting for e-DIS." if EDIS else ".") +
                         (" (Monthly rebalance at 3:05 pm.)" if lp.get("month_due") else ""))
        return True, st.get("last_plan")
    if not in_session(now):
        print(f"Skipped: market closed or too late (now {now:%a %H:%M} IST; checks run 9:20 am – 3:04 pm, Mon–Fri)")
        return None, None
    prices, _bench, regime = T.load_prices()
    last_date = max(p.index[-1] for p in prices.values() if len(p)).date()
    if last_date != now.date() and os.getenv("SCREENER_MOCK") != "1":
        print(f"Skipped: latest price is {last_date}, not today — market holiday or prices not in yet")
        return None, None
    plan, pairs, problem = decide(st, prices, regime, now)
    if problem:
        telegram(f"{NAME} — daily check FAILED: {problem}. Nothing was sent to Tradetron.")
        return False, None

    # 1) sale flags (sd=1 for today's sales, 0 for every other Part B ETF GitHub knows of), Part A flag
    flags = [(f"{s}_sd", 1) for s, _ in plan["sells"]]
    flags += [(f"{s}_sd", 0) for s in st["holdings"] if s not in {x for x, _ in plan["sells"]}]
    flags.append(("ng_go", 1 if plan["ng"] else 0))
    # 2) month-end rankings + regime, then the month stamp LAST
    ok = tt_send(flags) and tt_send(pairs) and tt_send([("reb", plan["stamp"])])
    if not ok:
        telegram(f"{NAME} — could NOT reach Tradetron this morning. "
                 "Please press 'Manju: daily check' in GitHub, or check the strategy.")
        return False, None

    # DDPI clients need no e-DIS: today's sales are confirmed at once (ok_day = today).
    auto = (not EDIS) and needs_confirm(plan)
    if auto and not tt_send([("ok_day", now.strftime("%Y%m%d"))]):
        telegram(f"{NAME} — could NOT confirm today's sale to Tradetron. Please press 'Manju: daily check' again.")
        return False, None
    month_done = apply_plan(st, plan, now, confirmed=auto)
    st["last_daily"] = now.date().isoformat()
    st["last_plan"] = plan
    st["pending"] = plan if (EDIS and needs_confirm(plan)) else None

    lines = build_message(plan, now, month_done)
    if lines is None:
        print("No sale today — no Telegram message.")
        return True, plan
    if T.DATA_NOTES:
        lines += ["", "Note: " + " ".join(T.DATA_NOTES) + " Nothing for you to do about this."]
    telegram("\n".join(lines))
    return True, plan


def build_message(plan, now, month_done):
    """Plain step-by-step Telegram alert. None = nothing to say today."""
    who = SHORT
    sale = needs_confirm(plan)
    monthly = bool(plan["month_due"] or month_done)
    if not (sale or plan["old_gold_by_hand"] or monthly):
        return None
    try:
        month = datetime.strptime(plan.get("signal_date") or "", "%Y-%m-%d").strftime("%B")
    except Exception:
        month = "last month"
    when = "3:05 pm" if (plan["gold_sale"] or plan["month_due"]) else "3:10 pm"
    L = [f"{NAME} — {now:%a %d %b %Y}, {now:%I:%M %p}".replace(" 0", " ")]

    # Why
    why = []
    if plan["month_due"]:
        if plan["regime_on"] and (plan["gold_sale"] or plan["old_gold_by_hand"]):
            why.append(f"Nifty 50 closed {month} ABOVE its 200-day average, so Part B moves out of gold and back into ETFs.")
        elif plan["regime_on"]:
            why.append(f"Monthly check: Nifty 50 closed {month} above its 200-day average (regime ON).")
        else:
            why.append(f"Monthly check: Nifty 50 closed {month} at or below its 200-day average (regime OFF). "
                       "Part B stays in GOLDBEES.")
    for s, reason in plan["sells"]:
        why.append(f"{s}: {reason}.")
    if plan["ng"]:
        why.append(f"The Nifty:Gold ratio is now {plan['ratio']}, so Part A rebalances between NIFTYBEES and GOLDBEES.")

    est = plan.get("est") or {}
    eu = plan.get("etf_units") or {}
    st_m = int(plan.get("mult") or 1)
    any_est = False
    sells, edis = [], []
    for s, _ in plan["sells"]:
        n, e = (eu.get(s) or [None, False])
        if n:
            sells.append(f"• {s}: all units ({n_txt(n, e)})")
            edis.append(f"ALL your {s} ({n_txt(n, e)} — use the exact number in {BROKER}'s holdings)")
        else:
            sells.append(f"• {s}: all units you hold"); edis.append(f"all your {s}")
    if plan["gold_sale"]:
        bg, e = plan.get("b_gold") or 0, plan.get("b_gold_est", False)
        if bg:
            sells.append(f"• GOLDBEES: {n_txt(bg, e)} units (Part B's gold; Part A's GOLDBEES stay)")
            edis.append(f"{safe(bg, st_m):,} GOLDBEES" if e else f"{bg:,} GOLDBEES"); any_est |= e
        else:
            sells.append("• GOLDBEES: Part B's units only (Part A's GOLDBEES stay)")
            edis.append("ALL of " + who + "'s GOLDBEES (only Part B's units are sold)")
    if plan["ng"]:
        q = est.get("ng_sell") or 0
        sells.append(f"• {plan['ng']}: about {q:,} units (only the extra units)" if q
                     else f"• {plan['ng']}: only the extra units (Tradetron's order shows how many)")
        edis.append(f"{safe(q, st_m):,} {plan['ng']}" if q else f"all {plan['ng']}")
        any_est = True
    buys = []
    if sale or plan["old_gold_by_hand"] or plan["regime_on"]:
        bq = est.get("buys") or {}
        buys = [f"• {b}: about {bq[b]:,} units" if bq.get(b) else f"• {b}" for b in plan["buys"]]
        if plan["ng"] and est.get("ng_buy"):
            other = "GOLDBEES" if plan["ng"] == "NIFTYBEES" else "NIFTYBEES"
            buys.append(f"• {other}: about {est['ng_buy']:,} units (Part A)")

    if sale or plan["old_gold_by_hand"]:
        L += ["", "ACTION NEEDED TODAY" + (" (before 3:00 pm)" if EDIS or plan["old_gold_by_hand"] else "")]
    if why:
        L += ["", ("Why: " if (sale or plan["old_gold_by_hand"]) else "") + " ".join(why)]
    if sells or buys:
        L += ["", f"What Tradetron does at {when}:"]
        if sells:
            L += ["SELL"] + sells
        if buys:
            L += [("then BUY" if sells else "BUY")] + buys

    steps = []
    if sale and EDIS:
        steps.append(f"In {BROKER}, do e-DIS for: " + ", ".join(edis) + "."
                     + (" (GitHub can only estimate this one, so a few extra units are included; "
                        "authorising extra does no harm.)" if any_est else ""))
        steps.append(f"In GitHub, run '{who}: e-DIS done' (by 3:04 pm).")
    if plan["old_gold_by_hand"]:
        steps.append(f"Sell the client's OLD {OLD:,} GOLDBEES by hand in {BROKER}, then run "
                     f"'Manju: old gold sold' (client {CLIENT}) by 3:04 pm.")
    if sells or buys:
        steps.append(f"At {when}, place the same orders in {BROKER} as Tradetron shows"
                     + (" (sell first, then buy)." if sells and buys else ".")
                     + (" Buy quantities are estimates; Tradetron's order has the exact number." if buys else ""))
    if not EDIS and sale:
        steps.insert(0, "No e-DIS needed (DDPI).")
    if steps:
        L += ["", "Your steps:"] + [f"{i}. {s}" for i, s in enumerate(steps, 1)]
    if sale and EDIS:
        L += ["", "If step 2 is not done by 3:04 pm, nothing is sold today and this message comes again tomorrow."]
    if not (sells or buys or steps):
        L += ["", "Nothing to do."]
    return L


def mode_confirm(st, now):
    if not EDIS:
        telegram(f"{NAME}: no e-DIS is needed for this account (DDPI); sales are confirmed by the daily check itself.")
        return True
    hhmm = now.hour * 100 + now.minute
    if now.weekday() > 4 or hhmm < SESSION[0] or hhmm > CONFIRM_LAST:
        telegram(f"'e-DIS done' was pressed at {now:%H:%M} — too late or market closed. "
                 "It must be pressed between 9:20 am and 3:04 pm. Nothing was sold; I will ask again next trading day.")
        return False
    if st.get("last_daily") != now.date().isoformat():
        print("Today's check had not run yet — running it first.")
        ok, _ = mode_daily(st, now, from_button=True)
        if not ok:
            return False
    plan = st.get("pending")
    if not plan or plan.get("date") != now.date().isoformat():
        telegram("'e-DIS done' received, but there is no sale due today. Nothing changed.")
        return True
    if not tt_send([("ok_day", now.strftime("%Y%m%d"))]):
        telegram("'e-DIS done' could NOT reach Tradetron. Please press it again.")
        return False
    apply_plan(st, plan, now, confirmed=True)
    st["pending"] = None
    when = "3:05 pm" if plan["month_due"] else "3:10 pm"
    msg = build_message(plan, now, False) or []
    keep = []
    for line in msg[1:]:
        if line.startswith("Your steps") or line.startswith("If step 2"):
            break
        if line.startswith("ACTION NEEDED") or line.startswith("Why:"):
            continue
        keep.append(line)
    telegram(f"{NAME}: e-DIS confirmed at {now:%I:%M %p}".replace(" 0", " ") + ".\n"
             + "\n".join(keep).strip()
             + f"\n\nNext: at {when}, place the same orders in {BROKER} as Tradetron shows (sell first, then buy).")
    return True


def mode_oldgold(st, now):
    if not in_session(now):
        telegram("'Old gold sold' must be pressed while the market is open (9:20 am – 3:04 pm). Please press it again then.")
        return False
    if not st["adopt"]:
        telegram(f"{NAME}: the old GOLDBEES are already marked as sold. Nothing changed.")
        return True
    if not tt_send([("adopt_g", 0)]):
        telegram("'Old gold sold' could NOT reach Tradetron. Please press it again.")
        return False
    st["adopt"] = False
    msg = f"{NAME}: noted, the old {OLD:,} GOLDBEES are sold."
    plan = st.get("last_plan")
    if plan and plan.get("month_due") and plan.get("regime_on") and not st["park_tt"]:
        st["park"] = False
        if st.get("month_applied") != plan["stamp"] and (now.hour * 100 + now.minute) <= CONFIRM_LAST:
            for b in plan["buys"]:
                st["holdings"][b] = {"buy_date": now.date().isoformat(), "entry": None}
            st["month_applied"] = plan["stamp"]
            msg += " Tradetron buys this month's ETFs at 3:05 pm today: " + ", ".join(plan["buys"])
    telegram(msg)
    return True


def _two_prices():
    """Latest NIFTYBEES and GOLDBEES prices (for top-up estimates)."""
    if os.getenv("SCREENER_MOCK") == "1":
        return 286.62, 115.32
    import yfinance as yf
    d = yf.download(["NIFTYBEES.NS", "GOLDBEES.NS"], period="5d", interval="1d", progress=False, auto_adjust=True)
    c = d["Close"].dropna(how="all").ffill()
    return float(c["NIFTYBEES.NS"].iloc[-1]), float(c["GOLDBEES.NS"].iloc[-1])


def mode_topup(st, now, amount):
    if not in_session(now):
        telegram("'Top-up' must be pressed while the market is open (9:20 am – 3:04 pm). Nothing changed.")
        return False
    if amount < 1000:
        telegram(f"Top-up amount {amount} looks wrong. Nothing changed.")
        return False
    tu_id = int(now.strftime("%Y%m%d%H%M"))
    if not tt_send([("tu_amt", int(amount)), ("tu_id", tu_id)]):
        telegram("'Top-up' could NOT reach Tradetron. Please press it again.")
        return False
    st.setdefault("topups", []).append({"date": now.date().isoformat(), "amount": int(amount)})
    # estimate the units Tradetron buys at 3:05 pm (same rule: per 1X, whole units, times the multiplier)
    added = ""
    try:
        pn, pg = _two_prices()
        m = mult(st)
        ta = tb = 0.49 * amount / m
        w = gold_weight(pn / pg)
        an, agb = int(ta * (1 - w) / pn) * m, int(ta * w / pg) * m
        set_units(st, "A_NIFTYBEES", U(st, "A_NIFTYBEES") + an, True)
        set_units(st, "A_GOLDBEES", U(st, "A_GOLDBEES") + agb, True)
        added = f" Expected buys (estimate): Part A about {an:,} NIFTYBEES + {agb:,} GOLDBEES"
        if st["park"]:
            bq = int(tb / pg) * m
            set_units(st, "B_GOLDBEES", U(st, "B_GOLDBEES") + bq, True)
            added += f", Part B about {bq:,} GOLDBEES"
        added += ". Tradetron's orders have the exact numbers."
    except Exception as e:
        print(f"Could not estimate top-up units: {e}")
    telegram(f"{NAME}: top-up of ₹{amount:,.0f} noted. At 3:05 pm today Tradetron puts 49% into Part A "
             f"(NIFTYBEES/GOLDBEES as per the ratio) and 49% into Part B "
             f"({'GOLDBEES, regime is OFF' if st['park'] else 'kept as cash until the next monthly rebalance'}); "
             f"2% stays as cash. Make sure the money is in the {BROKER} account before 3:05 pm." + added)
    return True


def main():
    mode = sys.argv[1] if len(sys.argv) > 1 else "daily"
    st = load_state()
    now = now_ist()
    if st.get("active", True) is False and mode != "test":
        print(f"{NAME} is switched off in its record (active = false) — nothing done.")
        return
    print(f"{NAME} — {mode} — {now:%Y-%m-%d %H:%M} IST")
    if mode == "daily":
        ok, _ = mode_daily(st, now)
    elif mode == "confirm":
        ok = mode_confirm(st, now)
    elif mode == "oldgold":
        ok = mode_oldgold(st, now)
    elif mode == "test":
        sample = {"sells": [("ITBEES", "stop-loss: -15.4% from buy price")], "gold_sale": False, "ng": None, "ratio": 2.18}
        ok = telegram("TEST MESSAGE — nothing to do, this is only a sample.\n\n"
                      f"Manju Rana Dual Engine — {now:%a %d %b %Y}, {now:%H:%M}\n\n"
                      "SALE TODAY. Please do e-DIS in Shoonya before 3:00 pm for:\n" + "\n".join(edis_list(sample)) +
                      "\n\nThen press 'Manju: e-DIS done' in GitHub (by 3:04 pm).\n"
                      "Sales go through at 3:05 pm (monthly) / 3:10 pm (stop-loss, reshuffle). "
                      "No click = nothing is sold today; I will ask again tomorrow.")
        print("sample sent" if ok else "sample NOT sent")
        if True:
            # Show which chats (people and groups) the bot can see, so the right TELEGRAM_CHAT_ID can be set.
            try:
                tok = os.getenv("TELEGRAM_BOT_TOKEN", "").strip()
                with urllib.request.urlopen(f"https://api.telegram.org/bot{tok}/getUpdates", timeout=20) as r:
                    ups = json.loads(r.read().decode()).get("result", [])
                seen = {}
                for u in ups:
                    for key in ("message", "my_chat_member", "channel_post", "edited_message"):
                        c = (u.get(key) or {}).get("chat") or {}
                        if c.get("id"):
                            seen[c["id"]] = (c.get("type") or "") + ": " + (c.get("title") or c.get("first_name") or "")
                print("Chats that messaged the bot:", seen if seen else "none yet - open the bot in Telegram and press Start")
                print("TELEGRAM_CHAT_ID secret has", len(os.getenv("TELEGRAM_CHAT_ID", "").strip()), "characters")
            except Exception as e:
                print(f"getUpdates failed: {type(e).__name__}")
        if not ok:
            sys.exit(1)
        return
    elif mode == "topup":
        ok = mode_topup(st, now, float(str(sys.argv[2]).replace(",", "")) if len(sys.argv) > 2 else 0)
    else:
        print("unknown mode"); sys.exit(2)
    save_state(st)
    if ok is False:
        sys.exit(1)


if __name__ == "__main__":
    main()
