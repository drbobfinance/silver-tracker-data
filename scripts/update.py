"""
Silver tracker data robot.

Runs on GitHub Actions every hour. It collects:
  - COMEX (New York) silver vault stocks: registered + eligible   (CME daily report)
  - International spot silver price in USD                          (gold-api.com)
  - COMEX front-month futures price                                 (Yahoo Finance)
  - US dollar -> Chinese yuan exchange rate                         (Frankfurter / ECB)
  - Shanghai Futures Exchange silver price + warehouse stocks       (SHFE)
  - London (LBMA) monthly vault total                               (LBMA monthly article)

Anything that fails is simply left at its last good value and marked "stale",
so the website and widget never break - they just show the date of the last good reading.
"""
import datetime as dt
import io
import json
import re
import sys
from pathlib import Path

import requests

DATA = Path(__file__).resolve().parent.parent / "data" / "silver.json"
OZ_PER_KG = 32.1507466
VAT = 1.13  # China's 13% VAT is included in Shanghai silver prices
UA = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                  "(KHTML, like Gecko) Chrome/131.0 Safari/537.36",
    "Accept": "*/*",
    "Accept-Language": "en-GB,en;q=0.9",
}
TODAY = dt.datetime.utcnow().date()
log = []


def note(msg):
    log.append(msg)
    print(msg)


def get(url, **kw):
    return requests.get(url, headers=UA, timeout=30, **kw)


# ---------------------------------------------------------------- COMEX vaults
REPO = DATA.parent.parent
INBOX_FILES = [REPO / "inbox" / "Silver_stocks.xls", REPO / "Silver_stocks.xls"]


def fetch_comex():
    r = get("https://www.cmegroup.com/delivery_reports/Silver_stocks.xls")
    r.raise_for_status()
    return parse_comex(r.content)


def fetch_comex_inbox():
    """A copy of CME's file uploaded into the repository's inbox folder
    (by hand, or automatically by the desktop widget)."""
    found = [f for f in INBOX_FILES if f.exists()]
    if not found:
        raise ValueError("no uploaded file")
    results = [parse_comex(f.read_bytes()) for f in found]
    return max(results, key=lambda r: r["asof"])


def parse_comex(raw):
    import pandas as pd
    engine = "xlrd" if raw[:4] == b"\xd0\xcf\x11\xe0" else "openpyxl"
    df = pd.read_excel(io.BytesIO(raw), header=None, engine=engine)
    totals, dates = {}, {}
    for _, row in df.iterrows():
        cells = [c for c in row.tolist() if not (isinstance(c, float) and c != c)]
        text = " ".join(str(c) for c in cells).upper()
        nums = [float(c) for c in cells if isinstance(c, (int, float))]
        for m in re.finditer(r"(ACTIVITY|REPORT)\s*DATE:?\s*(\d{1,2})/(\d{1,2})/(\d{4})", text):
            dates.setdefault(m.group(1), dt.date(int(m.group(4)), int(m.group(2)), int(m.group(3))))
        if not nums:
            continue
        if "TOTAL REGISTERED" in text:
            totals["registered"] = nums[-1]
        elif "TOTAL ELIGIBLE" in text:
            totals["eligible"] = nums[-1]
        elif "COMBINED TOTAL" in text:
            totals["total"] = nums[-1]
    if "registered" not in totals or "eligible" not in totals:
        raise ValueError("could not find TOTAL REGISTERED / TOTAL ELIGIBLE rows")
    reg = round(totals["registered"] / 1e6, 2)
    elig = round(totals["eligible"] / 1e6, 2)
    tot = round(totals.get("total", totals["registered"] + totals["eligible"]) / 1e6, 2)
    if not (5 < reg < 1000 and 20 < tot < 2000):
        raise ValueError(f"numbers look wrong: {reg} / {tot}")
    report_date = dates.get("ACTIVITY") or dates.get("REPORT") or (TODAY - dt.timedelta(days=1))
    return {"asof": report_date.isoformat(), "registered": reg, "eligible": elig, "total": tot}


# ---------------------------------------------------------------- prices
def fetch_spot():
    j = get("https://api.gold-api.com/price/XAG").json()
    p = float(j["price"])
    if not 5 < p < 1000:
        raise ValueError(p)
    return round(p, 2)


def fetch_comex_futures():
    j = get("https://query1.finance.yahoo.com/v8/finance/chart/SI=F?interval=1d&range=5d").json()
    p = float(j["chart"]["result"][0]["meta"]["regularMarketPrice"])
    if not 5 < p < 1000:
        raise ValueError(p)
    return round(p, 2)


def fetch_usdcny():
    try:
        j = get("https://api.frankfurter.app/latest?from=USD&to=CNY").json()
        return float(j["rates"]["CNY"])
    except Exception:
        j = get("https://open.er-api.com/v6/latest/USD").json()
        return float(j["rates"]["CNY"])


def shfe_json(paths, back=10, label="SHFE"):
    """Try SHFE data files for each of the last few days; return (date, json)."""
    for i in range(back):
        d = TODAY - dt.timedelta(days=i)
        ds = d.strftime("%Y%m%d")
        for p in paths:
            url = "https://www.shfe.com.cn" + p.format(d=ds)
            try:
                r = get(url)
                if r.status_code == 200 and r.text.strip().startswith("{"):
                    note(f"{label} file used: {url}")
                    return d, r.json()
            except Exception:
                pass
    raise ValueError("no SHFE file found")


def fetch_shfe_price():
    d, j = shfe_json(["/data/tradedata/future/dailydata/kx{d}.dat", "/data/dailydata/kx/kx{d}.dat"], label="SHFE price")
    best = None
    for row in j.get("o_curinstrument", []):
        pid = str(row.get("PRODUCTID", "")).strip().lower()
        month = str(row.get("DELIVERYMONTH", "")).strip()
        if not pid.startswith("ag") or not month.isdigit():
            continue
        oi = float(row.get("OPENINTEREST") or 0)
        sp = row.get("SETTLEMENTPRICE")
        if sp in ("", None):
            continue
        if best is None or oi > best[0]:
            best = (oi, float(sp))
    if not best:
        raise ValueError("no silver rows")
    return d.isoformat(), best[1]


def fetch_shfe_stock():
    d, j = shfe_json(["/data/tradedata/future/dailydata/{d}dailystock.dat",
                      "/data/tradedata/future/weeklydata/{d}weeklystock.dat",
                      "/data/tradedata/future/weeklydata/weeklystock_{d}.dat",
                      "/data/tradedata/future/dailydata/dailystock_{d}.dat",
                      "/data/dailydata/{d}dailystock.dat",
                      "/data/dailydata/{d}weeklystock.dat"], back=8, label="SHFE stock")
    rows = [r for r in j.get("o_cursor", []) if "白银" in str(r.get("VARNAME", ""))
            or str(r.get("VARNAME", "")).strip().lower().startswith("silver")]
    if not rows:
        raise ValueError("no silver rows")
    total_rows = [r for r in rows if "总计" in str(r.get("WHABBRNAME", "")) + str(r.get("REGNAME", ""))]
    if total_rows:
        kg = float(total_rows[0].get("WRTWGHTS") or 0)
    else:
        kg = sum(float(r.get("WRTWGHTS") or 0) for r in rows
                 if not re.search("合计|小计|总计", str(r.get("WHABBRNAME", "")) + str(r.get("REGNAME", ""))))
    t = round(kg / 1000, 1)
    if not 10 < t < 10000:
        raise ValueError(t)
    return {"asof": d.isoformat(), "tonnes": t, "moz": round(kg * OZ_PER_KG / 1e6, 2)}


MONTHS = ["january", "february", "march", "april", "may", "june", "july",
          "august", "september", "october", "november", "december"]


def fetch_lbma(current_asof):
    """LBMA publishes last month's London vault total ~5th working day of each month."""
    first = TODAY.replace(day=1)
    for back in (1, 2):
        y, m = first.year, first.month - back
        while m <= 0:
            y, m = y - 1, m + 12
        key = f"{y}-{m:02d}"
        if current_asof and key <= current_asof:
            return None  # already have it (or newer)
        url = f"https://www.lbma.org.uk/articles/london-gold-and-silver-vault-data-for-{MONTHS[m-1]}-{y}"
        try:
            r = get(url)
            if r.status_code != 200:
                continue
            mm = re.search(r"([\d,]{5,7})\s*tonnes of silver", r.text)
            if mm:
                tonnes = int(mm.group(1).replace(",", ""))
                if 10000 < tonnes < 60000:
                    return {"asof": key, "tonnes": tonnes, "moz": round(tonnes * 1000 * OZ_PER_KG / 1e6, 2)}
        except Exception:
            pass
    return None


# ---------------------------------------------------------------- main
def upsert(lst, key, row):
    for i, r in enumerate(lst):
        if r[0] == key:
            lst[i] = row
            return
    lst.append(row)
    lst.sort(key=lambda r: r[0])


def main():
    data = json.loads(DATA.read_text(encoding="utf-8"))
    st = data.setdefault("status", {})
    pr = data.setdefault("prices", {})
    hist = data.setdefault("history", {})

    def attempt(name, fn):
        try:
            v = fn()
            st[name] = "ok " + TODAY.isoformat()
            return v
        except Exception as e:  # keep last good value
            note(f"{name} failed: {e}")
            if not str(st.get(name, "")).startswith("stale"):
                st[name] = "stale since " + TODAY.isoformat()
            return None

    c = attempt("comex", fetch_comex)
    try:
        ib = fetch_comex_inbox()
        if ib["asof"] >= data["comex"]["asof"] and (not c or ib["asof"] > c["asof"]):
            c = ib
            st["comex"] = "ok (uploaded file) " + TODAY.isoformat()
    except Exception as e:
        note(f"comex inbox: {e}")
    if c:
        data["comex"] = c
        upsert(hist["comex"], c["asof"], [c["asof"], c["registered"], c["eligible"], c["total"]])

    spot = attempt("spot", fetch_spot)
    if spot:
        pr["spot_usd"] = spot
        pr["asof"] = TODAY.isoformat()
        upsert(hist["price"], TODAY.isoformat(), [TODAY.isoformat(), spot])

    fut = attempt("comex_price", fetch_comex_futures)
    if fut:
        pr["comex_usd"] = fut

    fx = attempt("fx", fetch_usdcny)
    if fx:
        pr["usdcny"] = round(fx, 4)

    sp = attempt("shfe_price", fetch_shfe_price)
    if sp:
        pr["shfe_asof"], pr["shfe_cny_kg"] = sp

    if pr.get("shfe_cny_kg") and pr.get("usdcny"):
        usd = pr["shfe_cny_kg"] / OZ_PER_KG / pr["usdcny"]
        pr["shanghai_usd"] = round(usd, 2)
        pr["shanghai_usd_exvat"] = round(usd / VAT, 2)

    s = attempt("shfe_stock", fetch_shfe_stock)
    if s:
        data["shfe"] = s
        upsert(hist["shfe"], s["asof"], [s["asof"], s["tonnes"]])

    try:
        lb = fetch_lbma(data.get("lbma", {}).get("asof"))
        if lb:
            data["lbma"] = lb
            upsert(hist["lbma"], lb["asof"], [lb["asof"], lb["moz"]])
            st["lbma"] = "ok " + TODAY.isoformat()
    except Exception as e:
        note(f"lbma failed: {e}")

    # one summary row per day, for the "since tracking began" chart
    daily = data.setdefault("daily", [])
    row = {
        "date": TODAY.isoformat(),
        "comex_reg": data["comex"]["registered"],
        "comex_elig": data["comex"]["eligible"],
        "spot": pr.get("spot_usd"),
        "shanghai_usd": pr.get("shanghai_usd"),
        "shfe_t": data["shfe"]["tonnes"],
    }
    daily[:] = [d for d in daily if d["date"] != row["date"]] + [row]
    daily.sort(key=lambda d: d["date"])

    data["updated"] = dt.datetime.utcnow().replace(microsecond=0).isoformat() + "Z"
    data["log"] = log[-10:]
    DATA.write_text(json.dumps(data, ensure_ascii=False, indent=1), encoding="utf-8")
    print("done")


if __name__ == "__main__":
    sys.exit(main())
