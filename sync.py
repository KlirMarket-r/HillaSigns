"""
Hilla's Signs: sync from the Kupot back office.

1. Logs into the back office (its normal login form) with KUPOT_USER / KUPOT_PASS (GitHub secrets).
2. Reads the product list and the sales from the back office API, the same JSON the מוצרים and
   מבצעים pages show. Read only: it never imports, saves nothing and changes nothing in the back office.
3. Rebuilds the product list inside index.html with the app's rules
   (no כפר קרע, no מבצעים, no ברקוד כללי, no קרטונים שלמים; סניף זלדמן prices, or the משאית הקסמים
   price for products sold only there) and puts every sale of the back office on its products
   (see sales_for). There is no sales list kept by hand.
4. Writes index.html only if something actually changed.

Run locally:            KUPOT_USER=... KUPOT_PASS=... python sync.py
From a saved export:    python sync.py --file export.xlsx          (no sales in it: the app's sales stay)
From saved API JSON:    python sync.py --json products.json [--sales sales.json]
"""
import datetime
import json
import os
import re
import sys
from zoneinfo import ZoneInfo

URL = os.environ.get("KUPOT_URL", "https://backoffice.kupot.co.il/")
API = os.environ.get("KUPOT_API", "https://backoffice.server.kupot.co.il/api/web/products/by-client")
SALES_API = os.environ.get("KUPOT_SALES_API", "https://backoffice.server.kupot.co.il/api/web/sales")
APP = os.environ.get("APP_FILE", "index.html")
SHOT = "sync-failure.png"
TZ = ZoneInfo("Asia/Jerusalem")

EXCLUDED = {"כפר קרע", "מבצעים", "מבצים", "ברקוד כללי", "קרטונים שלמים"}
RENAMED = {"Unknown": "ללא קטגוריה", "": "ללא קטגוריה"}
MAIN_BRANCH = "סניף זלדמן"
TRUCK_BRANCH = "משאית הקסמים"
DATA_RE = re.compile(r"const DATA = (\[\[.*?\]\]);", re.S)
DATE_RE = re.compile(r'const PRICES_DATE = "[^"]*";')
PACKS_RE = re.compile(r"const PACKS = \[(.*?)\n  \];", re.S)
OTHER_RE = re.compile(r"const OTHER_SALES = \[.*\];")
# Categories whose products are sold by the pack: their "N for X" is written as a pack, not as a מבצע
PACK_CATS = {"מגבות"}


def log(*a):
    print(*a, flush=True)


# ---------------------------------------------------------------- back office
def get_json(page, url, token, what):
    """One read-only GET with the session's token. Playwright's own error text repeats the request
    with its headers (the token), so it is never let out to the log.
    The back office drops a request now and then: a failed one is tried again, up to three times."""
    failed = None
    for attempt in range(3):
        if attempt:
            page.wait_for_timeout(2000)
        try:
            r = page.request.get(url, headers={"Authorization": "Bearer " + token, "Accept": "application/json"},
                                 timeout=60000)
        except Exception as e:
            failed = f"{what}: the request failed ({type(e).__name__})"
            continue
        if r.status != 200:
            failed = f"{what} API answered {r.status}"
            continue
        try:
            data = r.json()
        except Exception:
            failed = f"{what} API did not return JSON"
            continue
        if not isinstance(data, list):
            failed = f"{what} API did not return a list"
            continue
        if attempt:
            log(f"{what}: read on try {attempt + 1}")
        return data
    raise RuntimeError(failed)


def fetch_backoffice():
    """Log in through the real login form, then read the products and the sales with the session's token.
    The token is used for these two requests and never printed or saved. Returns (products, sales)."""
    from playwright.sync_api import sync_playwright

    user, pw = os.environ.get("KUPOT_USER"), os.environ.get("KUPOT_PASS")
    if not user or not pw:
        sys.exit("KUPOT_USER / KUPOT_PASS are not set")

    with sync_playwright() as p:
        browser = p.chromium.launch()
        ctx = browser.new_context(locale="he-IL", timezone_id="Asia/Jerusalem", viewport={"width": 1366, "height": 800})
        page = ctx.new_page()
        try:
            log("open", URL)
            page.goto(URL, wait_until="domcontentloaded", timeout=60000)
            page.locator("input[name=email]").first.wait_for(state="visible", timeout=30000)
            page.locator("input[name=email]").first.fill(user)
            page.locator("input[name=password]").first.fill(pw)
            log("log in")
            btn = page.get_by_role("button", name=re.compile(r"^\s*כניסה\s*$"))
            if btn.count():
                btn.first.click()
            else:
                page.locator("input[name=password]").first.press("Enter")
            # Logged in = the app stored its session token
            page.wait_for_function("() => !!localStorage.getItem('token')", timeout=30000)
            token = page.evaluate("() => localStorage.getItem('token')")
            log("logged in, reading products and sales")
            items = get_json(page, API, token, "products")
            log(f"{len(items)} products from the back office")
            client = next((p.get("clientId") for p in items if p.get("clientId")), None)
            if not client:
                raise RuntimeError("no client id in the product list")
            sales = get_json(page, SALES_API + "?clientId=" + client, token, "sales")
            log(f"{len(sales)} sales from the back office")
            return items, sales
        except Exception:
            try:
                page.screenshot(path=SHOT, full_page=True)
                log("screenshot saved:", SHOT)
            except Exception:
                pass
            raise
        finally:
            browser.close()


# ---------------------------------------------------------------- normalize
def norm_name(s):
    return re.sub(r"\s+", " ", str(s or "")).strip()


def is_truck_cat(cat):
    """A משאית הקסמים category (one per place the truck goes to, "משאית הקסמים - נתיבות"): its products are sold on
    the truck only, so their price and their sales are the truck branch's."""
    return str(cat).startswith(TRUCK_BRANCH)


def records_from_api(items):
    """API products -> [{name, barcode, cat, price, id, branch}]
    (id = the back office's product id, which the sales point to; branch = the id of the branch the price is from)"""
    out = []
    for p in items:
        if p.get("isDeleted"):
            continue
        prices, ids = {}, {}
        for d in p.get("detailsPerBranch") or []:
            try:
                prices[norm_name(d.get("branchName"))] = float(d.get("branchPrice") or 0)
                ids[norm_name(d.get("branchName"))] = d.get("branchId")
            except (TypeError, ValueError):
                pass
        cat = norm_name(p.get("categoryName"))
        cat = RENAMED.get(cat, cat)
        first, second = (TRUCK_BRANCH, MAIN_BRANCH) if is_truck_cat(cat) else (MAIN_BRANCH, TRUCK_BRANCH)
        which = first if prices.get(first) else second
        price = prices.get(which) or 0.0
        out.append({"name": norm_name(p.get("productName")), "barcode": norm_name(p.get("barcode")),
                    "cat": cat, "price": price, "id": p.get("id"), "branch": ids.get(which)})
    return out


def branch_price(details, branch):
    m = re.search(re.escape(branch) + r" \(([^)]*)\)", str(details))
    try:
        return float(m.group(1)) if m else 0.0
    except ValueError:
        return 0.0


def records_from_xlsx(xlsx):
    """Back office export (one sheet per category) -> [{name, barcode, cat, price}]"""
    import pandas as pd
    out = []
    for sheet, df in pd.read_excel(xlsx, sheet_name=None, dtype=str).items():
        cat = sheet.strip()
        cat = RENAMED.get(cat, cat)
        for r in df.fillna("").itertuples():
            details = getattr(r, "detailsPerBranch", "")
            first, second = (TRUCK_BRANCH, MAIN_BRANCH) if is_truck_cat(cat) else (MAIN_BRANCH, TRUCK_BRANCH)
            out.append({"name": norm_name(r.productName), "barcode": norm_name(r.barcode), "cat": cat,
                        "price": branch_price(details, first) or branch_price(details, second)})
    return out


# ---------------------------------------------------------------- build
def export_time(filename):
    """'05-11-2026_09-58_products_export.xlsx' or '19-11-2026 09-56 products export.xlsx'
    -> '05.11.2026, 09:58', else now."""
    m = re.search(r"(\d{2})-(\d{2})-(\d{4})[_ ](\d{2})-(\d{2})", filename or "")
    if m:
        dd, mm, yy, hh, mi = m.groups()
        return f"{dd}.{mm}.{yy}, {hh}:{mi}"
    return datetime.datetime.now(TZ).strftime("%d.%m.%Y, %H:%M")


def num(v):
    v = round(float(v), 2)
    return int(v) if v == int(v) else v


def sales_for(shown, sales):
    """The back office's sales (the מבצעים page) -> what the app shows, for the products it shows.

    type 1, one product ("2 ב17"): N of it for ₪sum          -> a sale on that product: (N, sum);
                                                                 in a PACK_CATS category: a pack
    type 3, a few products ("4 ב10"): any N (amount) of them
            for ₪sum less than N at the regular price         -> a group sale on each: (N, N x price - sum)
    type 1, one product, one unit for ₪sum, limited to L
            units (מוגבל), in any category                    -> a sale with a limit: (1, sum, limit L).
                                                                 Every sign type has a look for it.
    anything else (a percentage, a schedule,
            a type not seen yet)                              -> kept aside in OTHER_SALES: no sign yet

    A sale points to its products by the back office's product id, so a renamed product keeps its sale.
    A product that stands in more than one sale gets the newest (the one made or changed last in the back office).
    A pack is how a product is sold, not a sale: a product of a PACK_CATS category keeps its pack beside one sale.
    A sale of one branch only is put on the products whose price is that branch's: the truck branch's sales go on
    the products of the משאית הקסמים categories.
    Returns (deals {product id: (qty, total, group id, group title, limit)}, packs [[cat, name, qty, total]], other)."""
    by_id = {r["id"]: r for r in shown if r.get("id")}
    deals, packs, other = {}, [], []
    packed = set()                                                        # the products that have their pack
    serial = lambda s: str(s.get("serialNumber") or "").zfill(9)
    # A product that stands in two sales gets the newest one: the sale that was made or changed last
    newest = lambda s: (str(s.get("updatedAt") or s.get("createdAt") or ""), serial(s))
    for s in sorted(sales, key=newest, reverse=True):
        if s.get("isDeleted") or not s.get("activated"):
            continue
        branches = set(s.get("branchIds") or [])
        listed = s.get("products") or []
        members = [by_id[sp.get("productUid")] for sp in listed if sp.get("productUid") in by_id]
        members = [r for r in members if not branches or not r.get("branch") or r["branch"] in branches]
        extra = s.get("percentage") or s.get("above") or s.get("schedule") or s.get("getProducts")
        plain = not (s.get("isLimited") or extra)
        limited = bool(s.get("isLimited")) and not extra
        typ, done = s.get("type"), False
        as_pack = typ == 1 and plain and len(listed) == 1 and bool(members) and members[0]["cat"] in PACK_CATS
        # one sale per product, and one pack per product of a pack category: the newest
        members = [r for r in members if r["id"] not in (packed if as_pack else deals)]
        if not members:
            continue
        try:
            if typ == 1 and plain and len(listed) == 1 and s.get("sum"):
                qty, total = int(listed[0].get("multiply") or 0), num(s["sum"])
                if qty >= 2 and total > 0:
                    r = members[0]
                    if as_pack:
                        packs.append([serial(s), [r["cat"], r["name"], qty, total]])
                        packed.add(r["id"])
                    else:
                        deals[r["id"]] = (qty, total, None, None, None)
                    done = True
            elif typ == 1 and limited and len(listed) == 1 and s.get("sum") \
                    and int(listed[0].get("multiply") or 0) == 1:
                r, total, limit = members[0], num(s["sum"]), int(s.get("limit") or 0)
                if limit >= 1 and 0 < total < r["price"]:
                    deals[r["id"]] = (1, total, None, None, limit)
                    done = True
            elif typ == 3 and plain and s.get("amount") and s.get("sum") is not None \
                    and all((sp.get("multiply") or 1) == 1 for sp in listed):
                qty = int(s["amount"])
                prices = {round(float(r["price"]), 2) for r in members}
                if qty >= 2 and len(prices) == 1:
                    total = num(qty * prices.pop() - float(s["sum"]))
                    if total > 0:
                        title = re.sub(r"\s*[-–]\s*\d+\s*ב\s*-?\s*[\d.]+\s*(?:₪|ש\"ח)?\s*$", "",
                                       norm_name(s.get("saleName"))) or norm_name(s.get("saleName"))
                        for r in members:
                            deals[r["id"]] = (qty, total, str(s.get("serialNumber") or s.get("id")), title, None)
                        done = True
        except (TypeError, ValueError):
            done = False
        if not done:
            o = {"id": str(s.get("serialNumber") or ""), "type": typ, "name": norm_name(s.get("saleName"))}
            for src, dst in (("sum", "sum"), ("amount", "amount"), ("percentage", "percent"), ("above", "above")):
                if s.get(src) is not None:
                    o[dst] = s[src]
            if s.get("isLimited"):
                o["limit"] = s.get("limit")
            if len(listed) == 1 and listed[0].get("multiply"):
                o["qty"] = listed[0]["multiply"]
            o["products"] = sorted([r["cat"], r["name"], r["barcode"]] for r in members)
            other.append(o)
    # The lists are written in the order of the sales' numbers, so the app's file does not change between two reads
    packs = [p for _, p in sorted(packs, key=lambda x: x[0])]
    other.sort(key=lambda o: o["id"].zfill(9))
    return {k: v for k, v in deals.items() if v}, packs, other


def build_rows(records, old, sales=None):
    """-> (rows, packs, other). With sales (the back office's list) every sale comes from it; without
    (an export file has none) the sales stay as the app has them, and packs and other are None."""
    c = [r for r in records
         if r["cat"] not in EXCLUDED
         and not re.search("לא פעיל|לא בשימוש", r["name"])
         and r["price"] > 0
         and r["name"] != "כללי"]

    # Deterministic order (the API returns products in a different order on every call): categories in
    # the order the app already has (new ones last), then by name and barcode inside each category
    cat_order = {}
    for x in old:
        cat_order.setdefault(x[3], len(cat_order))
    for r in c:
        cat_order.setdefault(r["cat"], len(cat_order))
    c.sort(key=lambda r: (cat_order[r["cat"]], r["name"], r["barcode"]))

    packs = other = None
    kept = {}
    if sales is not None:
        deals, packs, other = sales_for(c, sales)
    else:
        # No sales list (an export file): they stay as the app has them, by barcode, or by name when the
        # barcode changed (by name only inside the same category: the truck has products with a store product's name)
        for x in old:
            if len(x) > 4:
                v = (x[4], x[5], x[6] if len(x) > 6 else None, x[7] if len(x) > 7 else None, x[8] if len(x) > 8 else None)
                if x[1]:
                    kept[("bc", x[1])] = v
                kept.setdefault(("nm", x[0].strip(), x[3]), v)

    rows = []
    for r in c:
        row = [r["name"], r["barcode"], num(r["price"]), r["cat"]]
        if sales is not None:
            v = deals.get(r.get("id"))
        else:
            k = ("bc", r["barcode"]) if r["barcode"] and ("bc", r["barcode"]) in kept else ("nm", r["name"], r["cat"])
            v = kept.get(k)
        if v:
            q, t, g, gt, limit = v
            # [qty, total], then the group's id and title, then the limit (a row with a limit and no group has two nulls)
            row += [q, t] + ([g, gt] if g is not None or limit else []) + ([limit] if limit else [])
        rows.append(row)
    return rows, packs, other


def packs_block(packs):
    """The app's PACKS list, written the way the app's file holds it."""
    j = lambda v: json.dumps(v, ensure_ascii=False)
    return "const PACKS = [" + "".join(f"\n    [{j(c)}, {j(n)}, {j(q)}, {j(t)}]," for c, n, q, t in packs) + "\n  ];"


def summary(old, new, packs=None, other=None):
    ob = {x[1]: x for x in old if x[1]}
    nb = {x[1]: x for x in new if x[1]}
    on = {x[0] for x in old}
    nn = {x[0] for x in new}
    lines = [f"**{len(new)} products** (was {len(old)}), {sum(1 for x in new if len(x) > 4)} with a sale"
             f" (was {sum(1 for x in old if len(x) > 4)})"
             + (f", {len(packs)} sold by the pack" if packs is not None else "")
             + (f", {len(other)} sales of a kind the app has no sign for" if other else ""), ""]
    ch = [f"- {x[0]}: ₪{ob[b][2]} → ₪{x[2]}" for b, x in nb.items() if b in ob and abs(ob[b][2] - x[2]) > 1e-9]
    if ch:
        lines += ["**Price changes (reprint these signs):**"] + ch + [""]
    added = sorted(nn - on)
    gone = sorted(on - nn)
    if added:
        lines += [f"**New or renamed ({len(added)}):** " + ", ".join(added[:40]), ""]
    if gone:
        lines += [f"**Gone or renamed ({len(gone)}):** " + ", ".join(gone[:40]), ""]
    lost = [x[0] for x in old if len(x) > 4 and x[0] not in nn and not (x[1] and x[1] in nb)]
    if lost and packs is None:
        lines += ["**Sales lost (product renamed, re-attach by hand):** " + ", ".join(lost), ""]
    return "\n".join(lines)


def main():
    args = sys.argv[1:]
    sales = None
    if "--file" in args:
        xlsx = args[args.index("--file") + 1]
        records = records_from_xlsx(xlsx)
        stamp = export_time(os.path.basename(xlsx))
    elif "--json" in args:
        with open(args[args.index("--json") + 1], encoding="utf-8") as f:
            records = records_from_api(json.load(f))
        if "--sales" in args:
            with open(args[args.index("--sales") + 1], encoding="utf-8") as f:
                sales = json.load(f)
        stamp = datetime.datetime.now(TZ).strftime("%d.%m.%Y, %H:%M:%S")
    else:
        try:
            items, sales = fetch_backoffice()
        except Exception as e:
            # the login page or a request did not come through: once more, with a fresh login
            log(f"the back office read failed ({type(e).__name__}), trying once more")
            import time
            time.sleep(3)
            items, sales = fetch_backoffice()
        records = records_from_api(items)
        stamp = datetime.datetime.now(TZ).strftime("%d.%m.%Y, %H:%M:%S")

    html = open(APP, encoding="utf-8").read()
    m = DATA_RE.search(html)
    if not m:
        sys.exit(f"No product list found in {APP}")
    old = json.loads(m.group(1))
    new, packs, other = build_rows(records, old, sales)
    if len(new) < 50:
        sys.exit(f"Only {len(new)} products came back, something is wrong; the app was not changed")
    had = sum(1 for x in old if len(x) > 4)
    if sales is not None and had > 5 and not any(len(x) > 4 for x in new):
        sys.exit(f"No sale came back while the app has {had}, something is wrong; the app was not changed")

    out = html
    if new != old:
        data = json.dumps(new, ensure_ascii=False, separators=(",", ":"))
        out = out[:m.start()] + "const DATA = " + data + ";" + out[m.end():]
    if sales is not None:
        if not PACKS_RE.search(out) or not OTHER_RE.search(out):
            sys.exit(f"No PACKS / OTHER_SALES list found in {APP}; the app was not changed")
        out = PACKS_RE.sub(lambda _: packs_block(packs), out, count=1)
        line = "const OTHER_SALES = " + json.dumps(other, ensure_ascii=False, separators=(",", ":")) + ";"
        out = OTHER_RE.sub(lambda _: line, out, count=1)

    if out == html:
        log("No changes in the back office, the app stays as it is.")
        report = "No changes since the last sync."
    else:
        out = DATE_RE.sub(f'const PRICES_DATE = "{stamp}";', out, count=1)
        open(APP, "w", encoding="utf-8", newline="\n").write(out)
        report = summary(old, new, packs, other)
        log(report)

    step = os.environ.get("GITHUB_STEP_SUMMARY")
    if step:
        with open(step, "a", encoding="utf-8") as f:
            f.write(report + "\n")


if __name__ == "__main__":
    try:
        main()
    except SystemExit as e:
        if e.code not in (None, 0):
            print(f"::error title=sync::{e.code}", flush=True)   # shows as a GitHub annotation
        raise
    except Exception as e:
        print(f"::error title=sync::{type(e).__name__}: {str(e)[:300]}", flush=True)
        raise
