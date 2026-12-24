#!/usr/bin/env python3
"""
nifty_map.py - Build a mobile-friendly, colour-coded sector map (one HTML file)
with an index selector: Nifty 50, Nifty 500, Nifty Total Market, FNO Stocks.

Setup (once):   pip install pandas openpyxl requests

-------------------------------------------------------------------------------
Run:    "Just Run or Below CLI based Run"

python nifty_map.py --master NIFTY_TOTAL_MARKET_Economic_Pivot.xlsx
python nifty_map.py --master NIFTY_TOTAL_MARKET_Economic_Pivot.xlsx --git-dir nifty-sector-map

python nifty_map.py --master NIFTY_TOTAL_MARKET_Economic_Pivot.xlsx --publish prasad1612/nifty-sector-map
-------------------------------------------------------------------------------

Or fill the EDIT HERE block below (master path, git dir / publish repo) and just run:  python nifty_map.py

Then open nifty_map.html on your phone (send via WhatsApp / Drive / email).

Auto-publish with git (simplest if git is installed and logged in):
  git clone https://github.com/prasad1612/nifty-sector-map.git      (once, Pages enabled on main)
  python nifty_map.py --master NIFTY_TOTAL_MARKET_Economic_Pivot.xlsx --git-dir nifty-sector-map

Auto-publish to GitHub Pages via API token instead:
  1. Create a public repo (e.g. nifty-map), Settings > Pages > Deploy from branch > main / root.
  2. Create a fine-grained token (Settings > Developer settings) with
     "Contents: Read and write" on that repo.
  3. Set it once:   Windows:  setx GITHUB_TOKEN "your_token"   (reopen terminal)
                    Mac/Linux: export GITHUB_TOKEN="your_token"
  4. Run:  python nifty_map.py --master NIFTY_TOTAL_MARKET_Economic_Pivot.xlsx --publish prasad1612/nifty-sector-map
  Page opens at https://prasad1612.github.io/nifty-sector-map/ (updates ~1 min after each run).

How it works
  1. The Excel file is the classification master
     (MacroEconomicSector > Sector > Industry > BasicIndustry > Stock + weights).
  2. Each index's stock list is read from NSE's constituent CSV.
  3. Weight% = Excel stock weight, re-scaled so the index adds up to 100%.
  4. If a CSV can't be downloaded, put a manual file in the same folder and it is used instead:
        nifty50.csv, nifty500.csv, niftytotalmarket.csv, fno.csv (any CSV with a column named Symbol - or SYMBOL for fno.csv).
"""
import argparse, json, io, os, sys
import pandas as pd
import requests

if os.name == "nt":
    os.system("")          # switches on ANSI colours in the Windows terminal
def green(t): return f"\033[92m{t}\033[0m"
def red(t):   return f"\033[91m{t}\033[0m"
def yellow(t): return f"\033[93m{t}\033[0m"

# ============================== EDIT HERE ==============================
# Command-line options (--master, --out, --git-dir, --publish)
# override everything below. With this block filled in you can just run:  python nifty_map.py

MASTER_PATH       = r"NIFTY_TOTAL_MARKET_Economic_Pivot.xlsx"           # Excel master  (--master overrides)
OUT_FILE          = "nifty_map.html"                             # output html   (--out overrides)

PUBLISH_MODE      = "git"                                               # None = only save the html | "git" = git add/commit/push | "api" = GitHub API upload
GIT_DIR           = r"nifty-sector-map"                                 # local clone of your Pages repo  (PUBLISH_MODE="git"; --git-dir overrides)
PUBLISH_REPO      = "prasad1612/nifty-sector-map"                       # USER/REPO, needs GITHUB_TOKEN  (PUBLISH_MODE="api"; --publish overrides)
BRANCH            = "main"
DEST              = "index.html"                                        # file name inside the repo

# ========================================================================

INDEXES = {
    "Nifty 50":           {"csv": "https://nsearchives.nseindia.com/content/indices/ind_nifty50list.csv",
                           "local": "nifty50.csv"},
    "Nifty 500":          {"csv": "https://nsearchives.nseindia.com/content/indices/ind_nifty500list.csv",
                           "local": "nifty500.csv"},
    "Nifty Total Market": {"csv": "https://nsearchives.nseindia.com/content/indices/ind_niftytotalmarket_list.csv",
                           "local": "niftytotalmarket.csv"},
    "FNO Stocks":         {"csv": "https://nsearchives.nseindia.com/content/fo/fo_mktlots.csv",
                           "local": "fno.csv"},
}
HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 " "(KHTML, like Gecko) Chrome/124.0 Safari/537.36",
    "Accept": "text/csv,*/*",
    "Accept-Language": "en-US,en;q=0.9",
}

# ---------- data ----------
def load_master(path):
    df = pd.read_excel(path, engine="openpyxl")
    df = df.iloc[:, :10]
    df.columns = ["macro", "sector", "industry", "basic", "stock", "mw", "sw", "iw", "bw", "kw"]
    df[["macro", "sector", "industry", "basic"]] = df[["macro", "sector", "industry", "basic"]].ffill()
    df["stock"] = df["stock"].astype(str).str.strip()
    return df.drop_duplicates("stock").set_index("stock")

def symbols_from_text(text):
    df = pd.read_csv(io.StringIO(text))
    df.columns = [str(c).strip() for c in df.columns]
    col = next((c for c in df.columns if c.upper() == "SYMBOL"), None)
    if col is None:
        raise ValueError("no Symbol column")
    syms = df[col].astype(str).str.strip()
    return [x for x in syms if x and x.upper() not in ("SYMBOL", "NAN")]


def get_symbols(name, cfg):
    """download NSE csv; if that fails use local csv. returns (symbols, source)"""
    try:
        r = requests.get(cfg["csv"], headers=HEADERS, timeout=20)
        r.raise_for_status()
        return symbols_from_text(r.text), "NSE csv"
    except Exception as e:
        code = getattr(getattr(e, "response", None), "status_code", "")
        print(f"  [{name}] download failed ({e.__class__.__name__} {code})")
    if os.path.exists(cfg["local"]):
        try:
            with open(cfg["local"], encoding="utf-8-sig") as f:
                return symbols_from_text(f.read()), "local " + cfg["local"]
        except Exception as e:
            print(f"  [{name}] {cfg['local']} unreadable ({e})")
    else:
        print(f"  [{name}] tip: save the list as {cfg['local']} next to this script")
    return None, None


def index_weights(name, cfg, master):
    """returns {symbol: weight%}, source-text"""
    syms, src = get_symbols(name, cfg)
    if syms is None:
        if name == "Nifty Total Market":
            return master["kw"].to_dict(), "Excel (all stocks)"
        return None, None
    known = [x for x in dict.fromkeys(syms) if x in master.index]
    skipped = [x for x in dict.fromkeys(syms) if x not in master.index]
    if skipped:
        print(f"    {len(skipped)} not in Excel, skipped: {skipped[:10]}")
    if not known:
        return None, None
    tot = master.loc[known, "kw"].sum()
    return {x: master.loc[x, "kw"] / tot * 100 for x in known}, f"{src}, weights from Excel"


def build_tree(weights, master):
    tree = {}
    def node(d, n):
        return d.setdefault(n, {"n": n, "w": 0.0, "c": {}})
    for sym, w in weights.items():
        r = master.loc[sym]
        d = tree
        for p in [r.macro, r.sector, r.industry, r.basic]:
            n = node(d, p)
            n["w"] += w
            d = n["c"]
        d[sym] = {"n": sym, "w": w}
    def fin(d):
        out = sorted(d.values(), key=lambda x: -x["w"])
        for x in out:
            x["w"] = round(x["w"], 2)
            if "c" in x:
                x["c"] = fin(x["c"])
        return out
    return fin(tree)


def publish(html_path, repo, branch, dest, token):
    """upload html to GitHub via API (creates or updates the file). returns page URL"""
    import base64
    api = f"https://api.github.com/repos/{repo}/contents/{dest}"
    h = {"Authorization": f"Bearer {token}", "Accept": "application/vnd.github+json"}
    r = requests.get(api, headers=h, params={"ref": branch}, timeout=30)
    sha = r.json().get("sha") if r.status_code == 200 else None
    with open(html_path, "rb") as f:
        content = base64.b64encode(f.read()).decode()
    body = {"message": "Update Nifty map", "content": content, "branch": branch}
    if sha:
        body["sha"] = sha
    r = requests.put(api, headers=h, json=body, timeout=60)
    if r.status_code not in (200, 201):
        raise RuntimeError(f"GitHub upload failed {r.status_code}: {r.text[:200]}")
    user, name = repo.split("/")
    page = f"https://{user}.github.io/{name}/" + ("" if dest == "index.html" else dest)
    return page


def git_publish(html_path, repo_dir, dest):
    """copy html into a local clone of your repo, then git add/commit/push"""
    import shutil, subprocess
    shutil.copyfile(html_path, os.path.join(repo_dir, dest))
    def git(*args):
        return subprocess.run(["git", "-C", repo_dir, *args], capture_output=True, text=True)
    git("add", dest)
    if git("diff", "--cached", "--quiet").returncode == 0:
        return False
    for step in (("commit", "-m", "Update Nifty map"), ("push",)):
        r = git(*step)
        if r.returncode != 0:
            raise RuntimeError(f"git {step[0]} failed: {(r.stderr or r.stdout).strip()[:300]}")
    return True


# ---------- main ----------
def run_once(a):
    """build the html (and publish if asked). returns True on success"""
    try:
        master = load_master(a.master)
    except Exception as e:
        print(red("Cannot read master Excel: " + str(e))); return False
    datasets = {}
    for name, cfg in INDEXES.items():
        if a.only and name not in a.only:
            continue
        print(f"{name} ...")
        w, src = index_weights(name, cfg, master)
        if w is None:
            print("  skipped"); continue
        datasets[name] = {"src": src, "tree": build_tree(w, master)}
        print(f"  {len(w)} stocks - {src}")
    if not datasets:
        print(red("No index could be built.")); return False
    html = TEMPLATE.replace("/*DATA*/", json.dumps(datasets, separators=(",", ":")))
    open(a.out, "w", encoding="utf-8").write(html)
    print("Saved", a.out)
    try:
        if a.git_dir:
            if git_publish(a.out, a.git_dir, a.dest):
                print(green("Pushed. Page updates in ~1 min."))
            else:
                print(yellow("No changes to publish (page already up to date)."))
        elif a.publish:
            token = os.environ.get("GITHUB_TOKEN")
            if not token:
                print(red("Set GITHUB_TOKEN first (see tip at top of script).")); return False
            print(green("Published -> " + publish(a.out, a.publish, a.branch, a.dest, token)))
    except Exception as e:
        print(red("Publish failed: " + str(e))); return False
    return True


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--master", default=MASTER_PATH, help="NIFTY_TOTAL_MARKET_Economic_Pivot.xlsx")
    ap.add_argument("--out", default=OUT_FILE)
    ap.add_argument("--only", nargs="*", choices=list(INDEXES), help="build only these indexes")
    ap.add_argument("--publish", metavar="USER/REPO", help="upload the html to this GitHub repo (needs GITHUB_TOKEN env var)")
    ap.add_argument("--git-dir", metavar="FOLDER", help="local clone of your GitHub Pages repo; uses git add/commit/push (no token needed)")
    ap.add_argument("--branch", default=BRANCH)
    ap.add_argument("--dest", default=DEST, help="file name inside the repo")
    a = ap.parse_args()

    # publish target: command line wins, otherwise PUBLISH_MODE from the EDIT HERE block
    if not a.git_dir and not a.publish:
        if PUBLISH_MODE == "git":
            a.git_dir = GIT_DIR
        elif PUBLISH_MODE == "api":
            a.publish = PUBLISH_REPO

    sys.exit(0 if run_once(a) else 1)


TEMPLATE = r'''<!DOCTYPE html>
<html lang="en"><head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1, viewport-fit=cover">
<title>Nifty Sector Map</title>
<link rel="stylesheet" href="https://fonts.googleapis.com/css2?family=Figtree:wght@400;500;600;700&display=swap">
<style>
:root{--bg:#f5f6f2;--surface:#fff;--ink:#17201c;--mute:#66716b;--line:#e1e5de;--chip:#eceee8;
 --c0:#3b4fd8;--c1:#0b8a78;--c2:#c27a00;--c3:#d6336c;--c4:#2f9e44;
 box-sizing:border-box;padding-top:env(safe-area-inset-top,0px);padding-bottom:env(safe-area-inset-bottom,0px)}
@media (prefers-color-scheme:dark){:root:not([data-theme="light"]){--bg:#101412;--surface:#181e1b;--ink:#eaefe9;--mute:#98a39c;--line:#2b332f;--chip:#252c28;
 --c0:#8c9bff;--c1:#3fd0b8;--c2:#ffb938;--c3:#ff7aa8;--c4:#6fdc84}}
:root[data-theme="dark"]{--bg:#101412;--surface:#181e1b;--ink:#eaefe9;--mute:#98a39c;--line:#2b332f;--chip:#252c28;
 --c0:#8c9bff;--c1:#3fd0b8;--c2:#ffb938;--c3:#ff7aa8;--c4:#6fdc84}
html{scroll-padding-top:env(safe-area-inset-top,0px)}
*{box-sizing:border-box;-webkit-tap-highlight-color:transparent}
body{margin:0;background:var(--bg);color:var(--ink);font:15px/1.35 Figtree,system-ui,-apple-system,"Segoe UI",sans-serif;font-variant-numeric:tabular-nums}
header{position:sticky;top:env(safe-area-inset-top,0px);z-index:5;background:var(--bg);padding:12px 14px 10px;border-bottom:1px solid var(--line)}
h1{font-size:19px;margin:0 0 8px;font-weight:700;letter-spacing:-.01em}
.chips{display:flex;gap:6px;overflow-x:auto;padding-bottom:8px;scrollbar-width:none}
.chips::-webkit-scrollbar{display:none}
.chip{flex:none;border:1px solid var(--line);background:var(--surface);color:var(--ink);padding:7px 13px;border-radius:99px;font:inherit;font-size:13.5px;font-weight:600}
.chip[aria-pressed=true]{background:var(--ink);color:var(--bg);border-color:var(--ink)}
.search{width:100%;padding:11px 14px;border-radius:12px;border:1px solid var(--line);background:var(--surface);color:var(--ink);font:inherit;font-size:16px}
.search:focus{outline:2px solid var(--c0);outline-offset:1px}
.tabs{display:flex;gap:6px;margin-top:9px;align-items:center}
.tab{border:1px solid var(--line);background:var(--surface);color:var(--ink);padding:6px 12px;border-radius:99px;font:inherit;font-size:13px;font-weight:500}
.tab[aria-pressed=true]{background:var(--chip);border-color:var(--mute);font-weight:700}
.sp{flex:1}
.mini{border:0;background:none;color:var(--c0);font:inherit;font-size:13px;font-weight:600;padding:7px 4px}
.legend{display:flex;gap:10px;flex-wrap:wrap;margin-top:8px;font-size:11.5px;color:var(--mute)}
.legend span::before{content:"";display:inline-block;width:9px;height:9px;border-radius:50%;background:var(--k);margin-right:4px}
main{padding:10px 12px 60px;max-width:760px;margin:0 auto}
.row{display:block;width:100%;text-align:left;border:0;background:none;color:inherit;font:inherit;padding:0;cursor:pointer}
.head{position:relative;padding:11px 12px;display:flex;align-items:center;gap:10px;background:color-mix(in srgb,var(--lc) 9%,transparent)}
.nm{flex:1;min-width:0}
.nm b{display:block;font-weight:600;color:var(--lc);overflow-wrap:anywhere}
.nm small{color:var(--mute);font-size:12px}
.w{font-weight:700;font-size:15px}
.chev{width:9px;height:9px;border-right:2.5px solid var(--lc);border-bottom:2.5px solid var(--lc);transform:rotate(-45deg);transition:transform .15s;flex:none;margin-right:2px}
.open>.row .chev{transform:rotate(45deg)}
.bar{position:absolute;left:12px;right:12px;bottom:3px;height:3px;border-radius:2px;background:color-mix(in srgb,var(--lc) 22%,transparent);overflow:hidden}
.bar i{display:block;height:100%;background:var(--lc);border-radius:2px}
.kids{display:none;margin-left:10px;border-left:3px solid var(--lc)}
.open>.kids{display:block}
.n0{--lc:var(--c0)}.n1{--lc:var(--c1)}.n2{--lc:var(--c2)}.n3{--lc:var(--c3)}
.n0{background:var(--surface);border:1px solid var(--line);border-left:5px solid var(--c0);border-radius:14px;margin-bottom:10px;overflow:hidden}
.n0>.kids{margin-left:0;border-left:0}
.n0>.row .nm b{font-size:16.5px}
.stock{display:flex;justify-content:space-between;align-items:center;padding:9px 12px;border-top:1px solid var(--line);font-size:14.5px;background:color-mix(in srgb,var(--c4) 8%,transparent)}
.stock span:first-child{font-weight:600;color:var(--c4);flex:1;min-width:0;overflow-wrap:anywhere}
.stock .w{font-weight:600;font-size:14px;min-width:56px;text-align:right}
.sb{flex:none;width:56px;height:5px;border-radius:3px;margin:0 12px;background:color-mix(in srgb,var(--c4) 22%,transparent);overflow:hidden}
.sb i{display:block;height:100%;border-radius:3px;background:var(--c4)}
.top{display:flex;align-items:center;justify-content:space-between;gap:10px;margin:0 0 8px}
.top h1{margin:0}
.thm{flex:none;border:1px solid var(--line);background:var(--surface);color:var(--ink);font:inherit;font-size:13px;font-weight:600;padding:6px 12px;border-radius:99px;cursor:pointer}
.card{background:var(--surface);border:1px solid var(--line);border-left:5px solid var(--c4);border-radius:14px;padding:11px 13px;margin-bottom:8px;display:flex;gap:12px;align-items:center}
.card .rk{color:var(--mute);width:26px;font-size:13px;flex:none}
.card .t{flex:1;min-width:0}
.card .t b{font-weight:700;color:var(--c4)}
.card .p{color:var(--mute);font-size:12px;overflow-wrap:anywhere}
.card .w{font-size:16px}
.card{position:relative}.card .bar{--lc:var(--c4)}
.empty{color:var(--mute);text-align:center;padding:40px 10px}
.count{color:var(--mute);font-size:12.5px;margin:2px 4px 10px}
.card{cursor:pointer}
.card.lv0{border-left-color:var(--c0)}.card.lv1{border-left-color:var(--c1)}.card.lv2{border-left-color:var(--c2)}.card.lv3{border-left-color:var(--c3)}
.card.lv0 .t b{color:var(--c0)}.card.lv1 .t b{color:var(--c1)}.card.lv2 .t b{color:var(--c2)}.card.lv3 .t b{color:var(--c3)}
.lvl{font-size:11px;color:var(--mute);background:var(--chip);border-radius:99px;padding:1px 8px;margin-left:6px;font-weight:500}
.sech{font-size:13px;font-weight:700;color:var(--mute);margin:14px 4px 8px}
.hit>.row .head{box-shadow:inset 0 0 0 2px var(--lc)}
.stock.hit{box-shadow:inset 0 0 0 2px var(--c4)}
.back{display:block;width:100%;text-align:left;border:1px solid var(--line);background:var(--surface);color:var(--ink);font:inherit;font-size:13.5px;font-weight:600;padding:10px 13px;border-radius:12px;margin-bottom:10px}
.chip.lvc{padding:7px 12px}
.lvc::before{content:"";display:inline-block;width:9px;height:9px;border-radius:50%;background:var(--k);margin-right:6px}
.chips#lvl{margin-top:9px;padding-bottom:4px}
.row2{display:flex;align-items:center;gap:8px;margin-top:2px}
.row2 .count{flex:1;margin:0;font-size:12px;line-height:1.3}
.flat>.n1,.flat>.n2,.flat>.n3{background:var(--surface);border:1px solid var(--line);border-left:5px solid var(--lc);border-radius:14px;margin-bottom:10px;overflow:hidden}
.flat>.n1>.kids,.flat>.n2>.kids,.flat>.n3>.kids{margin-left:0;border-left:0}
.flat>.n1>.row .nm b,.flat>.n2>.row .nm b,.flat>.n3>.row .nm b{font-size:16.5px}
header{position:sticky;top:env(safe-area-inset-top,0px);z-index:5}
@media(max-width:899px){header{box-shadow:0 2px 8px rgba(0,0,0,.15)}}
#chips{display:grid;grid-template-columns:repeat(2,1fr);gap:6px;padding-bottom:8px;overflow:visible}
#chips .chip{text-align:center;padding:9px 8px}
#lvl{display:flex;flex-wrap:wrap;gap:6px;margin-top:9px;padding-bottom:4px;overflow:visible}
#lvl .chip{flex:1 1 30%;text-align:center;padding:8px 3px;font-size:12.5px;white-space:nowrap}
#lvl .lvc::before{margin-right:5px;width:8px;height:8px}
@media(min-width:600px){#chips{grid-template-columns:repeat(4,1fr)}#lvl .chip{flex:1 1 auto}}
.chip[aria-pressed=true]{background:color-mix(in srgb,var(--c0) 22%,transparent);color:var(--ink);border-color:var(--c0)}
.lvc[aria-pressed=true]{background:color-mix(in srgb,var(--k) 24%,transparent);border-color:var(--k)}
#chips{grid-template-columns:repeat(4,1fr);gap:5px;padding-bottom:6px}
#chips .chip{padding:6px 2px;font-size:clamp(10.5px,3.1vw,13px);white-space:nowrap;min-width:0}
#lvl{flex-wrap:nowrap;gap:5px;margin-top:6px;padding-bottom:2px}
#lvl .chip{flex:1 1 auto;min-width:0;padding:6px 3px;font-size:clamp(9.5px,2.9vw,13px);white-space:nowrap;color:var(--k);font-weight:700}
#lvl .lvc::before{display:none}
.chip[aria-pressed=true]{color:var(--ink)}
.lvc[aria-pressed=true]{color:var(--k)}
@media(min-width:600px){#chips{grid-template-columns:repeat(4,1fr)}#lvl .chip{flex:1 1 auto}}
#chips{display:flex;flex-wrap:nowrap;gap:5px}
#chips .chip{flex:1 1 auto}
.f,.ct{display:none}
@media(min-width:900px){
 body{display:grid;grid-template-columns:300px minmax(0,1fr);min-height:100vh;align-items:start}
 header{position:sticky;top:0;height:100vh;overflow-y:auto;border-bottom:0;border-right:1px solid var(--line);padding:28px 20px;background:var(--surface);align-self:start}
 h1{font-size:23px;letter-spacing:-.02em}
 .top{margin:0 0 20px}
 #chips{display:flex;flex-direction:column;gap:6px;padding-bottom:0}
 #chips .chip{flex:none;text-align:left;font-size:14px;padding:10px 14px;border-radius:12px;font-weight:600}
 .s{display:none}.f{display:inline}
 .search{margin:18px 0 18px;background:var(--bg)}
 #lvl{flex-direction:column;gap:6px;margin-top:0;padding-bottom:0}
 #lvl .chip{flex:none;display:flex;align-items:center;text-align:left;font-size:14px;padding:10px 14px;border-radius:12px}
 #lvl .lvc::before{display:inline-block;width:10px;height:10px;margin-right:10px;background:var(--k)}
 .ct{display:inline;margin-left:auto;color:var(--mute);font-weight:600;font-size:13px}
 .row2{margin-top:18px;flex-direction:column;align-items:flex-start;gap:8px}
 .row2 .count{font-size:13px}
 main{max-width:none;margin:0;width:100%;padding:30px 34px 80px;display:grid;grid-template-columns:repeat(auto-fill,minmax(390px,1fr));gap:16px;align-items:start}
 #main>*{margin-bottom:0!important}
 #main>.back,#main>.count,#main>.sech,#main>.empty{grid-column:1/-1}
 .n0,.flat>.n1,.flat>.n2,.flat>.n3,.card{box-shadow:0 1px 3px rgba(0,0,0,.12);transition:transform .15s,box-shadow .15s}
 .card:hover{transform:translateY(-2px);box-shadow:0 6px 18px rgba(0,0,0,.2)}
 .head{cursor:pointer}.head:hover{background:color-mix(in srgb,var(--lc) 15%,transparent)}
 .bar{height:4px}
 .n0>.row .nm b{font-size:17px}
}
mark{background:rgba(255,224,60,var(--hla,.8));color:var(--hlc,#1a1a1a);border-radius:3px;padding:0}
.tgl{display:flex;align-items:center;gap:7px;font-size:12.5px;color:var(--mute);margin:8px 2px 0;cursor:pointer;user-select:none}
.tgl input{width:16px;height:16px;accent-color:var(--c0);margin:0}
.sld{display:flex;align-items:center;gap:8px;font-size:12.5px;color:var(--mute);margin:6px 2px 0}
.sld input{flex:1;min-width:0;accent-color:var(--c0);height:18px;margin:0}
.sld b{width:26px;text-align:right;color:var(--ink);font-weight:600}
.sld.off{opacity:.45}
.hlrow{display:flex;align-items:center;gap:12px;margin:8px 2px 0}
.hlrow .tgl,.hlrow .sld{margin:0}
.hlrow .tgl{flex:none}
.hlrow .sld{flex:1;min-width:0}
</style></head><body>
<header>
<div class="top"><h1>Nifty Sector Map</h1><button class="thm" id="thm" aria-label="Toggle light/dark mode"></button></div>
<div class="chips" id="chips"></div>
<input class="search" id="q" type="search" placeholder="Search stock or sector" autocomplete="off" aria-label="Search stocks">
<div class="hlrow"><label class="tgl"><input type="checkbox" id="hlt" checked> Highlight</label><label class="sld" title="Highlight transparency"><input type="range" id="hlr" min="0" max="100" step="5" value="90" aria-label="Highlight transparency"><b id="hlv">90</b></label></div>
<div class="chips" id="lvl" aria-label="Start from level"></div>
<div class="row2"><div class="count" id="sub"></div><button class="mini" id="exp">Expand all</button><button class="mini" id="coll">Collapse all</button></div>
</header>
<main id="main"></main>
<script>
const DATASETS=/*DATA*/;
const $=s=>document.querySelector(s);
const LV=['Macro sector','Sector','Industry','Basic industry'];
let hlOn=true;try{hlOn=localStorage.getItem('hlOn')!=='0'}catch(e){}
let hlT=20;try{const v=parseInt(localStorage.getItem('hlT'));if(v>=0&&v<=100)hlT=v}catch(e){}
let lvl=0,cur=Object.keys(DATASETS)[0],DATA,flat,nodes,navTarget=null;
const fmt=x=>(+x).toFixed(2)+'%';
function countStocks(n){return n.c?n.c.reduce((a,x)=>a+countStocks(x),0):1}
function load(name){
  cur=name;DATA=DATASETS[name].tree;flat=[];nodes=[];
  (function walk(list,path,d){list.forEach(n=>{nodes.push({n:n.n,w:n.w,lvl:d,p:path,cnt:countStocks(n),node:n});
    if(n.c[0]&&!n.c[0].c){n.c.forEach(k=>flat.push({n:k.n,w:k.w,p:path.concat(n.n)}))}else walk(n.c,path.concat(n.n),d+1)})})(DATA,[],0);
  flat.sort((a,b)=>b.w-a.w);
  document.querySelectorAll('#chips .chip').forEach(c=>c.setAttribute('aria-pressed',c.dataset.name===name));
  render();
}
function treeNode(n,depth,maxW,ctx){
  const el=document.createElement('div');el.className='n'+depth;
  const leafParent=n.c.length&&!n.c[0].c;
  const btn=document.createElement('button');btn.className='row';
  btn.innerHTML=`<div class="head"><span class="chev"></span><span class="nm"><b></b><small></small></span><span class="w">${fmt(n.w)}</span><span class="bar"><i style="width:${Math.min(100,n.w/maxW*100)}%"></i></span></div>`;
  btn.querySelector('b').textContent=n.n;btn.querySelector('small').textContent=(ctx?ctx+' · ':'')+countStocks(n)+' stocks';btn.setAttribute('aria-expanded','false');
  const kids=document.createElement('div');kids.className='kids';el.append(btn,kids);
  let built=false;
  btn.onclick=()=>{
    if(!built){built=true;
      if(leafParent){const mw=Math.max(...n.c.map(x=>x.w))||1;n.c.forEach(k=>{const s=document.createElement('div');s.className='stock';s.innerHTML='<span></span><span class="sb"><i></i></span><span class="w"></span>';s.firstChild.textContent=k.n;s.lastChild.textContent=fmt(k.w);s.querySelector('.sb i').style.width=Math.max(3,k.w/mw*100)+'%';kids.append(s)})}
      else{const m=Math.max(...n.c.map(x=>x.w));n.c.forEach(c=>kids.append(treeNode(c,depth+1,m)))}}
    const o=el.classList.toggle('open');btn.setAttribute('aria-expanded',o)};
  return el;
}
function renderTree(){const m=$('#main');m.innerHTML='';const mx=Math.max(...DATA.map(x=>x.w));DATA.forEach(n=>m.append(treeNode(n,0,mx)))}
const rowOf=el=>el.querySelector(':scope > .row');
function openAll(el){
  if(!el.classList.contains('open'))rowOf(el).click();
  el.querySelectorAll(':scope > .kids > [class^="n"]').forEach(openAll);
}
/* jump to a sector/stock inside the tree. The search text stays in the box,
   so switching Nifty 50 / 500 / Total Market / FNO re-applies the same place
   until the search box is cleared. */
function go(path,stock,all){
  navTarget={path,stock,all};
  lvl=0;document.querySelectorAll('.lvc').forEach(c=>c.setAttribute('aria-pressed',+c.dataset.k===0));
  render();
}
function applyNav(){
  const {path,stock,all}=navTarget;
  const m=$('#main');m.className='';renderTree();
  let box=m,el=null;
  for(const name of path){
    el=[...box.children].find(c=>{const b=c.querySelector(':scope > .row b');return b&&b.textContent===name});
    if(!el)return false;
    if(!el.classList.contains('open'))rowOf(el).click();
    box=el.querySelector(':scope > .kids');
  }
  let target=el;
  if(stock)target=[...box.children].find(c=>c.classList.contains('stock')&&c.firstChild.textContent===stock);
  else if(all)openAll(el);
  if(!target)return false;
  const q=$('#q').value.trim();
  const b=document.createElement('button');b.className='back';b.textContent='‹ Back to results for "'+q+'"';
  b.onclick=()=>{navTarget=null;render();window.scrollTo(0,0)};m.prepend(b);
  target.classList.add('hit');setTimeout(()=>target.scrollIntoView({block:'center',behavior:'smooth'}),50);
  return true;
}
function hl(el,text,q){
  el.textContent='';
  if(!q){el.textContent=text;return}
  const lo=text.toLowerCase();let i=0;
  for(;;){const j=lo.indexOf(q,i);if(j<0){el.append(text.slice(i));break}
    el.append(text.slice(i,j));const m=document.createElement('mark');m.textContent=text.slice(j,j+q.length);el.append(m);i=j+q.length}}
function stockCard(s,i,rank,q){
  const d=document.createElement('div');d.className='card';
  d.innerHTML='<span class="rk"></span><span class="t"><b></b><div class="p"></div></span><span class="w"></span><span class="bar"><i></i></span>';
  d.querySelector('.bar i').style.width=Math.max(1,s.w/flat[0].w*100)+'%';
  d.querySelector('.rk').textContent=rank?i+1:'';hl(d.querySelector('b'),s.n,q);
  hl(d.querySelector('.p'),s.p.join(' › '),q);d.querySelector('.w').textContent=fmt(s.w);
  d.onclick=()=>go(s.p,s.n,false);return d}
function nodeCard(x,q){
  const d=document.createElement('div');d.className='card lv'+x.lvl;
  d.innerHTML='<span class="t"><b></b><span class="lvl"></span><div class="p"></div></span><span class="w"></span>';
  hl(d.querySelector('b'),x.n,q);d.querySelector('.lvl').textContent=LV[x.lvl];
  {const pe=d.querySelector('.p');hl(pe,x.p.length?x.p.join(' › ')+' · ':'',q);pe.append(x.cnt+' stocks')}
  d.querySelector('.w').textContent=fmt(x.w);
  d.onclick=()=>go(x.p.concat(x.n),null,x.cnt<=80);return d}
function head(t){const h=document.createElement('div');h.className='sech';h.textContent=t;return h}
function renderSearch(q){
  const m=$('#main');m.innerHTML='';const hq=hlOn?q:'';
  const ns=nodes.filter(x=>x.n.toLowerCase().includes(q)).sort((a,b)=>b.lvl-a.lvl||b.w-a.w).slice(0,40);
  const ss=flat.filter(s=>s.n.toLowerCase().includes(q));
  if(!ns.length&&!ss.length){m.innerHTML='<div class="empty">No stock or sector matches. Try a shorter name.</div>';return}
  if(ns.length){m.append(head('Sectors & industries ('+ns.length+') – tap to open'));ns.forEach(x=>m.append(nodeCard(x,hq)))}
  if(ss.length){m.append(head('Stocks ('+ss.length+')'+(ss.length>60?' – top 60':'')+' – tap to find in sector'));ss.slice(0,60).forEach(s=>m.append(stockCard(s,0,false,hq)))}
}
function renderTop(){
  const m=$('#main');m.innerHTML='';m.className='';
  const c=document.createElement('div');c.className='count';c.textContent=flat.length+' stocks, highest weight first · tap one to find it in its sector';c.style.margin='2px 4px 10px';m.append(c);
  flat.forEach((s,i)=>m.append(stockCard(s,i,true)))}
function renderLevel(k){
  const m=$('#main');m.innerHTML='';m.className='flat';
  const list=nodes.filter(x=>x.lvl===k).sort((a,b)=>b.w-a.w);
  const mx=list.length?list[0].w:1;
  list.forEach(x=>m.append(treeNode(x.node,k,mx,x.p[x.p.length-1])));
}
function updateSub(){
  const L=['macro sectors','sectors','industries','basic industries','stocks'];
  const n=lvl===4?flat.length:nodes.filter(x=>x.lvl===lvl).length;
  document.querySelectorAll('.lvc').forEach(c=>{const k=+c.dataset.k;c.querySelector('.ct').textContent=k===4?flat.length:nodes.filter(x=>x.lvl===k).length});
  const s=$('#sub');s.textContent='';
  const b=document.createElement('b');b.textContent=n+' '+L[lvl];b.style.color='var(--c'+lvl+')';b.style.fontSize='14px';
  s.append(b,lvl===4?'':' · '+flat.length+' stocks')}
function render(){
  updateSub();
  const q=$('#q').value.trim().toLowerCase();
  $('#coll').style.visibility=$('#exp').style.visibility=(lvl<4&&!q)?'visible':'hidden';
  if(q&&navTarget){if(!applyNav()){navTarget=null;$('#main').className='';renderSearch(q)}}
  else if(q){$('#main').className='';renderSearch(q)}
  else if(lvl===4)renderTop();
  else if(lvl===0){$('#main').className='';renderTree()}
  else renderLevel(lvl)}
function setLvl(k){lvl=k;document.querySelectorAll('.lvc').forEach(c=>c.setAttribute('aria-pressed',+c.dataset.k===k));render()}
const names=Object.keys(DATASETS);
if(names.length>1){names.forEach(n=>{const b=document.createElement('button');b.className='chip';b.dataset.name=n;b.innerHTML='<span class="s"></span><span class="f"></span>';b.children[0].textContent=n.replace('Nifty Total Market','Total Market').replace('FNO Stocks','FNO');b.children[1].textContent=n;b.onclick=()=>load(n);$('#chips').append(b)})}else $('#chips').remove();
['Macro','Sector','Industry','Basic ind.','Stock'].forEach((n,k)=>{const b=document.createElement('button');b.className='chip lvc';b.innerHTML='<span class="s"></span><span class="f"></span><span class="ct"></span>';b.children[0].textContent=n;b.children[1].textContent=['Macro sector','Sector','Industry','Basic industry','Stock'][k];b.dataset.k=k;b.style.setProperty('--k','var(--c'+k+')');b.setAttribute('aria-pressed',k===0);b.onclick=()=>{navTarget=null;setLvl(k)};$('#lvl').append(b)});
function applyHl(){const a=1-hlT/100;const r=document.documentElement.style;r.setProperty('--hla',a.toFixed(2));r.setProperty('--hlc',a>=.5?'#1a1a1a':'currentColor');$('#hlv').textContent=hlT;$('#hlr').value=hlT;$('.sld').classList.toggle('off',!hlOn)}
$('#hlr').oninput=e=>{hlT=+e.target.value;try{localStorage.setItem('hlT',hlT)}catch(x){}applyHl()};
$('#hlt').checked=hlOn;$('#hlt').onchange=e=>{hlOn=e.target.checked;try{localStorage.setItem('hlOn',hlOn?'1':'0')}catch(x){}applyHl();render()};
$('#q').addEventListener('input',()=>{navTarget=null;render()});$('#coll').onclick=render;
$('#exp').onclick=()=>{[...$('#main').children].filter(c=>/^n\d/.test(c.className)).forEach(openAll)};
applyHl();
/* light / dark toggle (remembers choice; default = phone setting) */
const mq=window.matchMedia('(prefers-color-scheme: dark)');
let theme=null;try{theme=localStorage.getItem('theme')}catch(e){}
const isDark=()=>theme?theme==='dark':mq.matches;
function applyTheme(){const d=isDark();document.documentElement.setAttribute('data-theme',d?'dark':'light');$('#thm').textContent=d?'☀ Light':'🌙 Dark'}
$('#thm').onclick=()=>{theme=isDark()?'light':'dark';try{localStorage.setItem('theme',theme)}catch(e){}applyTheme()};
mq.addEventListener&&mq.addEventListener('change',()=>{if(!theme)applyTheme()});
applyTheme();
load(cur);
</script></body></html>
'''

if __name__ == "__main__":
    main()
