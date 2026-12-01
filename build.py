"""Download the song workbook from OneDrive and build dist/index.html.

Usage: SONGS_URL="<onedrive share link>" python build.py
       python build.py path/to/songs.xlsx      (use a local file instead)
"""
import datetime as dt, http.cookiejar, io, json, os, sys, time, urllib.error, urllib.request
import openpyxl

UA = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/120 Safari/537.36"

def fetch_once(url):
    jar = http.cookiejar.CookieJar()
    op = urllib.request.build_opener(urllib.request.HTTPCookieProcessor(jar))
    op.addheaders = [("User-Agent", UA)]
    op.open(url).read()  # visit the share page first so SharePoint sets its cookies
    sep = "&" if "?" in url else "?"
    data = op.open(url + sep + "download=1").read()
    if data[:2] != b"PK":
        raise SystemExit("Download did not return an Excel file - is the link still 'Anyone can view'?")
    return data

def fetch(url, tries=5):
    """SharePoint occasionally answers 503/429; retry with a growing pause."""
    for i in range(tries):
        try:
            return fetch_once(url)
        except (urllib.error.URLError, OSError) as e:
            if i == tries - 1:
                raise
            wait = 20 * (i + 1)
            print(f"Download failed ({e}); retrying in {wait}s", flush=True)
            time.sleep(wait)

def as_date(v):
    return v.date() if isinstance(v, dt.datetime) else v if isinstance(v, dt.date) else None

def main():
    src = sys.argv[1] if len(sys.argv) > 1 else None
    raw = open(src, "rb").read() if src else fetch(os.environ["SONGS_URL"])
    wb = openpyxl.load_workbook(io.BytesIO(raw), data_only=True)

    key = lambda s: " ".join(str(s).split()).lower()
    clean = lambda s: " ".join(str(s).split())
    # Groups are heading rows inside SongList: a name in column A with nothing in column B
    # (song rows have a Last Played formula there). The first group is the title in A1.
    wf = openpyxl.load_workbook(io.BytesIO(raw))["SongList"]
    songs, groups, group_order = {}, {}, []
    group = clean(wf["A1"].value)
    group_order.append(group)
    for a, bcell in wf.iter_rows(min_row=2, max_col=2, values_only=True):
        if not (a and str(a).strip()):
            continue
        if bcell is None:           # heading row -> new group
            group = clean(a)
            if group not in group_order:
                group_order.append(group)
            continue
        songs[key(a)] = clean(a)
        groups.setdefault(key(a), [])
        if group not in groups[key(a)]:
            groups[key(a)].append(group)

    plays = {}  # key -> list of dates
    for d, s in wb["SongHistory"].iter_rows(min_row=2, values_only=True):
        d = as_date(d)
        if d and s:
            plays.setdefault(key(s), []).append(d)
            songs.setdefault(key(s), " ".join(str(s).split()))

    out = []
    for k, name in songs.items():
        ds = sorted(plays.get(k, []))
        out.append({"n": name, "l": ds[-1].isoformat() if ds else None, "c": len(ds), "g": groups.get(k, [])})
    out.sort(key=lambda r: r["n"].lower())

    html = open("template.html", encoding="utf-8").read()
    html = html.replace("/*DATA*/[]", json.dumps(out, ensure_ascii=False))
    html = html.replace("/*GROUPS*/[]", json.dumps(group_order, ensure_ascii=False))
    html = html.replace("{{UPDATED}}", dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%d %H:%M UTC"))
    os.makedirs("dist", exist_ok=True)
    open("dist/index.html", "w", encoding="utf-8").write(html)
    print(f"Built {len(out)} songs ({sum(1 for r in out if r['l'])} played)")

main()
