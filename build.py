"""Download the song workbook from OneDrive and build dist/index.html.

Usage: SONGS_URL="<onedrive share link>" python build.py
       python build.py path/to/songs.xlsx      (use a local file instead)
"""
import datetime as dt, http.cookiejar, io, json, os, sys, urllib.request
import openpyxl

UA = "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/120 Safari/537.36"

def fetch(url):
    jar = http.cookiejar.CookieJar()
    op = urllib.request.build_opener(urllib.request.HTTPCookieProcessor(jar))
    op.addheaders = [("User-Agent", UA)]
    op.open(url).read()  # visit the share page first so SharePoint sets its cookies
    sep = "&" if "?" in url else "?"
    data = op.open(url + sep + "download=1").read()
    if data[:2] != b"PK":
        raise SystemExit("Download did not return an Excel file - is the link still 'Anyone can view'?")
    return data

def as_date(v):
    return v.date() if isinstance(v, dt.datetime) else v if isinstance(v, dt.date) else None

def main():
    src = sys.argv[1] if len(sys.argv) > 1 else None
    raw = open(src, "rb").read() if src else fetch(os.environ["SONGS_URL"])
    wb = openpyxl.load_workbook(io.BytesIO(raw), data_only=True)

    key = lambda s: " ".join(str(s).split()).lower()
    songs = {}  # key -> display name
    for row in wb["SongList"].iter_rows(min_row=2, values_only=True):
        if row[0] and str(row[0]).strip():
            songs[key(row[0])] = " ".join(str(row[0]).split())

    plays = {}  # key -> list of dates
    for d, s in wb["SongHistory"].iter_rows(min_row=2, values_only=True):
        d = as_date(d)
        if d and s:
            plays.setdefault(key(s), []).append(d)
            songs.setdefault(key(s), " ".join(str(s).split()))

    out = []
    for k, name in songs.items():
        ds = sorted(plays.get(k, []))
        out.append({"n": name, "l": ds[-1].isoformat() if ds else None, "c": len(ds)})
    out.sort(key=lambda r: r["n"].lower())

    html = open("template.html", encoding="utf-8").read()
    html = html.replace("/*DATA*/[]", json.dumps(out, ensure_ascii=False))
    html = html.replace("{{UPDATED}}", dt.datetime.now(dt.timezone.utc).strftime("%Y-%m-%d %H:%M UTC"))
    os.makedirs("dist", exist_ok=True)
    open("dist/index.html", "w", encoding="utf-8").write(html)
    print(f"Built {len(out)} songs ({sum(1 for r in out if r['l'])} played)")

main()
