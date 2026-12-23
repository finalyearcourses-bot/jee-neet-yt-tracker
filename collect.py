#!/usr/bin/env python3
"""Daily snapshot of public YouTube stats. Standard library only.

Key: set YOUTUBE_API_KEY (sent as a header, never in the URL). If it is unset,
the request is sent as is, for setups where a proxy adds the header.
"""
import csv, json, os, re, sys, urllib.error, urllib.parse, urllib.request
from datetime import datetime, timedelta, timezone
from pathlib import Path

ROOT = Path(__file__).parent
DATA = ROOT / "data"
API = "https://www.googleapis.com/youtube/v3/"
IST = timezone(timedelta(hours=5, minutes=30))
WINDOW_DAYS = 90  # videos kept one by one
MONTHS = 13       # calendar months summarised in monthly.csv, current one included
SHORT_MAX_SECONDS = 180  # the API has no Shorts flag, so length is the proxy

DAILY = ["date", "handle", "name", "exam", "brand", "yt_title", "subscribers", "views", "videos"]
VIDEO = ["handle", "video_id", "title", "published", "type", "seconds", "views", "likes", "comments"]

MONTHLY = ["handle", "month", "uploads", "long", "short", "live", "views", "likes"]


def months_back(now, n):
    """Midnight IST on the 1st of the month n months before now."""
    y, m = divmod(now.year * 12 + now.month - 1 - n, 12)
    return datetime(y, m + 1, 1, tzinfo=IST)


def monthly_rows(videos):
    out = {}
    for v in videos:
        month = datetime.fromisoformat(v["published"].replace("Z", "+00:00")).astimezone(IST).strftime("%Y-%m")
        r = out.setdefault((v["handle"], month), dict(handle=v["handle"], month=month, uploads=0, long=0, short=0, live=0, views=0, likes=0))
        r["uploads"] += 1
        r[v["type"].lower()] += 1
        r["views"] += int(v["views"] or 0)
        r["likes"] += int(v["likes"] or 0)
    return [out[k] for k in sorted(out)]


def get(resource, **params):
    req = urllib.request.Request(API + resource + "?" + urllib.parse.urlencode(params))
    if os.environ.get("YOUTUBE_API_KEY"):
        req.add_header("x-goog-api-key", os.environ["YOUTUBE_API_KEY"])
    try:
        with urllib.request.urlopen(req, timeout=60) as r:
            return json.load(r)
    except urllib.error.HTTPError as e:
        if e.code == 404 and resource == "playlistItems":
            return {"items": []}  # channel with no public uploads
        sys.exit(f"YouTube API {e.code} on {resource}: {e.read().decode(errors='replace')[:400]}")


def seconds(iso):
    m = re.fullmatch(r"P(?:(\d+)D)?(?:T(?:(\d+)H)?(?:(\d+)M)?(?:(\d+)S)?)?", iso or "")
    if not m:
        return 0
    d, h, mi, s = (int(x or 0) for x in m.groups())
    return d * 86400 + h * 3600 + mi * 60 + s


def kind(video):
    if "liveStreamingDetails" in video:
        return "Live"  # includes premieres
    return "Short" if 0 < seconds(video["contentDetails"].get("duration")) <= SHORT_MAX_SECONDS else "Long"


def recent_ids(playlist, cutoff):
    ids, token = [], ""
    while True:
        page = get("playlistItems", part="contentDetails", playlistId=playlist, maxResults=50, pageToken=token)
        fresh = [i["contentDetails"]["videoId"] for i in page.get("items", [])
                 if i["contentDetails"].get("videoPublishedAt", "") >= cutoff]
        ids += fresh
        token = page.get("nextPageToken")
        if not token or not fresh:
            return ids


def write(path, fields, rows):
    with open(path, "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=fields)
        w.writeheader()
        w.writerows(rows)


def main():
    now = datetime.now(timezone.utc)
    today = now.astimezone(IST).date().isoformat()
    recent = (now - timedelta(days=WINDOW_DAYS)).strftime("%Y-%m-%dT%H:%M:%SZ")
    cutoff = months_back(now.astimezone(IST), MONTHS - 1).astimezone(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    with open(ROOT / "channels.csv", encoding="utf-8") as f:
        channels = list(csv.DictReader(f))
    daily, videos, missing = [], [], []
    for c in channels:
        found = get("channels", part="snippet,statistics,contentDetails", **({"id": c["handle"]} if c["handle"].startswith("UC") else {"forHandle": c["handle"]})).get("items")
        if not found:
            missing.append(c["handle"])
            continue
        ch, st = found[0], found[0]["statistics"]
        if int(st.get("subscriberCount") or 0) < 1000 and not st.get("hiddenSubscriberCount"):
            # A near-empty channel is almost always someone else holding a look-alike handle.
            missing.append(c["handle"])
            continue
        c["name"] = c["name"] or ch["snippet"]["title"].strip()
        daily.append({**c, "date": today, "yt_title": ch["snippet"]["title"],
                      "subscribers": "" if st.get("hiddenSubscriberCount") else st.get("subscriberCount", ""),
                      "views": st.get("viewCount", 0), "videos": st.get("videoCount", 0)})
        ids = recent_ids(ch["contentDetails"]["relatedPlaylists"]["uploads"], cutoff)
        for i in range(0, len(ids), 50):
            for v in get("videos", part="snippet,statistics,contentDetails,liveStreamingDetails",
                         id=",".join(ids[i:i + 50])).get("items", []):
                s = v.get("statistics", {})
                videos.append({"handle": c["handle"], "video_id": v["id"], "title": v["snippet"]["title"],
                               "published": v["snippet"]["publishedAt"], "type": kind(v),
                               "seconds": seconds(v["contentDetails"].get("duration")),
                               "views": s.get("viewCount", ""), "likes": s.get("likeCount", ""),
                               "comments": s.get("commentCount", "")})
        print(f"{c['handle']:28} -> {ch['snippet']['title']!r}, {st.get('subscriberCount')} subs, {len(ids)} videos in {MONTHS} months")
    if not daily:
        sys.exit("No channel resolved; nothing written.")

    DATA.mkdir(exist_ok=True)
    history = DATA / "channel_daily.csv"
    old = []
    if history.exists():
        with open(history, encoding="utf-8") as f:
            old = [r for r in csv.DictReader(f) if r["date"] != today]  # re-runs replace today
    write(history, DAILY, old + daily)
    write(DATA / "videos.csv", VIDEO, [v for v in videos if v["published"] >= recent])
    write(DATA / "monthly.csv", MONTHLY, monthly_rows(videos))
    if missing:
        print("NOT FOUND (fix the handle in channels.csv): " + ", ".join(missing))


if __name__ == "__main__":
    main()
