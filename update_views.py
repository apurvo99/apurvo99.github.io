import os
import re
import requests
import openpyxl

import glob

xlsx_files = sorted(glob.glob("*.xlsx"))
if not xlsx_files:
    raise FileNotFoundError("No .xlsx file found in repository root.")
EXCEL_FILE = xlsx_files[0]
print(f"Using Excel file: {EXCEL_FILE}")
YT_API_KEY = os.environ.get("YOUTUBE_API_KEY", "").strip()
FB_TOKEN = os.environ.get("FB_ACCESS_TOKEN", "").strip()


def extract_yt_id(url):
    if not url or not isinstance(url, str):
        return None
    patterns = [
        r"youtu\.be/([a-zA-Z0-9_-]{11})",
        r"youtube\.com/watch\?v=([a-zA-Z0-9_-]{11})",
        r"youtube\.com/shorts/([a-zA-Z0-9_-]{11})",
        r"[?&]v=([a-zA-Z0-9_-]{11})",
    ]
    for pattern in patterns:
        match = re.search(pattern, url)
        if match:
            return match.group(1)
    return None


def fetch_yt_views_batch(video_ids):
    views = {}
    if not YT_API_KEY or not video_ids:
        return views
    unique_ids = list(set(video_ids))
    for i in range(0, len(unique_ids), 50):
        chunk = ",".join(unique_ids[i : i + 50])
        resp = requests.get(
            "https://www.googleapis.com/youtube/v3/videos",
            params={"part": "statistics", "id": chunk, "key": YT_API_KEY},
            timeout=20,
        )
        if resp.ok:
            for item in resp.json().get("items", []):
                views[item["id"]] = int(item["statistics"].get("viewCount", 0))
        else:
            print(f"YouTube API warning ({resp.status_code}): {resp.text[:200]}")
    return views


def extract_fb_video_id(url):
    if not url or not isinstance(url, str):
        return None
    patterns = [
        r"facebook\.com/reel/(\d+)",
        r"facebook\.com/watch/\?v=(\d+)",
        r"facebook\.com/.*/videos/(\d+)",
        r"[?&]v=(\d+)",
    ]
    for pattern in patterns:
        match = re.search(pattern, url)
        if match:
            return match.group(1)
    return None


def fetch_fb_views(url):
    if not FB_TOKEN or not url:
        return None
    vid = extract_fb_video_id(url)
    if not vid:
        return None
    try:
        resp = requests.get(
            f"https://graph.facebook.com/v21.0/{vid}",
            params={"fields": "views", "access_token": FB_TOKEN},
            timeout=20,
        )
        if resp.ok:
            data = resp.json()
            if "views" in data:
                return int(data["views"])
    except Exception as exc:
        print(f"Facebook API error for {vid}: {exc}")
    return None


def main():
    wb = openpyxl.load_workbook(EXCEL_FILE)

    yt_targets = []
    fb_targets = []

    for name in wb.sheetnames:
        if name == "Summary":
            continue
        ws = wb[name]
        for row_idx in range(6, ws.max_row + 1):
            fb_link = ws.cell(row_idx, 5).value  # Column E: Facebook Link
            yt_link = ws.cell(row_idx, 6).value  # Column F: YouTube Link

            yt_id = extract_yt_id(yt_link)
            if yt_id:
                yt_targets.append((name, row_idx, yt_id))

            if fb_link and isinstance(fb_link, str) and "facebook.com" in fb_link:
                fb_targets.append((name, row_idx, fb_link.strip()))

    yt_view_map = fetch_yt_views_batch([t[2] for t in yt_targets])
    yt_updated = 0
    for sheet_name, row_idx, vid in yt_targets:
        if vid in yt_view_map:
            wb[sheet_name].cell(row_idx, 8).value = yt_view_map[vid]  # Column H: YT Views
            yt_updated += 1

    fb_updated = 0
    for sheet_name, row_idx, url in fb_targets:
        views = fetch_fb_views(url)
        if views is not None:
            wb[sheet_name].cell(row_idx, 7).value = views  # Column G: FB Views
            fb_updated += 1

    wb.save(EXCEL_FILE)
    print(f"Done! Updated YT Views: {yt_updated}, FB Views: {fb_updated}")


if __name__ == "__main__":
    main()
