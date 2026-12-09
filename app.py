"""
House Leaderboard server: serves the page, handles the admin side so the
password never has to be inside the page, reads the chef's menu sheet and
keeps the short videos the totem plays between leaderboard screens.

    pip3 install -r requirements.txt
    ADMIN_PASSWORD='your-password' python3 app.py

then open http://localhost:8000 (phones on the same Wi-Fi can use
this computer's IP address instead of localhost).
"""
import datetime as dt
import hmac
import json
import math
import mmap
import os
import re
import secrets
import tempfile
import time
import urllib.request
import zipfile
from pathlib import Path
from zoneinfo import ZoneInfo, ZoneInfoNotFoundError

from flask import Flask, jsonify, request, send_from_directory, session
from openpyxl import load_workbook

BASE = Path(__file__).resolve().parent
MENU_FILE = Path(os.environ.get("MENU_FILE", BASE / "menu.xlsx"))
MAX_UPLOAD = 2 * 1024 * 1024
MAX_UNZIPPED = 30 * 1024 * 1024
VIDEO_DIR = Path(os.environ.get("VIDEO_DIR", BASE / "videos"))
VIDEO_INDEX = VIDEO_DIR / "videos.json"
MAX_VIDEO = 50 * 1024 * 1024
# the free PythonAnywhere plan has 512 MB in all, so leave room for everything else
MAX_VIDEO_TOTAL = 300 * 1024 * 1024
MAX_VIDEO_SECONDS = 30
VIDEO_TYPES = (".mp4", ".mov", ".m4v")
# the host's clock is usually UTC, so "today" has to be worked out for the school
MENU_TIMEZONE = os.environ.get("MENU_TIMEZONE", "Europe/Rome")
MONTHS = ["january", "february", "march", "april", "may", "june", "july",
          "august", "september", "october", "november", "december"]
HOUSES = {"acrobats", "quicksilver", "druids", "bravehearts"}
DB_URL = os.environ.get("FIREBASE_DB_URL", "https://housesproject-cb92e-default-rtdb.europe-west1.firebasedatabase.app")
# a database secret, only needed once the Firebase rules stop allowing public writes
DB_AUTH = os.environ.get("FIREBASE_AUTH", "")
ADMIN_PASSWORD = os.environ.get("ADMIN_PASSWORD", "")

if not ADMIN_PASSWORD:
    raise SystemExit("Set ADMIN_PASSWORD first, e.g.  ADMIN_PASSWORD='your-password' python3 app.py")

# 5 wrong passwords from the same address locks it out for a minute
MAX_TRIES = 5
LOCKOUT_SECONDS = 60
failed_logins = {}

# static_folder=None so Flask can't serve app.py or anything else by accident
app = Flask(__name__, static_folder=None)
app.secret_key = os.environ.get("SECRET_KEY") or secrets.token_hex(32)
app.config["SESSION_COOKIE_SAMESITE"] = "Lax"
# big enough for a video plus the form around it; the menu route checks its own 2 MB
app.config["MAX_CONTENT_LENGTH"] = MAX_VIDEO + 1024 * 1024


@app.get("/")
@app.get("/house-leaderboard-portal.html")
def page():
    return send_from_directory(BASE, "house-leaderboard-portal.html")


@app.get("/project/<path:name>")
def images(name):
    return send_from_directory(BASE / "project", name)


@app.post("/api/login")
def login():
    ip = request.remote_addr
    count, since = failed_logins.get(ip, (0, 0))
    if count >= MAX_TRIES and time.time() - since < LOCKOUT_SECONDS:
        return jsonify(error="too many tries"), 429

    password = (request.get_json(silent=True) or {}).get("password", "")
    if not isinstance(password, str) or not hmac.compare_digest(password.encode(), ADMIN_PASSWORD.encode()):
        if time.time() - since >= LOCKOUT_SECONDS:
            count, since = 0, time.time()
        failed_logins[ip] = (count + 1, since)
        return jsonify(error="wrong password"), 401

    failed_logins.pop(ip, None)
    session["admin"] = True
    return jsonify(ok=True)


@app.post("/api/scores")
def save_scores():
    if not session.get("admin"):
        return jsonify(error="not signed in"), 401
    data = request.get_json(silent=True)
    if not valid_scores(data):
        return jsonify(error="bad data"), 400

    url = f"{DB_URL}/houseScores.json"
    if DB_AUTH:
        url += "?auth=" + DB_AUTH
    req = urllib.request.Request(url, data=json.dumps(data).encode(), method="PUT",
                                 headers={"Content-Type": "application/json"})
    try:
        urllib.request.urlopen(req, timeout=10).close()
    except OSError as err:
        app.logger.error("Firebase write failed: %s", err)
        return jsonify(error="could not reach the database"), 502
    return jsonify(ok=True)


def valid_scores(data):
    # same shape the page reads: {house: {score, note}} for all four houses
    if not isinstance(data, dict) or set(data) != HOUSES:
        return False
    for house in data.values():
        if not isinstance(house, dict) or set(house) != {"score", "note"}:
            return False
        score, note = house["score"], house["note"]
        # bool is a subclass of int in python, so rule it out first
        if isinstance(score, bool) or not isinstance(score, (int, float)) or not math.isfinite(score):
            return False
        if not isinstance(note, str) or len(note) > 200:
            return False
    return True


def today():
    try:
        zone = ZoneInfo(MENU_TIMEZONE)
    except ZoneInfoNotFoundError:
        zone = None
    return dt.datetime.now(zone).date()


def cell_date(value):
    # the chef's dates may be real excel dates or just text like 19/10/26
    if isinstance(value, dt.datetime):
        return value.date()
    if isinstance(value, dt.date):
        return value
    if isinstance(value, str):
        text = value.strip()
        for fmt in ("%d/%m/%y", "%d/%m/%Y", "%d-%m-%y", "%d-%m-%Y", "%d.%m.%y", "%d.%m.%Y"):
            try:
                return dt.datetime.strptime(text, fmt).date()
            except ValueError:
                pass
    return None


def clean(value):
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    return " ".join(str(value).split())[:200]


def sheets_for(workbook, day):
    # tabs named for the month come first, but any tab is checked in the end
    month = MONTHS[day.month - 1]
    named = [ws for ws in workbook.worksheets if re.search(r"\b" + month[:3], ws.title.lower())]
    return named + [ws for ws in workbook.worksheets if ws not in named]


# column headings that don't say anything about the dish
GENERIC_HEADINGS = {"menu", "menus", "dish", "dishes", "item", "items", "date", "day", "today"}


def heading_for(header, i):
    text = header[i] if i < len(header) else ""
    return "" if text.lower() in GENERIC_HEADINGS else text


def menu_from_sheet(ws, day):
    # None if the date isn't on this tab, otherwise (heading, dish) pairs from
    # that row plus any rows under it that have no date of their own.
    # the heading comes from the column title, like Starter or Main
    ws.reset_dimensions()
    header = []
    seen_date = False
    items = None
    for row in ws.iter_rows(values_only=True):
        first = row[0] if row else None
        when = cell_date(first)
        cells = [clean(v) for v in row[1:]]
        if items is None:
            if when is None and not seen_date:
                if any(cells):
                    header = cells
                continue
            seen_date = True
            if when == day:
                items = [(heading_for(header, i), c) for i, c in enumerate(cells) if c]
            continue
        if clean(first) or not any(cells):
            break
        items += [("", c) for c in cells if c]
    return items


def read_menu(path, day):
    workbook = load_workbook(path, read_only=True, data_only=True)
    try:
        for ws in sheets_for(workbook, day):
            items = menu_from_sheet(ws, day)
            if items is not None:
                return items[:30]
    finally:
        workbook.close()
    return None


def check_workbook(path):
    # raises ValueError with something the admin can act on
    if not zipfile.is_zipfile(path):
        raise ValueError("That isn't an Excel .xlsx file. In Excel, use Save As and pick .xlsx.")
    with zipfile.ZipFile(path) as archive:
        if sum(info.file_size for info in archive.infolist()) > MAX_UNZIPPED:
            raise ValueError("That file is far too big to be a menu sheet.")
    try:
        workbook = load_workbook(path, read_only=True, data_only=True)
    except Exception:
        raise ValueError("Couldn't open that file. Save it again as .xlsx and try again.")
    try:
        dates = 0
        for ws in workbook.worksheets:
            ws.reset_dimensions()
            for row in ws.iter_rows(min_col=1, max_col=1, values_only=True):
                if row and cell_date(row[0]):
                    dates += 1
    finally:
        workbook.close()
    if not dates:
        raise ValueError("No dates found in the first column of any tab, so the current menu was kept.")


menu_cache = {}


def menu_today():
    day = today()
    result = {"date": day.isoformat(), "items": []}
    if not MENU_FILE.exists():
        return {**result, "status": "no_file"}
    stat = MENU_FILE.stat()
    key = (stat.st_mtime_ns, stat.st_size, day)
    if menu_cache.get("key") != key:
        try:
            menu_cache.update(key=key, items=read_menu(MENU_FILE, day))
        except Exception as err:
            app.logger.error("Could not read the menu sheet: %s", err)
            return {**result, "status": "error"}
    pairs = menu_cache["items"] or []
    return {**result, "status": "ok" if pairs else "none", "items": [d for _, d in pairs],
            "headings": [h for h, _ in pairs], "updated": int(stat.st_mtime)}


@app.get("/api/menu")
def get_menu():
    response = jsonify(menu_today())
    response.headers["Cache-Control"] = "no-store"
    return response


@app.post("/api/menu")
def upload_menu():
    if not session.get("admin"):
        return jsonify(error="not signed in"), 401
    if (request.content_length or 0) > MAX_UPLOAD + 64 * 1024:
        return too_big(None)
    file = request.files.get("menu")
    if file is None or not file.filename.lower().endswith(".xlsx"):
        return jsonify(error="Choose an Excel file ending in .xlsx."), 400

    # check it in a temp file first, so a bad upload can't replace a good menu
    fd, temp = tempfile.mkstemp(suffix=".xlsx", dir=MENU_FILE.parent)
    os.close(fd)
    try:
        file.save(temp)
        if os.path.getsize(temp) > MAX_UPLOAD:
            return too_big(None)
        try:
            check_workbook(temp)
        except ValueError as err:
            return jsonify(error=str(err)), 400
        os.replace(temp, MENU_FILE)
    finally:
        if os.path.exists(temp):
            os.remove(temp)
    return jsonify(ok=True, **menu_today())


def mp4_boxes(data, start, end):
    # yields (type, content start, box end) for each box between start and end
    p = start
    while p + 8 <= end:
        size = int.from_bytes(data[p:p + 4], "big")
        kind = bytes(data[p + 4:p + 8])
        header = 8
        if size == 1:
            size = int.from_bytes(data[p + 8:p + 16], "big")
            header = 16
        elif size == 0:
            size = end - p
        if size < header or p + size > end:
            return
        yield kind, p + header, p + size
        p += size


def find_box(data, start, end, kind):
    for k, s, e in mp4_boxes(data, start, end):
        if k == kind:
            return s, e
    return None


def video_info(path):
    # reads the length and video codecs straight from the MP4/MOV boxes, so no
    # ffmpeg is needed on the server. raises ValueError if it isn't a movie
    with open(path, "rb") as f:
        try:
            data = mmap.mmap(f.fileno(), 0, access=mmap.ACCESS_READ)
        except ValueError:
            raise ValueError("unreadable")
    try:
        moov = find_box(data, 0, len(data), b"moov")
        mvhd = moov and find_box(data, *moov, b"mvhd")
        if not mvhd:
            raise ValueError("unreadable")
        s = mvhd[0]
        if data[s] == 1:
            scale = int.from_bytes(data[s + 20:s + 24], "big")
            length = int.from_bytes(data[s + 24:s + 32], "big")
        else:
            scale = int.from_bytes(data[s + 12:s + 16], "big")
            length = int.from_bytes(data[s + 16:s + 20], "big")
        if not scale or not length:
            raise ValueError("unreadable")

        codecs = set()
        for kind, ts, te in mp4_boxes(data, *moov):
            if kind != b"trak":
                continue
            mdia = find_box(data, ts, te, b"mdia")
            hdlr = mdia and find_box(data, *mdia, b"hdlr")
            if not hdlr or data[hdlr[0] + 8:hdlr[0] + 12] != b"vide":
                continue
            minf = find_box(data, *mdia, b"minf")
            stbl = minf and find_box(data, *minf, b"stbl")
            stsd = stbl and find_box(data, *stbl, b"stsd")
            if stsd:
                codecs.add(bytes(data[stsd[0] + 12:stsd[0] + 16]).decode("latin-1"))
        return length / scale, codecs
    finally:
        data.close()


def check_video(path):
    # raises ValueError with something the admin can act on
    try:
        seconds, codecs = video_info(path)
    except ValueError:
        raise ValueError("Couldn't read that video. Export it again as an MP4 and try again.")
    if seconds > MAX_VIDEO_SECONDS + 0.5:
        raise ValueError(f"That video is {seconds:.0f} seconds long. Videos can be up to "
                         f"{MAX_VIDEO_SECONDS} seconds, so trim it and try again.")
    if codecs & {"hvc1", "hev1", "dvh1", "dvhe"}:
        raise ValueError("That video is in HEVC (High Efficiency) format, which the totem can't play. "
                         "Export it as H.264 (\"Most Compatible\") and try again.")
    if not codecs & {"avc1", "avc3"}:
        raise ValueError("That video's format isn't supported. Export it as an MP4 (H.264) and try again.")
    return seconds


def load_videos():
    try:
        return json.loads(VIDEO_INDEX.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return []


def save_videos(videos):
    VIDEO_DIR.mkdir(parents=True, exist_ok=True)
    temp = VIDEO_INDEX.with_suffix(".tmp")
    temp.write_text(json.dumps(videos), encoding="utf-8")
    os.replace(temp, VIDEO_INDEX)


def public_videos():
    return [{"id": v["id"], "name": v["name"], "duration": v["duration"], "url": f"/videos/{v['file']}"}
            for v in load_videos()]


@app.get("/api/videos")
def get_videos():
    response = jsonify(videos=public_videos())
    response.headers["Cache-Control"] = "no-store"
    return response


@app.post("/api/videos")
def upload_video():
    if not session.get("admin"):
        return jsonify(error="not signed in"), 401
    file = request.files.get("video")
    if file is None or not file.filename.lower().endswith(VIDEO_TYPES):
        return jsonify(error="Choose a video ending in .mp4 or .mov."), 400

    VIDEO_DIR.mkdir(parents=True, exist_ok=True)
    fd, temp = tempfile.mkstemp(suffix=".upload", dir=VIDEO_DIR)
    os.close(fd)
    try:
        file.save(temp)
        size = os.path.getsize(temp)
        if size > MAX_VIDEO:
            return too_big(None)
        try:
            seconds = check_video(temp)
        except ValueError as err:
            return jsonify(error=str(err)), 400
        videos = load_videos()
        if sum(v["size"] for v in videos) + size > MAX_VIDEO_TOTAL:
            return jsonify(error="There's no room for another video. Delete one first."), 400
        vid = secrets.token_hex(8)
        os.replace(temp, VIDEO_DIR / f"{vid}.mp4")
        videos.append({"id": vid, "file": f"{vid}.mp4", "name": clean(Path(file.filename).name),
                       "duration": round(seconds, 1), "size": size})
        save_videos(videos)
    finally:
        if os.path.exists(temp):
            os.remove(temp)
    return jsonify(ok=True, videos=public_videos())


@app.delete("/api/videos/<vid>")
def delete_video(vid):
    if not session.get("admin"):
        return jsonify(error="not signed in"), 401
    videos = load_videos()
    match = [v for v in videos if v["id"] == vid]
    if not match:
        return jsonify(error="That video is already gone."), 404
    save_videos([v for v in videos if v["id"] != vid])
    try:
        os.remove(VIDEO_DIR / match[0]["file"])
    except OSError:
        pass
    return jsonify(ok=True, videos=public_videos())


@app.get("/videos/<name>")
def video_file(name):
    # only the uploaded videos themselves, never videos.json or a half-finished upload
    if not re.fullmatch(r"[0-9a-f]{16}\.mp4", name):
        return jsonify(error="not found"), 404
    return send_from_directory(VIDEO_DIR, name, mimetype="video/mp4", max_age=86400)


@app.errorhandler(413)
def too_big(err):
    if request.path.startswith("/api/videos"):
        return jsonify(error="That video is too big. Videos should be under 50 MB."), 413
    return jsonify(error="That file is too big. Menu sheets should be under 2 MB."), 413


if __name__ == "__main__":
    # port 5000 is taken by AirPlay on Macs, so default to 8000
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 8000)))
