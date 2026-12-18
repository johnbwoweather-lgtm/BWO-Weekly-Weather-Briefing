#!/usr/bin/env python3
"""
Build the WWO Weekly briefing deck from the template with this week's NOAA/NWS maps.

    python3 scripts/wwo_weekly.py WWO_Weekly_template.pptx site

What it does
- Swaps each map picture in the template for the current NOAA/NWS image listed in
  SLIDES below. The new picture is fitted inside the old picture's box (no stretching).
- Draws the 7-day forecast cards and the wind-gust table for each town in TOWNS
  from the National Weather Service forecast (api.weather.gov).
- Puts the build date on the title slides and the valid dates on the Temperature slide.
- If an image can't be downloaded, the template's old picture stays and the problem is
  listed in status.json and printed as a GitHub warning.
- Fills Last Week, Precipitation, Snow, In Focus and the jet stream loop from your own maps page.

Edit TOWNS to change the forecast locations (slides 17, 20, 21, 24-26; wind table on 5 and 18).
"""
import io
import json
import re
import sys
import time
import urllib.request
import zipfile
from datetime import datetime, timedelta, timezone
from pathlib import Path
from zoneinfo import ZoneInfo

from PIL import Image, ImageDraw, ImageFont

USER_AGENT = "BWO WWO Weekly Briefing (john.bwoweather@gmail.com)"
CT = ZoneInfo("America/Chicago")
SITE = "https://johnbwoweather-lgtm.github.io/dailyhazardmap/"

# Forecast towns: (label, latitude, longitude). First town also feeds the wind-gust table.
TOWNS = [
    ("Laredo, TX", 27.5306, -99.4803),
    ("Manhattan, KS", 39.1836, -96.5717),
    ("Dundee, MI", 41.9573, -83.6597),
]
GUST_FLAG_MPH = 35

# Pictures removed so these slides stay blank for your own images: (slide, picture in template)
BLANK = [(5, "image8.png"), (12, "image19.gif"), (13, "image20.png"), (13, "image21.png"), (13, "image22.png"),
         (14, "image23.png"), (14, "image24.png"), (14, "image25.png"), (15, "image15.png"),
         (22, "image41.png"), (19, "image30.png"),
         (11, "image17.png"), (23, "image43.png")]
BLANK_SLIDES = [7, 8, 11, 12, 13, 14, 23]  # on these, everything but the slide title is removed
# Slides filled from your own maps page (bwoweather.com/maps): slide, picture in template, map key, what it is, oldest allowed (hours)
MAPS = "https://raw.githubusercontent.com/johnbwoweather-lgtm/Weather-Summary/sandbox-maps/"
SITE_MAPS = [(6, "image10.png", "week_past", "last week's significant weather", 36),
             (7, "image11.png", "rainp7", "precipitation, past 7 days", 36),
             (8, "image12.png", "sf7d", "snowfall, past 7 days", 36),
             (10, "image14.png", "week_ahead", "this week's weather hazards", 36)]
LOOP_SLIDE, LOOP = 12, "loop_pattern"   # jet stream loop with a Start / Stop button
DELETE_SLIDES = [24, 25, 26]  # slides removed from the deck (numbers as in the template)
FORECAST_SLIDES = [17, 20, 21]  # one per town in TOWNS, titled with the town name

# Broadcast look: navy title band, cyan section tag, framed maps, footer (template slide numbers)
STYLE = "professional"   # "professional" (clean, white, navy titles) or "broadcast" (navy title band)
NAVY, CYAN, SLATE = "0B2545", "00B4D8", "4A6B8A"
SECTIONS = {6: "", 7: "LAST WEEK", 8: "LAST WEEK", 9: "LAST WEEK", 10: "", 11: "",
            12: "THE PATTERN", 13: "THE PATTERN", 14: "THE WEEK AHEAD", 15: "THE WEEK AHEAD", 16: "THE WEEK AHEAD",
            17: "LOCAL FORECAST", 18: "", 19: "EXTENDED OUTLOOK", 20: "LOCAL FORECAST", 21: "LOCAL FORECAST",
            23: ""}

CPC = "https://www.cpc.ncep.noaa.gov/products"
HPRCC = "https://hprcc.unl.edu/products/maps/acis"
ERH = "https://www.weather.gov/images/erh/gis"

FIX = None  # test mode: folder of local files instead of downloads
args = [a for a in sys.argv[1:]]
NOW = datetime.now(timezone.utc)
if "--fixtures" in args:
    i = args.index("--fixtures"); FIX = Path(args[i + 1]); del args[i:i + 2]
if "--now" in args:  # testing: pretend it is this UTC time, e.g. 2026-12-12T11:30:00+00:00
    i = args.index("--now"); NOW = datetime.fromisoformat(args[i + 1]); del args[i:i + 2]
TEMPLATE = Path(args[0]) if args else Path("WWO_Weekly_template.pptx")
OUTDIR = Path(args[1]) if len(args) > 1 else Path("site")
TODAY = NOW.astimezone(CT).date()

warnings = []


def warn(msg):
    warnings.append(msg)
    print(f"::warning::{msg}")


# ------------------------------------------------------------------ downloads
def fetch(url, accept=None):
    if FIX is not None:
        name = re.sub(r"[^A-Za-z0-9._-]", "_", url.split("://", 1)[-1])
        for cand in (FIX / name, FIX / url.rsplit("/", 1)[-1].split("?")[0]):
            if cand.exists():
                return cand.read_bytes()
        raise OSError(f"no fixture for {url}")
    last = None
    for attempt in range(1, 4):
        try:
            h = {"User-Agent": USER_AGENT}
            if accept:
                h["Accept"] = accept
            with urllib.request.urlopen(urllib.request.Request(url, headers=h), timeout=60) as r:
                return r.read()
        except Exception as e:  # noqa: BLE001
            last = e
            time.sleep(4 * attempt)
    raise OSError(f"{url}: {last}")


def get_image(url):
    data = fetch(url)
    im = Image.open(io.BytesIO(data))
    im.load()
    if im.width < 100 or im.height < 100:
        raise OSError(f"{url}: image too small")
    return im.convert("RGB")


def first_image(urls):
    errs = []
    for u in urls:
        try:
            return get_image(u), u
        except Exception as e:  # noqa: BLE001
            errs.append(str(e))
    raise OSError("; ".join(errs[-2:]))


def local_or_url(local, url):
    p = Path(local)
    if p.exists():
        im = Image.open(p); im.load(); return im.convert("RGB")
    return get_image(url)


# ------------------------------------------------------------------ dates
def md(d):
    return f"{d:%b} {d.day}"


def span(a, b):
    return f"{md(a)} – {b.day}" if a.month == b.month else f"{md(a)} – {md(b)}"


def cpc_issue_day():
    """CPC 6-10/8-14 day outlooks come out ~3 PM ET; before then, yesterday's is current."""
    et = NOW.astimezone(ZoneInfo("America/New_York"))
    return et.date() if et.hour >= 16 else et.date() - timedelta(days=1)


# ------------------------------------------------------------------ composites (slides 19, 23)
def font(size, bold=False):
    for f in (["DejaVuSans-Bold.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf"] if bold else
              ["DejaVuSans.ttf", "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf"]):
        try:
            return ImageFont.truetype(f, size)
        except OSError:
            pass
    return ImageFont.load_default()


def grid(items, cols, cell_w, cell_h, label_h=30, gap=14):
    """items: [(label, image)] -> one picture with gray labels above each map."""
    rows = (len(items) + cols - 1) // cols
    W = cols * cell_w + (cols - 1) * gap
    H = rows * (label_h + cell_h) + (rows - 1) * gap
    out = Image.new("RGB", (W, H), "white")
    d = ImageDraw.Draw(out)
    f = font(20)
    for k, (label, im) in enumerate(items):
        r, c = divmod(k, cols)
        x, y = c * (cell_w + gap), r * (label_h + cell_h + gap)
        d.text((x + 4, y + 4), label, fill=(110, 110, 110), font=f)
        im = im.copy(); im.thumbnail((cell_w, cell_h), Image.LANCZOS)
        ox, oy = x + (cell_w - im.width) // 2, y + label_h + (cell_h - im.height) // 2
        d.rectangle([ox - 1, oy - 1, ox + im.width, oy + im.height], outline=(200, 200, 200))
        out.paste(im, (ox, oy))
    return out


# ------------------------------------------------------------------ NWS forecast graphics
def nws_json(url):
    return json.loads(fetch(url, accept="application/geo+json"))


def town_forecast(label, lat, lon):
    pt = nws_json(f"https://api.weather.gov/points/{lat:.4f},{lon:.4f}")["properties"]
    fc = nws_json(pt["forecast"])["properties"]
    try:
        grid_data = nws_json(pt["forecastGridData"])["properties"]
    except Exception as e:  # noqa: BLE001
        warn(f"{label}: NWS grid data unavailable ({e})"); grid_data = None
    return {"label": label, "office": pt.get("gridId", ""), "tz": pt.get("timeZone", "America/Chicago"),
            "periods": fc["periods"], "updated": fc.get("updateTime") or fc.get("generatedAt"), "grid": grid_data}


def day_cards(periods):
    """Pair day/night periods into up to 7 cards: name, icon, high, low, short text, pop."""
    cards, i = [], 0
    while i < len(periods) and len(cards) < 7:
        p = periods[i]
        if p.get("isDaytime"):
            n = periods[i + 1] if i + 1 < len(periods) and not periods[i + 1].get("isDaytime") else None
            cards.append({"name": p["name"], "date": p.get("startTime", "")[:10], "icon": p.get("icon"), "hi": p.get("temperature"),
                          "lo": n.get("temperature") if n else None, "text": p.get("shortForecast", ""),
                          "pop": (p.get("probabilityOfPrecipitation") or {}).get("value")})
            i += 2 if n else 1
        else:
            cards.append({"name": p["name"], "date": p.get("startTime", "")[:10], "icon": p.get("icon"), "hi": None, "lo": p.get("temperature"),
                          "text": p.get("shortForecast", ""), "pop": (p.get("probabilityOfPrecipitation") or {}).get("value")})
            i += 1
    return cards


def wrap(text, n):
    words, lines, cur = text.split(), [], ""
    for w in words:
        if len(cur) + len(w) + (1 if cur else 0) > n:
            lines.append(cur); cur = w
        else:
            cur = f"{cur} {w}".strip()
    if cur:
        lines.append(cur)
    return lines


def icon(url, size=64):
    if not url:
        return None
    try:
        im = Image.open(io.BytesIO(fetch(url.replace("size=medium", "size=large"))))
        im.load(); im = im.convert("RGB"); im.thumbnail((size, size), Image.LANCZOS); return im
    except Exception:  # noqa: BLE001
        return None


BLUE, INK, MUTE, LINE = (31, 120, 180), (31, 41, 51), (95, 107, 120), (226, 229, 233)
RED, LOWC = (220, 38, 38), (14, 135, 204)


def draw_cards(d, img, cards, x0, y0, W):
    n = len(cards)
    if not n:
        return
    gap = 10
    cw = (W - (n - 1) * gap) // n
    for k, c in enumerate(cards):
        x = x0 + k * (cw + gap)
        d.rounded_rectangle([x, y0, x + cw, y0 + 215], 6, fill=(248, 250, 252), outline=LINE)
        name = c["name"].replace("This Afternoon", "Today")
        d.text((x + cw / 2, y0 + 14), name if len(name) <= 14 else name[:13] + "…", fill=INK, font=font(15, True), anchor="mt")
        ic = icon(c["icon"])
        if ic:
            img.paste(ic, (int(x + (cw - ic.width) / 2), y0 + 40))
        d.text((x + cw / 2, y0 + 118), f"{c['hi']}°F" if c["hi"] is not None else "—", fill=BLUE, font=font(19, True), anchor="mt")
        if c["lo"] is not None:
            d.text((x + cw / 2, y0 + 145), f"Low {c['lo']}°F", fill=MUTE, font=font(14), anchor="mt")
        pop = f" · {c['pop']}% precip" if c["pop"] is not None else ""
        for j, ln in enumerate(wrap(c["text"] + pop, 18)[:3]):
            d.text((x + cw / 2, y0 + 170 + j * 17), ln, fill=MUTE, font=font(12), anchor="mt")


def updated_text(t):
    try:
        u = datetime.fromisoformat(t.replace("Z", "+00:00")).astimezone(CT)
        return f"Updated {u:%b} {u.day}, {u:%-I:%M %p} CT"
    except Exception:  # noqa: BLE001
        return ""


def short_day(c, k):
    n = c["name"]
    return n if n in ("Tonight", "Today", "This Afternoon") or k == 0 else n[:3]


def line_chart(d, box, labels, series, unit="°", floor=None, step=10, ref=None):
    """series: [(values, color, dashed, label_below)] drawn in box (x0, y0, x1, y1)."""
    x0, y0, x1, y1 = box
    vals = [v for vs, *_ in series for v in vs if v is not None] + ([ref] if ref is not None else [])
    if not vals:
        return
    lo = floor if floor is not None else (min(vals) // step) * step - step
    hi = (max(vals) // step) * step + step
    if hi - lo < 2 * step:
        hi = lo + 2 * step
    Y = lambda v: y1 - (v - lo) / (hi - lo) * (y1 - y0)
    for tk in range(int(lo), int(hi) + 1, step):
        d.line([x0, Y(tk), x1, Y(tk)], fill=LINE); d.text((x0 - 8, Y(tk)), f"{tk}{unit}", fill=MUTE, font=font(14), anchor="rm")
    if ref is not None:
        for xx in range(int(x0), int(x1), 12):
            d.line([xx, Y(ref), xx + 6, Y(ref)], fill=(125, 200, 240), width=2)
        d.text((x1 + 4, Y(ref)), f"{ref}°F", fill=LOWC, font=font(13), anchor="lm")
    n = len(labels); xs = [x0 + 40 + k * (x1 - x0 - 80) / max(n - 1, 1) for k in range(n)]
    for vs, col, dashed, below in series:
        pts = [(xs[k], Y(v)) for k, v in enumerate(vs) if v is not None]
        for a_, b_ in zip(pts, pts[1:]):
            if dashed:
                steps = max(int(((b_[0] - a_[0]) ** 2 + (b_[1] - a_[1]) ** 2) ** 0.5 // 10), 1)
                for j in range(0, steps, 2):
                    p0 = (a_[0] + (b_[0] - a_[0]) * j / steps, a_[1] + (b_[1] - a_[1]) * j / steps)
                    p1 = (a_[0] + (b_[0] - a_[0]) * (j + 1) / steps, a_[1] + (b_[1] - a_[1]) * (j + 1) / steps)
                    d.line([p0, p1], fill=col, width=3)
            else:
                d.line([a_, b_], fill=col, width=3)
        for (x, y), v in zip(pts, [v for v in vs if v is not None]):
            d.ellipse([x - 6, y - 6, x + 6, y + 6], fill=col)
            d.text((x, y + (14 if below else -12)), f"{round(v)}{unit}", fill=INK, font=font(17, True), anchor="mt" if below else "mb")
    for k, lab in enumerate(labels):
        d.text((xs[k], y1 + 12), lab, fill=MUTE, font=font(15), anchor="mt")


def legend(d, x, y, items):
    for lab, col, dashed in items:
        if dashed:
            for xx in (x, x + 14):
                d.line([xx, y, xx + 8, y], fill=col, width=3)
        else:
            d.line([x, y, x + 26, y], fill=col, width=3)
        d.ellipse([x + 8, y - 5, x + 18, y + 5], fill=col)
        d.text((x + 34, y), lab, fill=INK, font=font(16), anchor="lm")
        x += 54 + len(lab) * 9


def forecast_full(f):
    """Like rainforecaster.com/bwo: 7-day cards, highs/lows, precipitation and wind (slides 17, 20, 21)."""
    W, H = 1400, 1060
    img = Image.new("RGB", (W, H), "white"); d = ImageDraw.Draw(img)
    d.text((16, 12), "7-Day Forecast", fill=INK, font=font(24, True))
    d.text((16, 48), f"Source: National Weather Service {f['office']} · near {f['label']}", fill=MUTE, font=font(16))
    d.text((W - 16, 16), updated_text(f["updated"]), fill=BLUE, font=font(16), anchor="ra")
    d.text((W - 16, 44), "Full forecast on weather.gov ›", fill=BLUE, font=font(16), anchor="ra")
    d.line([16, 78, W - 16, 78], fill=LINE)
    cards = day_cards(f["periods"])
    draw_cards(d, img, cards, 16, 92, W - 32)
    labels = [short_day(c, k) for k, c in enumerate(cards)]
    # Highs and lows
    d.text((16, 330), "Daily High and Low Temperatures (°F)", fill=BLUE, font=font(19, True))
    legend(d, 30, 368, [("High", RED, False), ("Low", LOWC, True)])
    line_chart(d, (70, 400, 680, 980), labels, [([c["hi"] for c in cards], RED, False, False),
                                                 ([c["lo"] for c in cards], LOWC, True, True)], ref=32)
    # Precipitation and wind from the NWS grid, one value per card date
    g, tz = f["grid"], f["tz"]
    dates = [datetime.fromisoformat(c["date"]).date() if c.get("date") else None for c in cards]
    pr = grid_daily(g, "quantitativePrecipitation", tz, "sum", lambda mm: mm / 25.4)
    sn = grid_daily(g, "snowfallAmount", tz, "sum", lambda mm: mm / 25.4)
    ws = grid_daily(g, "windSpeed", tz, "max", lambda kmh: kmh * 0.621371)
    gu = grid_daily(g, "windGust", tz, "max", lambda kmh: kmh * 0.621371)
    X0, X1 = 790, W - 50
    d.text((X0 - 40, 330), "Precipitation (in)", fill=BLUE, font=font(19, True))
    rain = [pr.get(dt, 0) if dt else 0 for dt in dates]; snow = [sn.get(dt, 0) if dt else 0 for dt in dates]
    top = max(max(rain + [0]), 0.1)
    py0, py1 = 380, 560
    d.line([X0, py1, X1, py1], fill=MUTE); d.text((X0 - 8, py1), '0"', fill=MUTE, font=font(13), anchor="rm")
    d.text((X0 - 8, py0), f'{top:.2f}"'.replace('0.10"', '0.1"'), fill=MUTE, font=font(13), anchor="rm")
    n = len(cards); bw = (X1 - X0) / max(n, 1)
    for k in range(n):
        cx = X0 + bw * (k + 0.5)
        if rain[k] >= 0.005:
            h = rain[k] / top * (py1 - py0)
            d.rectangle([cx - bw * 0.3, py1 - h, cx + bw * 0.3, py1], fill=(37, 99, 235))
            d.text((cx, py1 - h - 4), f'{rain[k]:.2f}"', fill=INK, font=font(15, True), anchor="mb")
        if snow[k] >= 0.05:
            d.text((cx, py1 + 30), f'{snow[k]:.1f}" snow', fill=(79, 109, 184), font=font(12, True), anchor="mt")
        d.text((cx, py1 + 10), labels[k], fill=MUTE, font=font(15), anchor="mt")
    d.text((X1, py1 + 48), "Bars are total liquid precipitation (includes melted snow).", fill=MUTE, font=font(12), anchor="ra")
    d.text((X0 - 40, 640), "Wind and Wind Gusts (mph)", fill=BLUE, font=font(19, True))
    legend(d, X0 - 20, 678, [("Peak wind", (22, 163, 74), False), ("Peak gust", (234, 88, 12), True)])
    line_chart(d, (X0, 710, X1, 980), labels,
               [([gu.get(dt) if dt else None for dt in dates], (234, 88, 12), True, False),
                ([ws.get(dt) if dt else None for dt in dates], (22, 163, 74), False, True)], unit="", floor=0)
    return img


def forecast_strip(f):
    """Cards only (slides 24-26)."""
    W, H = 1060, 275
    img = Image.new("RGB", (W, H), "white"); d = ImageDraw.Draw(img)
    d.text((12, 10), f"NWS {f['office']} · near {f['label']}", fill=MUTE, font=font(15))
    draw_cards(d, img, day_cards(f["periods"]), 12, 40, W - 24)
    return img


def grid_daily(grid_data, key, tz, how, conv):
    """Aggregate an NWS grid series by local date: how = 'max' | 'min' | 'sum'."""
    out = {}
    if not grid_data or key not in grid_data:
        return out
    z = ZoneInfo(tz)
    for v in grid_data[key].get("values", []):
        if v.get("value") is None:
            continue
        start = datetime.fromisoformat(v["validTime"].split("/")[0]).astimezone(z).date()
        x = conv(v["value"])
        if how == "sum":
            out[start] = out.get(start, 0) + x
        elif how == "max":
            out[start] = max(out.get(start, x), x)
        else:
            out[start] = min(out.get(start, x), x)
    return out


def past_week():
    """Slide 6: observed weather over the past 7 days from NOAA maps."""
    W, H = 1230, 500
    out = Image.new("RGB", (W, H), "white"); d = ImageDraw.Draw(out)
    d.rectangle([0, 0, W, 60], fill=(15, 42, 61))
    title = "SIGNIFICANT US WEATHER: PAST 7 DAYS"
    d.text((20, 30), title, fill="white", font=font(25, True), anchor="lm")
    tw = d.textlength(title, font=font(25, True))
    d.text((44 + tw, 30), f"WEEK ENDING {TODAY:%B} {TODAY.day}, {TODAY.year}".upper(), fill=(224, 176, 66), font=font(25, True), anchor="lm")
    panels = [("Precipitation, last 7 days", f"{HPRCC}/7dPDataUS.png"),
              ("Temperature vs normal, last 7 days", f"{HPRCC}/7dTDeptUS.png")]
    ims = [(lab, get_image(u)) for lab, u in panels]
    try:
        ims.append(("Snowfall, last 72 hours", nohrsc72()))
    except Exception as e:  # noqa: BLE001
        warn(f"slide 6: snowfall panel left out ({e})")
    n = len(ims); gap = 14; cw = (W - 28 - gap * (n - 1)) // n; top = 74
    for k, (lab, im) in enumerate(ims):
        x = 14 + k * (cw + gap)
        d.text((x + cw / 2, top), lab, fill=(15, 42, 61), font=font(19, True), anchor="mt")
        im = im.copy(); im.thumbnail((cw, H - top - 64), Image.LANCZOS)
        out.paste(im, (int(x + (cw - im.width) / 2), top + 34))
    d.text((14, H - 14), "Sources: NOAA Regional Climate Centers (ACIS, provisional data) and NOAA NOHRSC National Snowfall Analysis.",
           fill=MUTE, font=font(13), anchor="ls")
    return out


def nohrsc72():
    c = []
    for k in range(0, 4):
        day = (NOW - timedelta(days=k)).astimezone(timezone.utc)
        for hh in ("12", "00"):
            tt = day.replace(hour=int(hh), minute=0, second=0, microsecond=0)
            if tt <= NOW:
                c.append(f"https://www.nohrsc.noaa.gov/snowfall/data/{tt:%Y%m}/sfav2_CONUS_72h_{tt:%Y%m%d}{hh}.png")
    return first_image(c)[0]


def wind_table(f):
    """Gust-flag table like slides 5 and 18 (5 days)."""
    g, tz = f["grid"], f["tz"]
    c2f = lambda c: c * 9 / 5 + 32
    hi = grid_daily(g, "maxTemperature", tz, "max", c2f)
    lo = grid_daily(g, "minTemperature", tz, "min", c2f)
    pr = grid_daily(g, "quantitativePrecipitation", tz, "sum", lambda mm: mm / 25.4)
    sn = grid_daily(g, "snowfallAmount", tz, "sum", lambda mm: mm / 25.4)
    gu = grid_daily(g, "windGust", tz, "max", lambda kmh: kmh * 0.621371)
    today = datetime.now(ZoneInfo(tz)).date() if FIX is None else TODAY
    days = [today + timedelta(days=k) for k in range(5)]
    names = ["Today", "Tomorrow"] + [f"{d:%a}" for d in days[2:]]
    flags = [(names[k], d, round(gu[d])) for k, d in enumerate(days) if d in gu and round(gu[d]) >= GUST_FLAG_MPH][:2]
    W = 640; H = 60 + len(flags) * 84 + 6 * 46
    img = Image.new("RGB", (W, H), "white"); d = ImageDraw.Draw(img)
    y = 6
    for name, day, mph in flags:
        d.rectangle([0, y, W, y + 72], fill=(234, 243, 251)); d.rectangle([0, y, 4, y + 72], fill=BLUE)
        when = "Tomorrow" if name == "Tomorrow" else ("Today" if name == "Today" else f"{day:%a}")
        d.text((20, y + 12), f"Gusts {mph} mph {when}", fill=BLUE, font=font(19, True))
        d.text((20, y + 44), f"{day:%A}, {day:%b} {day.day} · Flag rule: Wind gust ≥ {GUST_FLAG_MPH} mph", fill=MUTE, font=font(13))
        y += 84
    if not flags:
        d.text((8, y + 8), f"No gusts of {GUST_FLAG_MPH} mph or more in the next 5 days · near {f['label']}", fill=MUTE, font=font(14)); y += 40
    cols = [8, 155, 245, 330, 440, 545]
    for x, h in zip(cols, ["DAY", "HIGH", "LOW", "PRECIP", "SNOW", "GUST"]):
        d.text((x, y + 14), h, fill=MUTE, font=font(13))
    y += 44
    for k, day in enumerate(days):
        d.line([0, y, W, y], fill=LINE)
        g_ = gu.get(day)
        row = [names[k], f"{round(hi[day])}°" if day in hi else "–", f"{round(lo[day])}°" if day in lo else "–",
               f"{pr.get(day, 0):.2f} in", f"{sn.get(day, 0):.1f} in", f"{round(g_)} mph" if g_ is not None else "–"]
        for j, (x, t) in enumerate(zip(cols, row)):
            flag = j == 5 and g_ is not None and round(g_) >= GUST_FLAG_MPH
            d.text((x, y + 14), t, fill=(185, 28, 28) if flag else INK, font=font(15, flag))
        y += 46
    return img.crop((0, 0, W, y + 4))


# ------------------------------------------------------------------ pptx editing
EMU = 914400


def fit_pic(xml, rid, im):
    """Fit picture with r:embed=rid inside its current box, keeping the image's shape."""
    def fix(m):
        pic = m.group(0)
        if f'r:embed="{rid}"' not in pic:
            return pic
        pic = re.sub(r"<a:srcRect[^>]*/>", "<a:srcRect/>", pic)
        x = re.search(r'<a:off x="(-?\d+)" y="(-?\d+)"/>\s*<a:ext cx="(\d+)" cy="(\d+)"/>', pic)
        if not x:
            return pic
        ox, oy, cx, cy = map(int, x.groups())
        r_box, r_img = cx / cy, im.width / im.height
        if r_img > r_box:
            ncx, ncy = cx, int(cx / r_img)
        else:
            ncx, ncy = int(cy * r_img), cy
        nx, ny = ox + (cx - ncx) // 2, oy + (cy - ncy) // 2
        return pic[:x.start()] + f'<a:off x="{nx}" y="{ny}"/><a:ext cx="{ncx}" cy="{ncy}"/>' + pic[x.end():]
    return re.sub(r"<p:pic>.*?</p:pic>", fix, xml, flags=re.S)


def main():
    files = {}
    with zipfile.ZipFile(TEMPLATE) as z:
        for n in z.namelist():
            files[n] = z.read(n)

    def slide_xml(n):
        return files[f"ppt/slides/slide{n}.xml"].decode("utf8")

    def put(n, media, im, what):
        """Replace picture `media` on slide n with image im."""
        rels_name = f"ppt/slides/_rels/slide{n}.xml.rels"
        rels = files[rels_name].decode("utf8")
        m = re.search(rf'<Relationship [^>]*Target="\.\./media/{re.escape(media)}"[^>]*/>', rels)
        if not m:
            warn(f"slide {n}: picture {media} not found in template"); return
        rid = re.search(r'Id="([^"]+)"', m.group(0)).group(1)
        new = f"wwo_s{n}_{media.rsplit('.', 1)[0]}.png"
        buf = io.BytesIO(); im.save(buf, "PNG", optimize=True); files[f"ppt/media/{new}"] = buf.getvalue()
        files[rels_name] = rels.replace(m.group(0), m.group(0).replace(f"../media/{media}", f"../media/{new}")).encode("utf8")
        files[f"ppt/slides/slide{n}.xml"] = fit_pic(slide_xml(n), rid, im).encode("utf8")
        print(f"slide {n}: {what}")

    def drop(n, media):
        """Remove picture `media` from slide n."""
        rels_name = f"ppt/slides/_rels/slide{n}.xml.rels"
        rels = files[rels_name].decode("utf8")
        m = re.search(rf'<Relationship [^>]*Target="\.\./media/{re.escape(media)}"[^>]*/>', rels)
        if not m:
            return
        rid = re.search(r'Id="([^"]+)"', m.group(0)).group(1)
        x = re.sub(r"<p:pic>(?:(?!</p:pic>).)*?r:embed=\"" + rid + r"\".*?</p:pic>", "", slide_xml(n), flags=re.S)
        files[f"ppt/slides/slide{n}.xml"] = x.encode("utf8")
        files[rels_name] = rels.replace(m.group(0), "").encode("utf8")
        print(f"slide {n}: removed {media}")

    def set_box(n, media, x, y, w, h):
        """Move/resize the frame of picture `media` on slide n (inches) before the new image is fitted in."""
        rels = files[f"ppt/slides/_rels/slide{n}.xml.rels"].decode("utf8")
        m = re.search(rf'<Relationship [^>]*Target="\.\./media/{re.escape(media)}"[^>]*/>', rels)
        if not m:
            return
        rid = re.search(r'Id="([^"]+)"', m.group(0)).group(1)
        def fix(pm):
            pic = pm.group(0)
            if f'r:embed="{rid}"' not in pic:
                return pic
            return re.sub(r'<a:off x="-?\d+" y="-?\d+"/>\s*<a:ext cx="\d+" cy="\d+"/>',
                          f'<a:off x="{int(x*EMU)}" y="{int(y*EMU)}"/><a:ext cx="{int(w*EMU)}" cy="{int(h*EMU)}"/>', pic, count=1)
        files[f"ppt/slides/slide{n}.xml"] = re.sub(r"<p:pic>.*?</p:pic>", fix, slide_xml(n), flags=re.S).encode("utf8")

    def add_title(n, text):
        """Add a slide title in the deck's title style (same as the other content slides)."""
        x = slide_xml(n)
        if "<p:ph type=\"title\"" in x:
            return
        sp = ('<p:sp><p:nvSpPr><p:cNvPr id="9001" name="Location title"/><p:cNvSpPr txBox="1"><a:spLocks noGrp="1"/></p:cNvSpPr>'
              '<p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="457200" y="457200"/><a:ext cx="8229600" cy="914400"/></a:xfrm>'
              '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></p:spPr><p:txBody>'
              '<a:bodyPr spcFirstLastPara="1" wrap="square" lIns="91425" tIns="45700" rIns="91425" bIns="45700" anchor="ctr" anchorCtr="0"><a:normAutofit/></a:bodyPr>'
              '<a:lstStyle/><a:p><a:pPr marL="0" lvl="0" indent="0" algn="l" rtl="0"><a:buNone/></a:pPr>'
              f'<a:r><a:rPr lang="en-US"/><a:t>{text}</a:t></a:r></a:p></p:txBody></p:sp>')
        x = x.replace("</p:grpSpPr>", "</p:grpSpPr>" + sp, 1)
        files[f"ppt/slides/slide{n}.xml"] = x.encode("utf8")
        print(f"slide {n}: title '{text}'")

    def job(n, media, what, make):
        try:
            put(n, media, make(), what)
        except Exception as e:  # noqa: BLE001
            warn(f"slide {n} ({what}) kept last week's picture: {e}")

    # --- Last week
    # (kept blank by request) job(6, "image10.png", "past 7 days summary (ACIS + NOHRSC)", past_week)
    # (kept blank by request) job(8, "image12.png", "72-hour snowfall analysis (NOHRSC)", nohrsc72)
    job(9, "image13.png", "7-day temperature departure (HPRCC/ACIS)", lambda: get_image(f"{HPRCC}/7dTDeptUS.png"))
    # (kept blank by request) job(10, "image14.png", "Days 3-7 hazards outlook (BWO)", lambda: local_or_url("docs/days3-7.png", SITE + "days3-7.png"))
    # (kept blank by request) job(11, "image17.png", "Significant river flood outlook (NWS)", lambda: local_or_url("docs/mirror/National_FHO.png", "https://www.weather.gov/images/owp/FHO/National/National_FHO.png"))
    # --- Your own maps. If one can't be fetched the slide is left blank, never filled with an old map.
    site = {}
    try:
        site = json.loads(fetch(MAPS + "status.json"))
    except Exception as e:  # noqa: BLE001
        warn(f"maps page: status could not be read ({e})")

    def age(m):
        return (NOW - datetime.fromisoformat(m["updated"].replace("Z", "+00:00"))).total_seconds() / 3600 if m.get("updated") else None

    for n, media, key, what, oldest in SITE_MAPS:
        try:
            m = site.get("maps", {}).get(key)
            if not m:
                raise OSError("not on the maps page")
            h = age(m); put(n, media, get_image(f"{MAPS}{key}.png"), what)
            if h is None or h > oldest:
                warn(f"slide {n} ({what}): the map on your website is out of date" + (f" (made {h / 24:.1f} days ago)" if h else ""))
        except Exception as e:  # noqa: BLE001
            drop(n, media); warn(f"slide {n} ({what}) was left blank: {e}")

    # --- Pattern
    job(15, "image26.gif", "7-day precipitation forecast (WPC)", lambda: get_image("https://www.wpc.ncep.noaa.gov/qpf/p168i.gif"))
    job(16, "image27.png", "3-day snowfall forecast (NWS NDFD)", lambda: get_image(f"{ERH}/CONUS_Snow.png"))
    set_box(19, "image29.png", 0.3, 1.3, 9.4, 5.75)
    job(19, "image29.png", "6-10 day and 8-14 day outlooks (CPC)", lambda: grid([
        ("6–10 Day Temperature", get_image(f"{CPC}/predictions/610day/610temp.new.gif")),
        ("8–14 Day Temperature", get_image(f"{CPC}/predictions/814day/814temp.new.gif")),
        ("6–10 Day Precipitation", get_image(f"{CPC}/predictions/610day/610prcp.new.gif")),
        ("8–14 Day Precipitation", get_image(f"{CPC}/predictions/814day/814prcp.new.gif"))], 2, 560, 430))
    # (kept blank by request) job(23, "image43.png", "1-month and 3-month outlooks (CPC)", ...)

    # --- Slides left blank for your own pictures, and the corner map removed from slide 15
    for n, media in BLANK:
        drop(n, media)
    for n in BLANK_SLIDES:  # also clear leftover drawings and labels, keeping only the slide title
        x = slide_xml(n)
        x = re.sub(r"<p:sp>(?:(?!</p:sp>).)*?</p:sp>", lambda m: m.group(0) if "<p:ph" in m.group(0) else "", x, flags=re.S)
        files[f"ppt/slides/slide{n}.xml"] = x.encode("utf8")

    # --- Town forecasts (NWS)
    fcs = {}
    for label, lat, lon in TOWNS:
        try:
            fcs[label] = town_forecast(label, lat, lon)
        except Exception as e:  # noqa: BLE001
            warn(f"{label}: NWS forecast unavailable, kept last week's pictures ({e})")
    full = dict(zip(FORECAST_SLIDES, ["image28.png", "image31.png", "image32.png"]))
    for k, (label, _, _) in enumerate(TOWNS[:len(full)]):
        s = FORECAST_SLIDES[k]
        add_title(s, label)
        set_box(s, full[s], 0.3, 1.45, 9.4, 5.95)  # below the title
        if label in fcs:
            job(s, full[s], f"7-day forecast near {label}", lambda f=fcs[label]: forecast_full(f))
    if TOWNS[0][0] in fcs and fcs[TOWNS[0][0]]["grid"]:
        for s in (18,):
            job(s, "image8.png", f"wind-gust table near {TOWNS[0][0]}", lambda f=fcs[TOWNS[0][0]]: wind_table(f))

    # --- Dates
    date_txt = f"{TODAY:%B} {TODAY.day}, {TODAY.year}"
    for n in range(1, 6):
        x = re.sub(r"(<a:t>)(January|February|March|April|May|June|July|August|September|October|November|December) \d{1,2}, \d{4}(</a:t>)",
                   rf"\g<1>{date_txt}\g<3>", slide_xml(n))
        files[f"ppt/slides/slide{n}.xml"] = x.encode("utf8")

    # --- Broadcast look
    for n in (1, 2, 3, 4):
        x = slide_xml(n)
        x = re.sub(r"<p:sp>(?:(?!</p:sp>).)*?</p:sp>",
                   lambda sm: "" if "".join(re.findall(r"<a:t>([^<]*)", sm.group(0))).strip() == "Headline" else sm.group(0),
                   x, flags=re.S)
        files[f"ppt/slides/slide{n}.xml"] = x.encode("utf8")
    restyle(files, date_txt)
    try:
        info = next(x for x in site.get("loops", []) if x["key"] == LOOP)
        add_loop(files, LOOP_SLIDE, fetch(f"{MAPS}{LOOP}.mp4"), get_image(f"{MAPS}{info['frames'][0]}.png"), info["title"], 750 * (len(info["frames"]) - 1) + 1500)
        print(f"slide {LOOP_SLIDE}: {info['title']}")
        if (age(info) or 99) > 36:
            warn(f"slide {LOOP_SLIDE}: the jet stream loop on your website is out of date")
    except Exception as e:  # noqa: BLE001
        warn(f"slide {LOOP_SLIDE} (jet stream loop) was left blank: {e or type(e).__name__}")

    # --- Delete slides
    pres = files["ppt/presentation.xml"].decode("utf8")
    prels = files["ppt/_rels/presentation.xml.rels"].decode("utf8")
    ct = files["[Content_Types].xml"].decode("utf8")
    for n in DELETE_SLIDES:
        m = re.search(rf'<Relationship [^>]*Target="slides/slide{n}\.xml"[^>]*/>', prels)
        if not m:
            continue
        rid = re.search(r'Id="([^"]+)"', m.group(0)).group(1)
        pres = re.sub(rf'<p:sldId [^>]*r:id="{rid}"[^>]*/>', "", pres)
        prels = prels.replace(m.group(0), "")
        ct = re.sub(rf'<Override [^>]*PartName="/ppt/slides/slide{n}\.xml"[^>]*/>', "", ct)
        notes = re.findall(r'Target="\.\./notesSlides/(notesSlide\d+\.xml)"', files.get(f"ppt/slides/_rels/slide{n}.xml.rels", b"").decode("utf8"))
        for nt in notes:
            files.pop(f"ppt/notesSlides/{nt}", None); files.pop(f"ppt/notesSlides/_rels/{nt}.rels", None)
            ct = re.sub(rf'<Override [^>]*PartName="/ppt/notesSlides/{nt}"[^>]*/>', "", ct)
        files.pop(f"ppt/slides/slide{n}.xml", None); files.pop(f"ppt/slides/_rels/slide{n}.xml.rels", None)
        print(f"slide {n}: deleted")
    files["ppt/presentation.xml"] = pres.encode("utf8")
    files["ppt/_rels/presentation.xml.rels"] = prels.encode("utf8")
    files["[Content_Types].xml"] = ct.encode("utf8")
    if "docProps/app.xml" in files:  # keep the slide count right
        n_slides = len(re.findall(r"<p:sldId ", pres))
        files["docProps/app.xml"] = re.sub(r"<Slides>\d+</Slides>", f"<Slides>{n_slides}</Slides>", files["docProps/app.xml"].decode("utf8")).encode("utf8")

    # --- Drop pictures no slide uses any more (left over from replacements)
    used = set()
    for n, b in files.items():
        if n.endswith(".rels"):
            used |= {m.rsplit("/", 1)[-1] for m in re.findall(r'Target="([^"]*media/[^"]+)"', b.decode("utf8"))}
    for n in [n for n in files if n.startswith("ppt/media/") and n.rsplit("/", 1)[-1] not in used]:
        del files[n]

    # --- Write
    OUTDIR.mkdir(parents=True, exist_ok=True)
    out = OUTDIR / "WWO_Weekly.pptx"
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        ct = files["[Content_Types].xml"].decode("utf8")
        if 'Extension="png"' not in ct:  # new pictures are PNG
            ct = re.sub(r"(<Types[^>]*>)", r'\1<Default Extension="png" ContentType="image/png"/>', ct, count=1)
        files["[Content_Types].xml"] = ct.encode("utf8")
        z.writestr("[Content_Types].xml", files.pop("[Content_Types].xml"))  # must come first
        for n, b in files.items():
            z.writestr(n, b)
    status = {"built": NOW.isoformat(), "deck_date": date_txt, "warnings": warnings}
    (OUTDIR / "status.json").write_text(json.dumps(status, indent=1))
    write_index(OUTDIR, status)
    print(f"Wrote {out}  ({len(warnings)} warning(s))")


def add_loop(files, n, mp4, poster, title, ms):
    """Put a repeating video on slide n, with a Start / Stop button under it."""
    from loop_ppt import button_xml, timing
    E = lambda inch: int(inch * EMU)
    if b"ftyp" not in mp4[:16]:
        raise OSError("the loop is not a video file")
    name, rname = f"ppt/slides/slide{n}.xml", f"ppt/slides/_rels/slide{n}.xml.rels"
    files["ppt/media/wwo_loop.mp4"] = mp4
    buf = io.BytesIO(); poster.resize((1600, 900), Image.LANCZOS).save(buf, "PNG"); files["ppt/media/wwo_loop_poster.png"] = buf.getvalue()
    R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    rels = "".join(f'<Relationship Id="{i}" Type="{t}" Target="../media/{f}"/>' for i, t, f in (
        ("rIdLoopV", R + "/video", "wwo_loop.mp4"), ("rIdLoopM", "http://schemas.microsoft.com/office/2007/relationships/media", "wwo_loop.mp4"), ("rIdLoopP", R + "/image", "wwo_loop_poster.png")))
    files[rname] = files[rname].decode("utf8").replace("</Relationships>", rels + "</Relationships>").encode("utf8")
    w, h = E(9.4), E(9.4 * 9 / 16); x, y = (E(10) - w) // 2, E(1.18); V, B = 9201, 9202; label = title.replace("&", "&amp;")
    pic = (f'<p:pic><p:nvPicPr><p:cNvPr id="{V}" name="{label}" descr="{label}"><a:hlinkClick r:id="" action="ppaction://media"/></p:cNvPr><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr>'
           '<p:nvPr><a:videoFile r:link="rIdLoopV"/><p:extLst><p:ext uri="{DAA4B4D4-6D71-4841-9C94-3DE7FCFB9230}"><p14:media xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main" r:embed="rIdLoopM"/></p:ext></p:extLst></p:nvPr></p:nvPicPr>'
           f'<p:blipFill><a:blip r:embed="rIdLoopP"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>')
    s = files[name].decode("utf8").replace("</p:spTree>", pic + button_xml(B, (E(10) - E(1.8)) // 2, E(6.56), E(1.8), E(.4)) + "</p:spTree>", 1)
    s = re.sub(r"<p:timing\b.*?</p:timing>|<p:timing/>", "", s, flags=re.S)
    anim = timing(V, B, ms); tail = s.rindex("</p:spTree>"); k = s.find("<p:extLst>", s.index("</p:cSld>", tail))     # timing goes after the color map and transition, before extLst
    k = k if k >= 0 else s.rindex("</p:sld>")
    files[name] = (s[:k] + anim + s[k:]).encode("utf8")
    ct = files["[Content_Types].xml"].decode("utf8")
    if 'Extension="mp4"' not in ct:
        ct = re.sub(r"(<Types[^>]*>)", r'\1<Default Extension="mp4" ContentType="video/mp4"/>', ct, count=1)
    files["[Content_Types].xml"] = ct.encode("utf8")


def restyle(files, date_txt):
    """Navy title band + cyan section tag + framed maps + footer on content slides; navy top bar in the master."""
    E = lambda inch: int(inch * EMU)
    m = files["ppt/slideMasters/slideMaster1.xml"].decode("utf8")
    bar = f'<a:srgbClr val="{NAVY}"/>' if STYLE == "broadcast" else '<a:srgbClr val="FFFFFF"/>'
    m = re.sub(r'(<p:cNvPr id="13" name="Google Shape;13;p30"/>.*?)<a:schemeClr val="accent1"/>',
               lambda mm: mm.group(1) + bar, m, count=1, flags=re.S)
    files["ppt/slideMasters/slideMaster1.xml"] = m.encode("utf8")
    pro = STYLE != "broadcast"
    run = (f'<a:rPr lang="en-US" sz="{2800 if pro else 3000}" b="1"><a:solidFill><a:srgbClr val="{NAVY if pro else "FFFFFF"}"/></a:solidFill>'
           f'<a:latin typeface="Arial"/><a:cs typeface="Arial"/></a:rPr>')
    for n, tag in SECTIONS.items():
        name = f"ppt/slides/slide{n}.xml"
        if name not in files:
            continue
        x = files[name].decode("utf8")
        rels = files[f"ppt/slides/_rels/slide{n}.xml.rels"].decode("utf8")
        # 1) remove small header pictures (old corner tags and thumbnails)
        def drop_header(pm):
            pic = pm.group(0)
            g = re.search(r'<a:off x="(-?\d+)" y="(-?\d+)"/>\s*<a:ext cx="(\d+)" cy="(\d+)"/>', pic)
            if g:
                gx, gy, gw, gh = map(int, g.groups())
                if gy < E(0.5) and (gh < E(0.65) or gx > E(7.5)):
                    rid = re.search(r'r:embed="([^"]+)"', pic).group(1)
                    nonlocal_rels.append(rid)
                    return ""
            return pic
        nonlocal_rels = []
        x = re.sub(r"<p:pic>.*?</p:pic>", drop_header, x, flags=re.S)
        for rid in nonlocal_rels:
            if f'r:embed="{rid}"' not in x:
                rels = re.sub(rf'<Relationship [^>]*Id="{rid}"[^>]*/>', "", rels)
        # 2) content pictures: below the band, above the footer, thin frame
        def frame(pm):
            pic = pm.group(0)
            g = re.search(r'<a:off x="(-?\d+)" y="(-?\d+)"/>\s*<a:ext cx="(\d+)" cy="(\d+)"/>', pic)
            if not g:
                return pic
            gx, gy, gw, gh = map(int, g.groups())
            top, bottom, right = E(1.3), E(7.0), E(9.75)
            if single:   # lone map: fill the content area, keep its shape
                s = min(E(9.3) / gw, E(5.6) / gh)
                nw, nh = int(gw * s), int(gh * s)
                pic = pic[:g.start()] + f'<a:off x="{(E(10) - nw) // 2}" y="{E(1.32) + (E(5.6) - nh) // 2}"/><a:ext cx="{nw}" cy="{nh}"/>' + pic[g.end():]
                if "<a:ln" not in pic:
                    pic = pic.replace("</p:spPr>", '<a:ln w="12700"><a:solidFill><a:srgbClr val="C9D3DD"/></a:solidFill></a:ln></p:spPr>', 1)
                return pic
            if gy < top:
                gy = top
            s = min(1.0, (bottom - gy) / gh, (right - max(gx, E(0.25))) / gw)
            nw, nh = int(gw * s), int(gh * s)
            gx = max(E(0.25), gx + (gw - nw) // 2)
            pic = pic[:g.start()] + f'<a:off x="{gx}" y="{gy}"/><a:ext cx="{nw}" cy="{nh}"/>' + pic[g.end():]
            if "<a:ln" not in pic:
                pic = pic.replace("</p:spPr>", '<a:ln w="12700"><a:solidFill><a:srgbClr val="C9D3DD"/></a:solidFill></a:ln></p:spPr>', 1)
            return pic
        texts = [sp for sp in re.findall(r"<p:sp>(?:(?!</p:sp>).)*?</p:sp>", x, flags=re.S)
                 if '<p:ph type="title"' not in sp and re.search(r"<a:t>[^<]*\S", sp)]
        single = len(re.findall(r"<p:pic>", x)) == 1 and not texts
        x = re.sub(r"<p:pic>.*?</p:pic>", frame, x, flags=re.S)
        # 3) title: white, bold, inside the band
        def title(sm):
            sp = sm.group(0)
            if '<p:ph type="title"' not in sp:
                # other text boxes that sit in the band move below it
                g = re.search(r'<a:off x="(-?\d+)" y="(-?\d+)"/>', sp)
                if g and int(g.group(2)) < E(1.25):
                    sp = sp.replace(g.group(0), f'<a:off x="{g.group(1)}" y="{E(1.3)}"/>', 1)
                return sp
            sp = re.sub(r"<p:spPr>.*?</p:spPr>", f'<p:spPr><a:xfrm><a:off x="{E(0.5) if pro else E(0.35)}" y="{E(0.52) if pro else E(0.1)}"/><a:ext cx="{E(9.0) if pro else E(7.0)}" cy="{E(0.6) if pro else E(0.95)}"/></a:xfrm>'
                        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></p:spPr>', sp, count=1, flags=re.S)
            sp = re.sub(r"<a:rPr[^>]*/>|<a:rPr[^>]*>.*?</a:rPr>", run, sp, flags=re.S)
            sp = re.sub(r'anchor="\w+"', 'anchor="t"' if pro else 'anchor="ctr"', sp)
            if pro:
                sp = re.sub(r"<a:bodyPr([^>]*?)(/?)>", lambda bm: "<a:bodyPr" + re.sub(r'\s[lrtb]Ins="\d+"', "", bm.group(1)) + ' lIns="0" tIns="0" rIns="0" bIns="0"' + bm.group(2) + ">", sp, count=1)
            return sp
        x = re.sub(r"<p:sp>(?:(?!</p:sp>).)*?</p:sp>", title, x, flags=re.S)
        # 4) band + tag (behind everything) and footer
        band = (f'<p:sp><p:nvSpPr><p:cNvPr id="9101" name="Title band"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>'
                f'<a:xfrm><a:off x="0" y="0"/><a:ext cx="{E(10)}" cy="{E(1.12)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
                f'<a:solidFill><a:srgbClr val="{NAVY}"/></a:solidFill><a:ln><a:noFill/></a:ln></p:spPr>'
                '<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody></p:sp>')
        tagsp = (f'<p:sp><p:nvSpPr><p:cNvPr id="9102" name="Section tag"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>'
                 f'<a:xfrm><a:off x="{E(7.45)}" y="{E(0.35)}"/><a:ext cx="{E(2.25)}" cy="{E(0.42)}"/></a:xfrm><a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom>'
                 f'<a:solidFill><a:srgbClr val="{CYAN}"/></a:solidFill><a:ln><a:noFill/></a:ln></p:spPr>'
                 '<p:txBody><a:bodyPr wrap="none" lIns="45720" tIns="0" rIns="45720" bIns="0" anchor="ctr"><a:noAutofit/></a:bodyPr><a:lstStyle/>'
                 f'<a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="en-US" sz="1200" b="1" spc="80"><a:solidFill><a:srgbClr val="{NAVY}"/></a:solidFill>'
                 f'<a:latin typeface="Arial"/></a:rPr><a:t>{tag}</a:t></a:r></a:p></p:txBody></p:sp>')
        foot = (f'<p:sp><p:nvSpPr><p:cNvPr id="9103" name="Footer"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr>'
                f'<a:xfrm><a:off x="{E(0.35)}" y="{E(7.1)}"/><a:ext cx="{E(9.3)}" cy="{E(0.3)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>'
                '<p:txBody><a:bodyPr wrap="none" lIns="0" tIns="0" rIns="0" bIns="0" anchor="ctr"><a:noAutofit/></a:bodyPr><a:lstStyle/>'
                f'<a:p><a:r><a:rPr lang="en-US" sz="900" spc="60"><a:solidFill><a:srgbClr val="6B7A8C"/></a:solidFill><a:latin typeface="Arial"/></a:rPr>'
                f'<a:t>BLUE WATER OUTLOOK  ·  WEEKLY WEATHER BRIEFING  ·  {date_txt.upper()}</a:t></a:r></a:p></p:txBody></p:sp>')
        if pro:
            eyebrow = "" if not tag else (f'<p:sp><p:nvSpPr><p:cNvPr id="9102" name="Section label"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr><p:spPr>'
                       f'<a:xfrm><a:off x="{E(0.5)}" y="{E(0.25)}"/><a:ext cx="{E(6.0)}" cy="{E(0.25)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>'
                       '<p:txBody><a:bodyPr wrap="none" lIns="0" tIns="0" rIns="0" bIns="0" anchor="b"><a:noAutofit/></a:bodyPr><a:lstStyle/>'
                       f'<a:p><a:r><a:rPr lang="en-US" sz="1100" b="1" spc="150"><a:solidFill><a:srgbClr val="{SLATE}"/></a:solidFill>'
                       f'<a:latin typeface="Arial"/></a:rPr><a:t>{tag}</a:t></a:r></a:p></p:txBody></p:sp>')
            x = x.replace("</p:spTree>", eyebrow + foot + "</p:spTree>", 1)
        else:
            x = x.replace("</p:grpSpPr>", "</p:grpSpPr>" + band, 1)
            x = x.replace("</p:spTree>", (tagsp if tag else "") + foot + "</p:spTree>", 1)
        files[name] = x.encode("utf8")
        files[f"ppt/slides/_rels/slide{n}.xml.rels"] = rels.encode("utf8")


def write_index(outdir, st):
    """Small download page: deck date, link, and any slides that kept last week's picture."""
    items = "".join(f"<li>{w}</li>" for w in st.get("warnings", []))
    note = (f'<p style="color:#c2410c"><b>Slides that kept last week&#39;s picture:</b></p><ul>{items}</ul>'
            if items else "<p>All maps updated.</p>")
    (outdir / "index.html").write_text(
        '<!doctype html><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">'
        "<title>BWO Weekly Weather Briefing</title>"
        '<body style="font-family:Arial,sans-serif;max-width:640px;margin:40px auto;padding:0 16px;color:#1f2933">'
        '<h1 style="color:#0f2a3d">BWO Weekly Weather Briefing</h1>'
        f'<p>Deck date: <b>{st.get("deck_date", "-")}</b></p>'
        '<p><a href="WWO_Weekly.pptx" style="font-size:20px;font-weight:bold;color:#0277bd">Download WWO_Weekly.pptx</a></p>'
        f"{note}</body>")


if __name__ == "__main__":
    main()
