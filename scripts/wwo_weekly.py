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
            cards.append({"name": p["name"], "icon": p.get("icon"), "hi": p.get("temperature"),
                          "lo": n.get("temperature") if n else None, "text": p.get("shortForecast", ""),
                          "pop": (p.get("probabilityOfPrecipitation") or {}).get("value")})
            i += 2 if n else 1
        else:
            cards.append({"name": p["name"], "icon": p.get("icon"), "hi": None, "lo": p.get("temperature"),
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
        if c["hi"] is not None:
            d.text((x + cw / 2, y0 + 118), f"{c['hi']}°F", fill=BLUE, font=font(19, True), anchor="mt")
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


def forecast_full(f):
    """Cards + daily high/low chart (slides 17, 20, 21)."""
    W, H = 1060, 820
    img = Image.new("RGB", (W, H), "white"); d = ImageDraw.Draw(img)
    d.text((12, 14), f"Source: NWS {f['office']} office · near {f['label']}", fill=MUTE, font=font(17))
    d.text((W - 12, 14), updated_text(f["updated"]), fill=BLUE, font=font(15), anchor="ra")
    d.text((W - 12, 40), "Full forecast on weather.gov ›", fill=BLUE, font=font(15), anchor="ra")
    d.line([12, 70, W - 12, 70], fill=LINE)
    cards = day_cards(f["periods"])
    draw_cards(d, img, cards, 12, 90, W - 24)
    d.text((12, 340), "Daily Temperatures", fill=INK, font=font(20, True))
    d.text((12, 370), "Daily highs and lows from the National Weather Service forecast", fill=MUTE, font=font(14))
    # chart
    hs = [c["hi"] for c in cards]; ls = [c["lo"] for c in cards]
    vals = [v for v in hs + ls if v is not None]
    if vals:
        lo, hi = (min(vals) // 10) * 10 - 10, (max(vals) // 10) * 10 + 10
        cx0, cx1, cy0, cy1 = 70, W - 40, 420, 770
        for t in range(int(lo), int(hi) + 1, 10):
            y = cy1 - (t - lo) / (hi - lo) * (cy1 - cy0)
            d.line([cx0, y, cx1, y], fill=LINE); d.text((cx0 - 10, y), f"{t}°", fill=MUTE, font=font(14), anchor="rm")
        n = len(cards); xs = [cx0 + 30 + k * (cx1 - cx0 - 60) / max(n - 1, 1) for k in range(n)]
        for series, col, dy in ((hs, RED, -12), (ls, LOWC, 14)):
            pts = [(xs[k], cy1 - (v - lo) / (hi - lo) * (cy1 - cy0)) for k, v in enumerate(series) if v is not None]
            if len(pts) > 1:
                d.line(pts, fill=col, width=3)
            for (x, y), v in zip(pts, [v for v in series if v is not None]):
                d.ellipse([x - 5, y - 5, x + 5, y + 5], fill=col)
                d.text((x, y + dy), f"{v}°", fill=INK, font=font(16), anchor="mb" if dy < 0 else "mt")
        for k, c in enumerate(cards):
            d.text((xs[k], cy1 + 16), c["name"][:3] if k else "Today", fill=MUTE, font=font(14), anchor="mt")
        d.line([cx0 + 10, 400, cx0 + 40, 400], fill=RED, width=3); d.text((cx0 + 48, 400), "High", fill=INK, font=font(15), anchor="lm")
        d.line([cx0 + 110, 400, cx0 + 140, 400], fill=LOWC, width=3); d.text((cx0 + 148, 400), "Low", fill=INK, font=font(15), anchor="lm")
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

    def job(n, media, what, make):
        try:
            put(n, media, make(), what)
        except Exception as e:  # noqa: BLE001
            warn(f"slide {n} ({what}) kept last week's picture: {e}")

    # --- Last week
    job(7, "image11.png", "7-day precipitation (HPRCC/ACIS)", lambda: get_image(f"{HPRCC}/7dPDataUS.png"))
    def nohrsc72():
        c = []
        for k in range(0, 4):
            day = (NOW - timedelta(days=k)).astimezone(timezone.utc)
            for hh in ("12", "00"):
                t = day.replace(hour=int(hh), minute=0, second=0, microsecond=0)
                if t <= NOW:
                    c.append(f"https://www.nohrsc.noaa.gov/snowfall/data/{t:%Y%m}/sfav2_CONUS_72h_{t:%Y%m%d}{hh}.png")
        return first_image(c)[0]
    job(8, "image12.png", "72-hour snowfall analysis (NOHRSC)", nohrsc72)
    job(9, "image13.png", "7-day temperature departure (HPRCC/ACIS)", lambda: get_image(f"{HPRCC}/7dTDeptUS.png"))
    job(10, "image14.png", "Days 3-7 hazards outlook (BWO)", lambda: local_or_url("docs/days3-7.png", SITE + "days3-7.png"))
    job(11, "image17.png", "Significant river flood outlook (NWS)", lambda: local_or_url("docs/mirror/National_FHO.png", "https://www.weather.gov/images/owp/FHO/National/National_FHO.png"))
    # --- Pattern
    job(12, "image19.gif", "6-10 day 500 mb heights & anomalies (CPC)", lambda: get_image(f"{CPC}/predictions/610day/610day.03.gif"))
    job(13, "image20.png", "Arctic Oscillation forecast (CPC)", lambda: get_image(f"{CPC}/precip/CWlink/daily_ao_index/ao.gefs.sprd2.png"))
    job(13, "image21.png", "NAO forecast (CPC)", lambda: get_image(f"{CPC}/precip/CWlink/pna/nao.gefs.sprd2.png"))
    job(13, "image22.png", "PNA forecast (CPC)", lambda: get_image(f"{CPC}/precip/CWlink/pna/pna.gefs.sprd2.png"))
    job(14, "image23.png", "high temperature departure (NWS NDFD)", lambda: get_image(f"{ERH}/CONUS_maxt_dep.png"))
    job(14, "image24.png", "6-10 day temperature outlook (CPC)", lambda: get_image(f"{CPC}/predictions/610day/610temp.new.gif"))
    job(14, "image25.png", "8-14 day temperature outlook (CPC)", lambda: get_image(f"{CPC}/predictions/814day/814temp.new.gif"))
    job(15, "image26.gif", "7-day precipitation forecast (WPC)", lambda: get_image("https://www.wpc.ncep.noaa.gov/qpf/p168i.gif"))
    job(16, "image27.png", "3-day snowfall forecast (NWS NDFD)", lambda: get_image(f"{ERH}/CONUS_Snow.png"))
    job(19, "image29.png", "6-10 / 8-14 day outlooks (CPC)", lambda: grid([
        ("6 – 10 Day Temperature", get_image(f"{CPC}/predictions/610day/610temp.new.gif")),
        ("8 – 14 Day Temperature", get_image(f"{CPC}/predictions/814day/814temp.new.gif")),
        ("6 – 10 Day Precipitation", get_image(f"{CPC}/predictions/610day/610prcp.new.gif")),
        ("8 – 14 Day Precipitation", get_image(f"{CPC}/predictions/814day/814prcp.new.gif"))], 2, 390, 300))
    job(19, "image30.png", "Week 3-4 outlooks (CPC)", lambda: grid([
        ("Weeks 3 and 4 Temperature", get_image(f"{CPC}/predictions/WK34/gifs/WK34temp.gif")),
        ("Weeks 3 and 4 Precipitation", get_image(f"{CPC}/predictions/WK34/gifs/WK34prcp.gif"))], 2, 400, 300))
    job(23, "image43.png", "1-month and 3-month outlooks (CPC)", lambda: grid([
        ("1 Month Temperature", get_image(f"{CPC}/predictions/30day/off15_temp.gif")),
        ("1 Month Precipitation", get_image(f"{CPC}/predictions/30day/off15_prcp.gif")),
        ("3 Month Temperature", get_image(f"{CPC}/predictions/long_range/lead01/off01_temp.gif")),
        ("3 Month Precipitation", get_image(f"{CPC}/predictions/long_range/lead01/off01_prcp.gif"))], 2, 400, 300))

    # --- Town forecasts (NWS)
    fcs = {}
    for label, lat, lon in TOWNS:
        try:
            fcs[label] = town_forecast(label, lat, lon)
        except Exception as e:  # noqa: BLE001
            warn(f"{label}: NWS forecast unavailable, kept last week's pictures ({e})")
    full = {17: "image28.png", 20: "image31.png", 21: "image32.png"}
    strip = {24: "image44.png", 25: "image45.png", 26: "image46.png"}
    for k, (label, _, _) in enumerate(TOWNS[:3]):
        if label in fcs:
            s = list(full)[k]; job(s, full[s], f"7-day forecast near {label}", lambda f=fcs[label]: forecast_full(f))
            s = list(strip)[k]; job(s, strip[s], f"7-day cards near {label}", lambda f=fcs[label]: forecast_strip(f))
    if TOWNS[0][0] in fcs and fcs[TOWNS[0][0]]["grid"]:
        for s in (5, 18):
            job(s, "image8.png", f"wind-gust table near {TOWNS[0][0]}", lambda f=fcs[TOWNS[0][0]]: wind_table(f))

    # --- Dates
    date_txt = f"{TODAY:%B} {TODAY.day}, {TODAY.year}"
    for n in range(1, 6):
        x = re.sub(r"(<a:t>)(January|February|March|April|May|June|July|August|September|October|November|December) \d{1,2}, \d{4}(</a:t>)",
                   rf"\g<1>{date_txt}\g<3>", slide_xml(n))
        files[f"ppt/slides/slide{n}.xml"] = x.encode("utf8")
    iss = cpc_issue_day()
    labels = [f"Today, {md(TODAY)}",
              span(iss + timedelta(days=6), iss + timedelta(days=10)),
              span(iss + timedelta(days=8), iss + timedelta(days=14))]
    x = slide_xml(14)
    texts = re.findall(r"<a:t>([^<]*)</a:t>", x)
    olds = [t for t in texts if re.search(r"[A-Z][a-z]{2} \d{1,2}\s*[-–]", t)]
    for old, new in zip(olds, labels):
        x = x.replace(f"<a:t>{old}</a:t>", f"<a:t>{new}</a:t>", 1)
    files["ppt/slides/slide14.xml"] = x.encode("utf8")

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
    print(f"Wrote {out}  ({len(warnings)} warning(s))")


if __name__ == "__main__":
    main()

