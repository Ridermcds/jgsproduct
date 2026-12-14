import os
import io
import re
import math
import time
import random
import zipfile
import textwrap
import openpyxl
import requests
from PIL import Image, ImageDraw, ImageFont, ImageOps, ImageEnhance

try:
    from duckduckgo_search import DDGS
except ImportError:
    DDGS = None

# ==============================================================================
# KONFIGURASI UTAMA
# ==============================================================================
EXCEL_INPUT = "mass_update_media_info_380848301_20261214174504.xlsx"
EXCEL_OUTPUT = "mass_update_media_SIAP_UPLOAD.xlsx"
OUTPUT_DIR = "output_covers"

BASE_URL = "https://raw.githubusercontent.com/Ridermcds/jgsproduct/main/output_covers"

# Set angka (misal 5) untuk tes dulu; ganti ke None untuk jalankan semua 1.155 game
TEST_LIMIT = None

# Set True jika ingin menimpa gambar lama di output_covers; False untuk auto-resume
OVERWRITE_EXISTING = False

# Teks & Branding Cover
SUBTITLE_TEXT = "MASUK LIBRARY"
BADGE_TEXT = "STEAM"
SHOP_LINE_1 = "JOSHUA"
SHOP_LINE_2 = "GAMING SHOP"

# Struktur Kolom File Shopee Media Info
START_ROW = 7
COL_ID = 1             # Kolom A: Kode Produk
COL_NAME = 3           # Kolom C: Nama Produk
COL_CATEGORY = 4       # Kolom D: Kategori
COL_COVER = 5          # Kolom E: Foto Sampul
COL_SCREENSHOTS = list(range(6, 14))  # Kolom F-M: Foto Produk 1 s/d 8

# ID Produk yang otomatis di-skip (non-game / etalase khusus)
SKIP_IDS = {
    "52523005577",  # Google Gemini AI Plus 6 Bulan Akun Pribadi
    "45373089274",  # Google Gemini AI Pro 3 Bulan Akun Pribadi
    "46454230051",  # REQUEST GAME - joshuagamingshop
}

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36"
    )
}

os.makedirs(OUTPUT_DIR, exist_ok=True)


# ==============================================================================
# 1. LOADER EXCEL SHOPEE (FIX BUG activePane="bottom_left" DI OPENPYXL)
# ==============================================================================
def load_shopee_workbook(path):
    """Membuka template Excel Shopee tanpa error XML activePane pada openpyxl."""
    buf = io.BytesIO()
    with zipfile.ZipFile(path, "r") as zin, zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename.startswith("xl/worksheets/") and item.filename.endswith(".xml"):
                text = data.decode("utf-8")
                text = text.replace('activePane="bottom_left"', 'activePane="bottomLeft"')
                text = text.replace('activePane="bottom_right"', 'activePane="bottomRight"')
                text = text.replace('activePane="top_left"', 'activePane="topLeft"')
                text = text.replace('activePane="top_right"', 'activePane="topRight"')
                data = text.encode("utf-8")
            zout.writestr(item, data)
    buf.seek(0)
    return openpyxl.load_workbook(buf)


# ==============================================================================
# 2. PEMBERSIHAN JUDUL & SMART QUERY STEAM
# ==============================================================================
EDITION_PATTERN = re.compile(
    r"\b("
    r"director'?s\s+cut|enhanced\s+edition|definitive\s+edition|remastered|"
    r"complete\s+edition|ultimate\s+edition|deluxe\s+edition|gold\s+edition|"
    r"special\s+edition|anniversary\s+edition|history\s+edition|digital\s+deluxe|"
    r"game\s+of\s+the\s+year|goty|hd\s+remaster|hd\s+collection|collection"
    r")\b",
    flags=re.IGNORECASE,
)


def bersihkan_judul(raw_title):
    """
    Mengembalikan (display_title, search_queries):
    - display_title : Judul rapi untuk ditulis di cover (tanpa '- PC Game' & '(Hypervisor)').
    - search_queries: Daftar variasi query berurutan agar pencarian Steam jauh lebih akurat.
    """
    teks = str(raw_title).strip()
    teks = re.sub(r"\s*-\s*PC\s*(Game|Port)\s*$", "", teks, flags=re.IGNORECASE)
    teks = re.sub(r"\s*\(Hypervisor\)\s*", " ", teks, flags=re.IGNORECASE)
    display_title = re.sub(r"\s+", " ", teks).strip()

    base = display_title.split("/")[0].strip()
    base = re.sub(r"\s*\((Classic|\d{4})\)\s*", " ", base, flags=re.IGNORECASE)
    base = re.sub(r"\s+", " ", base).strip()

    queries = []
    if base:
        queries.append(base)

    # Fallback 1: hapus embel-embel edisi (misal "Yakuza 0 Director's Cut" -> "Yakuza 0")
    no_edition = EDITION_PATTERN.sub("", base)
    no_edition = re.sub(r"[:\-–—]+\s*$", "", no_edition)
    no_edition = re.sub(r"\s+", " ", no_edition).strip()
    if no_edition and no_edition not in queries:
        queries.append(no_edition)

    # Fallback 2: jika judul sangat panjang (>4 kata), coba 3 kata pertama
    words = no_edition.split()
    if len(words) > 4:
        short_q = " ".join(words[:3])
        if short_q not in queries:
            queries.append(short_q)

    return display_title, queries


# ==============================================================================
# 3. AUTO-TRIM LETTERBOX & AUTO-CROP POSTER LAMA
# ==============================================================================
def trim_letterbox(img, std_thresh=11.0, diff_thresh=20.0, max_crop_ratio=0.38):
    """
    Memotong otomatis bar abu-abu/hitam/putih (letterbox padding) pada sisi
    atas/bawah/kiri/kanan gambar sebelum di-fit ke 1000x1000.
    """
    rgb = img.convert("RGB")
    w, h = rgb.size
    scale = min(1.0, 300.0 / max(w, h))
    sw, sh = max(1, int(w * scale)), max(1, int(h * scale))
    small = rgb.resize((sw, sh), Image.Resampling.BILINEAR)
    px = small.load()

    def row_stats(y):
        rs = [px[x, y][0] for x in range(sw)]
        gs = [px[x, y][1] for x in range(sw)]
        bs = [px[x, y][2] for x in range(sw)]
        mr, mg, mb = sum(rs) / sw, sum(gs) / sw, sum(bs) / sw
        vr = sum((v - mr) ** 2 for v in rs) / sw
        vg = sum((v - mg) ** 2 for v in gs) / sw
        vb = sum((v - mb) ** 2 for v in bs) / sw
        return (mr, mg, mb), max(vr ** 0.5, vg ** 0.5, vb ** 0.5)

    def col_stats(x):
        rs = [px[x, y][0] for y in range(sh)]
        gs = [px[x, y][1] for y in range(sh)]
        bs = [px[x, y][2] for y in range(sh)]
        mr, mg, mb = sum(rs) / sh, sum(gs) / sh, sum(bs) / sh
        vr = sum((v - mr) ** 2 for v in rs) / sh
        vg = sum((v - mg) ** 2 for v in gs) / sh
        vb = sum((v - mb) ** 2 for v in bs) / sh
        return (mr, mg, mb), max(vr ** 0.5, vg ** 0.5, vb ** 0.5)

    def color_dist(c1, c2):
        return max(abs(c1[0] - c2[0]), abs(c1[1] - c2[1]), abs(c1[2] - c2[2]))

    top = 0
    ref_top, st_top = row_stats(0)
    if st_top < std_thresh:
        for y in range(int(sh * max_crop_ratio)):
            m, st = row_stats(y)
            if st < std_thresh and color_dist(m, ref_top) < diff_thresh:
                top = y + 1
            else:
                break

    bottom = sh
    ref_bot, st_bot = row_stats(sh - 1)
    if st_bot < std_thresh:
        for y in range(sh - 1, int(sh * (1.0 - max_crop_ratio)), -1):
            m, st = row_stats(y)
            if st < std_thresh and color_dist(m, ref_bot) < diff_thresh:
                bottom = y
            else:
                break

    left = 0
    ref_left, st_left = col_stats(0)
    if st_left < std_thresh:
        for x in range(int(sw * max_crop_ratio)):
            m, st = col_stats(x)
            if st < std_thresh and color_dist(m, ref_left) < diff_thresh:
                left = x + 1
            else:
                break

    right = sw
    ref_right, st_right = col_stats(sw - 1)
    if st_right < std_thresh:
        for x in range(sw - 1, int(sw * (1.0 - max_crop_ratio)), -1):
            m, st = col_stats(x)
            if st < std_thresh and color_dist(m, ref_right) < diff_thresh:
                right = x
            else:
                break

    c_left = int((left / sw) * w) + (4 if left > 0 else 0)
    c_top = int((top / sh) * h) + (4 if top > 0 else 0)
    c_right = int((right / sw) * w) - (4 if right < sw else 0)
    c_bottom = int((bottom / sh) * h) - (4 if bottom < sh else 0)

    if c_right - c_left < w * 0.40 or c_bottom - c_top < h * 0.35:
        return rgb
    return rgb.crop((c_left, c_top, c_right, c_bottom))


def _first_run(indices):
    """Mengambil cluster indeks berurutan pertama (tepi luar)."""
    if not indices:
        return []
    run = [indices[0]]
    for idx in indices[1:]:
        if idx <= run[-1] + 2:
            run.append(idx)
        else:
            break
    return run


def _last_run(indices):
    """Mengambil cluster indeks berurutan terakhir (tepi luar)."""
    if not indices:
        return []
    run = [indices[-1]]
    for idx in reversed(indices[:-1]):
        if idx >= run[-1] - 2:
            run.append(idx)
        else:
            break
    return list(reversed(run))


def extract_inner_poster(old_cov):
    """Deteksi border putih pada cover lama dan crop tepat di DALAMNYA (anti double border)."""
    rgb = old_cov.convert("RGB")
    w, h = rgb.size
    small = rgb.resize((400, 400), Image.Resampling.BILINEAR)
    px = small.load()

    def is_white(x, y):
        r, g, b = px[x, y]
        return r > 180 and g > 180 and b > 180

    row_white = [sum(1 for x in range(10, 260) if is_white(x, y)) for y in range(400)]
    col_white = [sum(1 for y in range(50, 370) if is_white(x, y)) for x in range(400)]

    top_run = _first_run([y for y in range(40, 150) if row_white[y] > 120])
    bot_run = _last_run([y for y in range(260, 385) if row_white[y] > 120])
    left_run = _first_run([x for x in range(10, 100) if col_white[x] > 140])
    right_run = _last_run([x for x in range(140, 270) if col_white[x] > 140])

    if top_run and bot_run and left_run and right_run:
        y1 = top_run[-1] + 4
        y2 = bot_run[0] - 4
        x1 = left_run[-1] + 4
        x2 = right_run[0] - 4
        if x2 - x1 > 80 and y2 - y1 > 100:
            return rgb.crop((
                int((x1 / 400) * w),
                int((y1 / 400) * h),
                int((x2 / 400) * w),
                int((y2 / 400) * h),
            ))

    # Fallback inset aman jika template lama tidak ber-border putih
    return rgb.crop((int(w * 0.08), int(h * 0.24), int(w * 0.51), int(h * 0.82)))


# ==============================================================================
# 4. PENGAMBILAN GAMBAR (PRIORITAS STEAM FULL-BLEED -> SHOPEE TRIMMED -> FALLBACK)
# ==============================================================================
def download_image(url, timeout=10):
    if not url:
        return None
    try:
        resp = requests.get(str(url).strip(), headers=HEADERS, timeout=timeout)
        if resp.status_code == 200:
            return Image.open(io.BytesIO(resp.content)).convert("RGB")
    except Exception:
        return None
    return None


def find_steam_appid(search_queries):
    """Mencari AppID Steam dengan beberapa variasi query fallback."""
    for q in search_queries:
        try:
            url = (
                f"https://store.steampowered.com/api/storesearch/"
                f"?term={requests.utils.quote(q)}&cc=US&l=en"
            )
            res = requests.get(url, headers=HEADERS, timeout=10).json()
            items = res.get("items", [])
            if items:
                return items[0]["id"]
        except Exception:
            continue
    return None


def fetch_game_images(search_queries, screenshot_urls, old_cover_url):
    """
    Prioritas:
    1. Steam API: poster vertikal 600x900 + screenshot/hero full-bleed HD (tanpa bar abu-abu).
    2. Shopee CDN (Kolom F-M): hanya fallback background, otomatis di-trim bar letterbox-nya.
    3. DuckDuckGo Image Search: fallback game non-Steam.
    4. Crop otomatis sisi dalam border putih cover lama (Kolom E) sebagai opsi terakhir.
    """
    poster_img = None
    bg_img = None

    # A. Prioritas Utama: Steam API (poster vertikal + background full-bleed HD)
    app_id = find_steam_appid(search_queries)
    if app_id:
        poster_img = download_image(
            f"https://cdn.akamai.steamstatic.com/steam/apps/{app_id}/library_600x900.jpg"
        )
        # Coba ambil screenshot HD acak dari Steam appdetails
        try:
            detail_url = f"https://store.steampowered.com/api/appdetails?appids={app_id}"
            d_resp = requests.get(detail_url, headers=HEADERS, timeout=10).json()
            app_data = d_resp.get(str(app_id), {}).get("data", {})
            ss_list = app_data.get("screenshots", [])
            if ss_list:
                random.shuffle(ss_list)
                for ss in ss_list[:3]:
                    bg_img = download_image(ss.get("path_full"))
                    if bg_img is not None:
                        break
            if bg_img is None and app_data.get("background_raw"):
                bg_img = download_image(app_data["background_raw"])
        except Exception:
            pass

        # Fallback key-art lebar Steam jika appdetails tidak punya screenshot
        if bg_img is None:
            bg_img = download_image(
                f"https://cdn.akamai.steamstatic.com/steam/apps/{app_id}/library_hero.jpg"
            )

    # B. Fallback Background: Foto Produk 1-8 (Kolom F-M) Shopee + auto-trim letterbox
    if bg_img is None:
        valid_ss = [str(u).strip() for u in screenshot_urls if u and str(u).strip().startswith("http")]
        random.shuffle(valid_ss)
        for ss_url in valid_ss[:3]:
            fetched = download_image(ss_url)
            if fetched is not None:
                bg_img = trim_letterbox(fetched)
                break

    # C. Fallback DuckDuckGo jika masih ada yang kosong (game non-Steam)
    if (poster_img is None or bg_img is None) and DDGS is not None and search_queries:
        try:
            with DDGS() as ddgs:
                results = list(ddgs.images(f"{search_queries[0]} PC game artwork wallpaper", max_results=6))
                random.shuffle(results)
                for item in results:
                    fetched = download_image(item.get("image"), timeout=8)
                    if fetched is None:
                        continue
                    if poster_img is None:
                        poster_img = trim_letterbox(fetched)
                    elif bg_img is None:
                        bg_img = trim_letterbox(fetched)
                    if poster_img is not None and bg_img is not None:
                        break
        except Exception:
            pass

    # D. Fallback terakhir poster: crop presisi di dalam border putih cover lama (Kolom E)
    if poster_img is None and old_cover_url:
        old_cov = download_image(old_cover_url)
        if old_cov is not None:
            poster_img = extract_inner_poster(old_cov)
            if bg_img is None:
                bg_img = poster_img.copy()

    if poster_img is None and bg_img is not None:
        poster_img = bg_img.copy()
    if bg_img is None and poster_img is not None:
        bg_img = poster_img.copy()

    # Pastikan background selalu bebas letterbox bar sebelum dirender
    if bg_img is not None:
        bg_img = trim_letterbox(bg_img)

    return poster_img, bg_img


# ==============================================================================
# 5. HELPER DESAIN, FONT, LOGO D-PAD HOLLOW & LOGO STEAM
# ==============================================================================
def load_font(size):
    candidates = [
        "Montserrat-Regular.ttf",
        "Montserrat-Medium.ttf",
        "C:/Windows/Fonts/GOTHIC.TTF",
        "C:/Windows/Fonts/segoeui.ttf",
        "C:/Windows/Fonts/arial.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
    ]
    for path in candidates:
        if os.path.exists(path):
            return ImageFont.truetype(path, size)
    return ImageFont.load_default()


def get_dominant_color(img):
    """Mengambil warna dominan yang cukup gelap & kaya warna agar tint tidak terlihat pudar/abu-abu."""
    small = img.resize((50, 50))
    pixels = list(small.getdata())
    # Utamakan piksel yang punya saturasi warna (bukan abu-abu polos)
    colorful = [p for p in pixels if (max(p) - min(p)) > 25 and 25 < sum(p) / 3 < 210]
    pool = colorful if len(colorful) >= 30 else [p for p in pixels if 25 < sum(p) / 3 < 210]
    if not pool:
        return (75, 18, 22)
    r = sum(p[0] for p in pool) // len(pool)
    g = sum(p[1] for p in pool) // len(pool)
    b = sum(p[2] for p in pool) // len(pool)
    return (int(r * 0.45), int(g * 0.45), int(b * 0.45))


def get_tracked_width(draw, text, font, tracking):
    if not text:
        return 0
    return sum(draw.textlength(ch, font=font) for ch in text) + tracking * (len(text) - 1)


def draw_tracked_text(draw, pos, text, font, fill=(242, 242, 242), tracking=6):
    x, y = pos
    for ch in text:
        draw.text((x, y), ch, font=font, fill=fill)
        x += draw.textlength(ch, font=font) + tracking


def draw_tracked_text_right(draw, right_x, y, text, font, fill=(242, 242, 242), tracking=6):
    total_w = get_tracked_width(draw, text, font, tracking)
    draw_tracked_text(draw, (right_x - total_w, y), text, font, fill=fill, tracking=tracking)


def fit_font_for_width(draw, text, base_size, tracking, max_width):
    size = base_size
    while size > 18:
        font = load_font(size)
        if get_tracked_width(draw, text, font, tracking) <= max_width:
            return font
        size -= 2
    return load_font(18)


def draw_dpad_logo(canvas, right_x=950, top_y=69, size=86, color=(146, 71, 245, 255)):
    """Logo D-Pad ungu hollow (garis luar) rata kanan atas; pakai dpad_logo.png jika tersedia."""
    x = right_x - size
    y = top_y

    if os.path.exists("dpad_logo.png"):
        icon = Image.open("dpad_logo.png").convert("RGBA").resize((size, size), Image.Resampling.LANCZOS)
        canvas.alpha_composite(icon, (x, y))
        return

    scale = 4
    S = size * scale
    c = S / 2.0
    sw = 7 * scale
    r = sw / 2.0

    gap = 10.5 * scale
    tip_h = 10.5 * scale
    rect_h = 17.5 * scale
    half_w = 11.5 * scale

    base_pts = [
        (0, -gap),
        (-half_w, -(gap + tip_h)),
        (-half_w, -(gap + tip_h + rect_h)),
        (half_w, -(gap + tip_h + rect_h)),
        (half_w, -(gap + tip_h)),
    ]

    layer = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    d = ImageDraw.Draw(layer)
    rotations = [
        lambda px, py: (px, py),
        lambda px, py: (-py, px),
        lambda px, py: (-px, -py),
        lambda px, py: (py, -px),
    ]

    for rot in rotations:
        pts = [(c + rot(px, py)[0], c + rot(px, py)[1]) for px, py in base_pts]
        for i in range(len(pts)):
            d.line([pts[i], pts[(i + 1) % len(pts)]], fill=color, width=int(sw))
        for vx, vy in pts:
            d.ellipse([vx - r, vy - r, vx + r, vy + r], fill=color)

    final_icon = layer.resize((size, size), Image.Resampling.LANCZOS)
    canvas.alpha_composite(final_icon, (x, y))


def _tangent_quad(x1, y1, r1, x2, y2, r2):
    dx, dy = x2 - x1, y2 - y1
    dist = math.hypot(dx, dy)
    nx, ny = -dy / dist, dx / dist
    return [
        (x1 + nx * r1, y1 + ny * r1),
        (x1 - nx * r1, y1 - ny * r1),
        (x2 - nx * r2, y2 - ny * r2),
        (x2 + nx * r2, y2 + ny * r2),
    ]


def draw_steam_logo(canvas, x, y, size=62):
    """Logo Steam di kiri bawah; otomatis pakai steam_logo.png jika ada di folder yang sama."""
    if os.path.exists("steam_logo.png"):
        icon = Image.open("steam_logo.png").convert("RGBA").resize((size, size), Image.Resampling.LANCZOS)
        canvas.alpha_composite(icon, (x, y))
        return

    scale = 4
    S = size * scale
    cx, cy = S * 0.5, S * 0.5
    R = S * 0.48

    badge = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    b_draw = ImageDraw.Draw(badge)
    for row in range(S):
        t = row / S
        r_col = int(20 + (42 - 20) * t)
        g_col = int(35 + (115 - 35) * t)
        b_col = int(60 + (175 - 60) * t)
        b_draw.line([(0, row), (S, row)], fill=(r_col, g_col, b_col, 255))

    gear = Image.new("RGBA", (S, S), (0, 0, 0, 0))
    g_draw = ImageDraw.Draw(gear)

    x1, y1 = cx + 0.22 * R, cy - 0.18 * R
    r1_out, r1_in, r1_dot = 0.27 * R, 0.15 * R, 0.085 * R

    x2, y2 = cx - 0.05 * R, cy + 0.23 * R
    r2_out, r2_in, r2_dot = 0.19 * R, 0.10 * R, 0.05 * R

    x0, y0 = cx - 1.05 * R, cy + 0.02 * R
    r0, r2_arm = 0.09 * R, 0.14 * R

    g_draw.polygon(_tangent_quad(x0, y0, r0, x2, y2, r2_arm), fill=(255, 255, 255, 255))
    g_draw.polygon(_tangent_quad(x1, y1, r1_out, x2, y2, r2_out), fill=(255, 255, 255, 255))
    g_draw.ellipse([x1 - r1_out, y1 - r1_out, x1 + r1_out, y1 + r1_out], fill=(255, 255, 255, 255))
    g_draw.ellipse([x2 - r2_out, y2 - r2_out, x2 + r2_out, y2 + r2_out], fill=(255, 255, 255, 255))

    g_draw.ellipse([x1 - r1_in, y1 - r1_in, x1 + r1_in, y1 + r1_in], fill=(0, 0, 0, 0))
    g_draw.ellipse([x2 - r2_in, y2 - r2_in, x2 + r2_in, y2 + r2_in], fill=(0, 0, 0, 0))

    g_draw.ellipse([x1 - r1_dot, y1 - r1_dot, x1 + r1_dot, y1 + r1_dot], fill=(255, 255, 255, 255))
    g_draw.ellipse([x2 - r2_dot, y2 - r2_dot, x2 + r2_dot, y2 + r2_dot], fill=(255, 255, 255, 255))

    combined = Image.alpha_composite(badge, gear)
    mask = Image.new("L", (S, S), 0)
    m_draw = ImageDraw.Draw(mask)
    m_draw.ellipse([cx - R, cy - R, cx + R, cy + R], fill=255)
    combined.putalpha(mask)

    final_logo = combined.resize((size, size), Image.Resampling.LANCZOS)
    canvas.alpha_composite(final_logo, (x, y))


def render_cover(display_title, poster_img, bg_img, save_path):
    """Merender cover 1000x1000 full-bleed sesuai layout Joshua Gaming Shop."""
    W, H = 1000, 1000
    LEFT_MARGIN = 56
    RIGHT_MARGIN = 950
    tint_color = get_dominant_color(poster_img)

    # 1. Background penuh 1000x1000 + kontras & tint gelap sinematik
    bg = ImageOps.fit(bg_img, (W, H), method=Image.Resampling.LANCZOS)
    bg = ImageEnhance.Contrast(bg).enhance(1.10)
    bg = ImageEnhance.Brightness(bg).enhance(0.50)
    tint_layer = Image.new("RGB", (W, H), tint_color)
    canvas = Image.blend(bg, tint_layer, alpha=0.40).convert("RGBA")

    # 2. Panel vertikal gelap di sisi kiri (295px)
    overlay = Image.new("RGBA", (W, H), (0, 0, 0, 0))
    ov_draw = ImageDraw.Draw(overlay)
    ov_draw.rectangle([0, 0, 295, H], fill=(12, 4, 6, 165))
    canvas = Image.alpha_composite(canvas, overlay)

    # 3. Poster vertikal kiri + border putih 8px
    box_x, box_y = LEFT_MARGIN, 216
    box_w, box_h = 479, 629
    fitted_poster = ImageOps.fit(poster_img, (box_w, box_h), method=Image.Resampling.LANCZOS)
    canvas.paste(fitted_poster, (box_x, box_y))

    # 4. Logo D-Pad (kanan atas) & Logo Steam (kiri bawah)
    draw_dpad_logo(canvas, right_x=RIGHT_MARGIN, top_y=69, size=86)
    logo_size = 62
    logo_y = 902
    draw_steam_logo(canvas, LEFT_MARGIN, logo_y, size=logo_size)

    draw = ImageDraw.Draw(canvas)
    draw.rectangle([box_x, box_y, box_x + box_w, box_y + box_h], outline="white", width=8)

    f_top = load_font(21)
    f_shop = load_font(22)
    f_badge = load_font(26)

    # 5. Branding kiri atas
    draw_tracked_text(draw, (LEFT_MARGIN, 70), "WINDOWS", f_top, tracking=7)
    draw_tracked_text(draw, (LEFT_MARGIN, 100), "GAMES", f_top, tracking=7)
    draw.line([(LEFT_MARGIN, 134), (LEFT_MARGIN + 22, 134)], fill=(242, 242, 242), width=2)

    # 6. Judul game kanan tengah (auto-wrap hingga 3 baris & auto-fit)
    title_x = 605
    max_title_w = RIGHT_MARGIN - title_x
    wrapped_lines = textwrap.wrap(display_title.upper(), width=12)[:3]
    curr_y = 385 if len(wrapped_lines) <= 2 else 335

    for idx, line in enumerate(wrapped_lines):
        base_sz = 42 if idx == 0 else 34
        f_line = fit_font_for_width(draw, line, base_sz, tracking=6, max_width=max_title_w)
        draw_tracked_text(draw, (title_x, curr_y), line, f_line, tracking=6)
        curr_y += 56 if idx == 0 else 48

    # Garis pemisah & Subtitle ("MASUK LIBRARY")
    curr_y += 34
    draw.line([(title_x, curr_y), (title_x + 36, curr_y)], fill=(242, 242, 242), width=3)
    curr_y += 34
    f_sub = fit_font_for_width(draw, SUBTITLE_TEXT, 25, tracking=5, max_width=max_title_w)
    draw_tracked_text(draw, (title_x, curr_y), SUBTITLE_TEXT, f_sub, tracking=5)

    # 7. Teks "STEAM" rata tengah vertikal terhadap logo
    bbox = draw.textbbox((0, 0), BADGE_TEXT, font=f_badge)
    text_h = bbox[3] - bbox[1]
    badge_y = logo_y + (logo_size - text_h) // 2 - bbox[1]
    draw_tracked_text(draw, (LEFT_MARGIN + logo_size + 22, badge_y), BADGE_TEXT, f_badge, tracking=7)

    # 8. Branding toko kanan bawah (rata kanan sejajar logo D-Pad)
    draw_tracked_text_right(draw, RIGHT_MARGIN, 906, SHOP_LINE_1, f_shop, tracking=6)
    draw_tracked_text_right(draw, RIGHT_MARGIN, 938, SHOP_LINE_2, f_shop, tracking=6)

    canvas.convert("RGB").save(save_path, "JPEG", quality=90, optimize=True)


# ==============================================================================
# 6. EKSEKUSI BATCH DARI EXCEL SHOPEE
# ==============================================================================
def main():
    print(f"Membuka file Excel: {EXCEL_INPUT} ...")
    wb = load_shopee_workbook(EXCEL_INPUT)
    ws = wb.active

    processed = 0
    skipped = 0
    failed = []

    for row in range(START_ROW, ws.max_row + 1):
        product_id = ws.cell(row=row, column=COL_ID).value
        raw_name = ws.cell(row=row, column=COL_NAME).value
        category = str(ws.cell(row=row, column=COL_CATEGORY).value or "")

        if not product_id or not raw_name:
            continue

        sku = str(product_id).strip()

        if sku in SKIP_IDS or "Softwares" in category or "REQUEST GAME" in str(raw_name).upper():
            skipped += 1
            print(f"[SKIP NON-GAME] Row {row} | {sku} | {raw_name}")
            continue

        if TEST_LIMIT is not None and processed >= TEST_LIMIT:
            break

        display_title, search_queries = bersihkan_judul(raw_name)
        filename = f"{sku}.jpg"
        out_path = os.path.join(OUTPUT_DIR, filename)

        if not OVERWRITE_EXISTING and os.path.exists(out_path):
            ws.cell(row=row, column=COL_COVER).value = f"{BASE_URL}/{filename}"
            processed += 1
            continue

        screenshot_urls = [ws.cell(row=row, column=c).value for c in COL_SCREENSHOTS]
        old_cover_url = ws.cell(row=row, column=COL_COVER).value

        poster_img, bg_img = fetch_game_images(search_queries, screenshot_urls, old_cover_url)
        if poster_img is None:
            failed.append(f"Row {row} | {sku} | {raw_name} -> queries: {search_queries}")
            print(f"[GAGAL] Row {row} | {display_title}")
            continue

        render_cover(display_title, poster_img, bg_img, out_path)
        ws.cell(row=row, column=COL_COVER).value = f"{BASE_URL}/{filename}"
        processed += 1
        print(f"[{processed}] OK -> {display_title} ({filename})")

        if processed % 50 == 0:
            wb.save(EXCEL_OUTPUT)
            print(f"--- Progres disimpan sementara ({processed} game) ---")

        time.sleep(0.35)

    wb.save(EXCEL_OUTPUT)
    print("\n=== SELESAI ===")
    print(f"Berhasil diproses  : {processed} game")
    print(f"Dilewati (non-game): {skipped} produk")
    print(f"Gagal gambar       : {len(failed)} game")
    print(f"File Excel baru    : {EXCEL_OUTPUT}")

    if failed:
        with open("gagal_cover.txt", "w", encoding="utf-8") as f:
            f.write("\n".join(failed))
        print("Daftar game yang gagal dicatat di: gagal_cover.txt")


if __name__ == "__main__":
    main()