"""
certificate_generator.py
-------------------------
Handles automatic, pixel-perfect DV Analytics workshop certificate rendering
using the built-in official DV Analytics template (zero manual template upload
required!), plus optional support for custom PNG/JPG/PDF templates.
Saves crisp single-page PDF certificates for email attachment.
"""

from functools import lru_cache
import os
import re
from typing import List, Optional, Tuple

from PIL import Image, ImageDraw, ImageFont, ImageStat

from workshop_templates import get_workshop_preset

try:
    import fitz  # PyMuPDF - only needed if a custom PDF template is uploaded
    HAS_FITZ = True
except Exception:
    HAS_FITZ = False

ASSETS_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "assets")
BUNDLED_FONT_PATH = os.path.join(ASSETS_DIR, "DejaVuSerif-Bold.ttf")
SERIF_BOLD_FONT_PATH = os.path.join(ASSETS_DIR, "DroidSerif-Bold.ttf")
SANS_BOLD_FONT_PATH = os.path.join(ASSETS_DIR, "Poppins-Bold.ttf")
SANS_REGULAR_FONT_PATH = os.path.join(ASSETS_DIR, "Sans-Regular.ttf")
OFFICIAL_BASE_TEMPLATE_PATH = os.path.join(ASSETS_DIR, "dv_certificate_base.jpg")
DEFAULT_NAME_COLOR = (27, 49, 110)  # #1B316E — Executive DV Analytics Navy
CERT_PALETTE_V2 = True


def sanitize_filename(name: str) -> str:
    """Turn a person's name into a safe filename fragment."""
    name = str(name).strip()
    name = re.sub(r"[^\w\s-]", "", name)   # drop punctuation
    name = re.sub(r"\s+", "_", name)       # spaces -> underscores
    return name or "Participant"


def get_font(font_path: Optional[str], size: int) -> ImageFont.FreeTypeFont:
    """Load a TTF font with safe fallbacks across Windows, macOS, and Linux."""
    candidates = []
    if font_path:
        candidates.append(font_path)
    candidates += [
        SERIF_BOLD_FONT_PATH,
        BUNDLED_FONT_PATH,
        "/usr/share/fonts/truetype/dejavu/DejaVuSerif-Bold.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf",
    ]
    for candidate in candidates:
        try:
            if candidate and os.path.exists(candidate):
                return ImageFont.truetype(candidate, size)
        except Exception:
            continue
    return ImageFont.load_default()


def _get_role_font(role: str, size: int) -> ImageFont.FreeTypeFont:
    """Load bundled typography for certificate elements (serif_bold, sans_bold, sans_regular)."""
    role_map = {
        "serif_bold": [SERIF_BOLD_FONT_PATH, BUNDLED_FONT_PATH],
        "sans_bold": [SANS_BOLD_FONT_PATH, SANS_REGULAR_FONT_PATH, BUNDLED_FONT_PATH],
        "sans_regular": [SANS_REGULAR_FONT_PATH, SANS_BOLD_FONT_PATH, BUNDLED_FONT_PATH],
    }
    for candidate in role_map.get(role, [BUNDLED_FONT_PATH]):
        if candidate and os.path.exists(candidate):
            try:
                return ImageFont.truetype(candidate, size)
            except Exception:
                continue
    return get_font(None, size)


def _fit_font_to_width(
    draw: ImageDraw.ImageDraw,
    text: str,
    role: str,
    max_size: int,
    min_size: int,
    max_width: float,
) -> ImageFont.FreeTypeFont:
    """Shrink font size smoothly if a long name or title exceeds max_width."""
    size = max_size
    while size >= min_size:
        font = _get_role_font(role, size)
        bbox = draw.textbbox((0, 0), text, font=font)
        if (bbox[2] - bbox[0]) <= max_width:
            return font
        size -= 2
    return _get_role_font(role, min_size)


@lru_cache(maxsize=2)
def load_official_base_image() -> Image.Image:
    """Load and cache the built-in official DV Analytics parchment base template."""
    if not os.path.exists(OFFICIAL_BASE_TEMPLATE_PATH):
        raise FileNotFoundError(
            f"Built-in certificate base image not found at {OFFICIAL_BASE_TEMPLATE_PATH}"
        )
    return Image.open(OFFICIAL_BASE_TEMPLATE_PATH).convert("RGB")


def _draw_centered_text(
    draw: ImageDraw.ImageDraw,
    text: str,
    cx: float,
    cy: float,
    font: ImageFont.FreeTypeFont,
    color: Tuple[int, int, int],
):
    """Draw single-line text centered visually on (cx, cy)."""
    bbox = draw.textbbox((0, 0), text, font=font)
    tw = bbox[2] - bbox[0]
    th = bbox[3] - bbox[1]
    x = cx - tw / 2.0 - bbox[0]
    y = cy - th / 2.0 - bbox[1]
    draw.text((x, y), text, font=font, fill=color)


def render_dv_workshop_certificate(
    name: str,
    workshop_key: str,
    workshop_date: str,
    *,
    name_color: Tuple[int, int, int] = DEFAULT_NAME_COLOR,
    name_font_scale: float = 1.0,
    trainer_name: str = "",
    org_head_name: str = "",
    custom_workshop_title: Optional[str] = None,
    custom_bullets: Optional[List[str]] = None,
) -> Image.Image:
    """
    Render an official, print-ready DV Analytics workshop certificate image
    matching the exact PowerPoint branding, layout, typography, and signature
    positions — with automatic Student Name, Workshop Title, Date, and Bullets.
    """
    base = load_official_base_image()
    img = base.copy()
    w, h = img.size
    draw = ImageDraw.Draw(img)

    preset = get_workshop_preset(workshop_key)
    ws_title = (custom_workshop_title or preset.get("certificate_title") or preset["title"]).strip()
    bullets = custom_bullets if custom_bullets is not None else preset.get("certificate_bullets", [])
    clean_name = str(name).strip()
    clean_date = str(workshop_date).strip()

    # Executive DV Analytics parchment typography palette
    deep_navy = (20, 34, 74)          # #14224A — Header & Workshop Title
    soft_slate = (79, 85, 101)        # #4F5565 — Supporting phrases
    slate_navy = (47, 61, 94)         # #2F3D5E — Date line
    lead_charcoal = (34, 41, 58)      # #22293A — Highlights lead-in
    accent_terracotta = (201, 73, 36) # #C94924 — DV Logo accent bullet dots
    bullet_ink = (45, 51, 64)         # #2D3340 — Bullet text
    sig_title_color = (26, 37, 66)    # #1A2542 — Signatory primary labels
    sig_sub_color = (90, 96, 112)     # #5A6070 — Signatory subtitles

    # 1. Header: CERTIFICATE OF PARTICIPATION (matches TextBox 33 @ y=0.290)
    header_font = _get_role_font("serif_bold", max(20, int(round(h * 0.044))))
    _draw_centered_text(draw, "CERTIFICATE OF PARTICIPATION", w * 0.500, h * 0.289, header_font, deep_navy)

    # 2. Subtitle: This is to certify that (matches TextBox 35 @ y=0.356)
    sub_font = _get_role_font("sans_regular", max(16, int(round(h * 0.0295))))
    _draw_centered_text(draw, "This is to certify that", w * 0.500, h * 0.356, sub_font, soft_slate)

    # 3. Participant Name — centered cleanly in the showcase zone (y=0.426)
    max_name_px = int(round(h * 0.056 * max(0.6, min(1.4, name_font_scale))))
    min_name_px = max(24, int(round(h * 0.028)))
    name_font = _fit_font_to_width(draw, clean_name, "serif_bold", max_name_px, min_name_px, w * 0.74)
    _draw_centered_text(draw, clean_name, w * 0.500, h * 0.426, name_font, name_color)

    # 4. Bridge line: has successfully participated in the workshop on
    _draw_centered_text(
        draw,
        "has successfully participated in the workshop on",
        w * 0.500,
        h * 0.491,
        sub_font,
        soft_slate,
    )

    # 5. Workshop Title
    ws_max_px = int(round(h * 0.048))
    ws_min_px = int(round(h * 0.026))
    ws_font = _fit_font_to_width(draw, ws_title, "serif_bold", ws_max_px, ws_min_px, w * 0.72)
    _draw_centered_text(draw, ws_title, w * 0.500, h * 0.549, ws_font, deep_navy)

    # 6. Dynamic Date line
    date_line = f"Held on ({clean_date}) at DV Analytics" if clean_date else "Conducted at DV Analytics"
    date_font = _get_role_font("sans_bold", max(16, int(round(h * 0.024))))
    _draw_centered_text(draw, date_line, w * 0.500, h * 0.603, date_font, slate_navy)

    # 7. Workshop highlights lead-in
    if bullets:
        lead_font = _get_role_font("sans_bold", max(14, int(round(h * 0.0205))))
        draw.text(
            (w * 0.185, h * 0.638),
            "During this workshop, the participant gained hands-on exposure to:",
            font=lead_font,
            fill=lead_charcoal,
        )

        # 8. Workshop bullet points (cleanly spaced well above signature line)
        bullet_x_dot = w * 0.198
        bullet_x_txt = w * 0.214
        max_bullet_w = w * 0.64
        start_y = h * 0.670
        line_step = h * 0.0275

        for idx, line in enumerate(bullets[:4]):
            text_line = str(line).strip()
            if not text_line:
                continue
            by = start_y + idx * line_step
            bf = _fit_font_to_width(
                draw, text_line, "sans_regular",
                int(round(h * 0.0210)), int(round(h * 0.0165)), max_bullet_w
            )
            dot_r = max(3, int(round(h * 0.0032)))
            dot_cy = by + h * 0.011
            draw.ellipse(
                [bullet_x_dot - dot_r, dot_cy - dot_r, bullet_x_dot + dot_r, dot_cy + dot_r],
                fill=accent_terracotta,
            )
            draw.text((bullet_x_txt, by), text_line, font=bf, fill=bullet_ink)

    # 9. Bottom Signatory Labels (aligned precisely under left & right signature lines)
    left_cx = w * ((1792535 + 1354984 / 2.0) / 10693400.0)
    right_cx = w * ((7373783 + 1354984 / 2.0) / 10693400.0)
    sig_name_font = _get_role_font("sans_bold", max(14, int(round(h * 0.021))))
    sig_role_font = _get_role_font("sans_regular", max(12, int(round(h * 0.0185))))

    if trainer_name.strip():
        _draw_centered_text(draw, trainer_name.strip(), left_cx, h * 0.868, sig_name_font, sig_title_color)
        _draw_centered_text(draw, "Lead Instructor", left_cx, h * 0.892, sig_role_font, sig_sub_color)
    else:
        _draw_centered_text(draw, "Lead Instructor", left_cx, h * 0.870, sig_name_font, sig_title_color)
        _draw_centered_text(draw, "DV Analytics", left_cx, h * 0.893, sig_role_font, sig_sub_color)

    if org_head_name.strip():
        _draw_centered_text(draw, org_head_name.strip(), right_cx, h * 0.868, sig_name_font, sig_title_color)
        _draw_centered_text(draw, "Director, DV Analytics", right_cx, h * 0.892, sig_role_font, sig_sub_color)
    else:
        _draw_centered_text(draw, "Director, DV Analytics", right_cx, h * 0.870, sig_name_font, sig_title_color)
        _draw_centered_text(draw, "Authorized Signatory", right_cx, h * 0.893, sig_role_font, sig_sub_color)

    return img


def generate_dv_workshop_certificate(
    name: str,
    workshop_key: str,
    workshop_date: str,
    output_dir: str,
    *,
    used_names: Optional[dict] = None,
    name_color: Tuple[int, int, int] = DEFAULT_NAME_COLOR,
    name_font_scale: float = 1.0,
    trainer_name: str = "",
    org_head_name: str = "",
) -> str:
    """
    Generate one official DV Analytics PDF certificate and save it to `output_dir`.
    Returns the output PDF path. Deduplicates filenames for duplicate student names.
    """
    os.makedirs(output_dir, exist_ok=True)
    used_names = used_names if used_names is not None else {}

    preset = get_workshop_preset(workshop_key)
    rendered = render_dv_workshop_certificate(
        name=name,
        workshop_key=preset["key"],
        workshop_date=workshop_date,
        name_color=name_color,
        name_font_scale=name_font_scale,
        trainer_name=trainer_name,
        org_head_name=org_head_name,
    )

    base = sanitize_filename(name)
    tag = sanitize_filename(preset.get("file_tag", ""))
    key_base = f"{base}_{tag}" if tag else base
    used_names[key_base] = used_names.get(key_base, 0) + 1
    suffix = "" if used_names[key_base] == 1 else f"_{used_names[key_base]}"
    filename = f"{key_base}{suffix}_Certificate.pdf"
    output_path = os.path.join(output_dir, filename)

    save_image_as_pdf(rendered, output_path)
    return output_path


# ---------------------------------------------------------------------------
# Custom-template helpers (retained for optional custom PNG/JPG/PDF overrides)
# ---------------------------------------------------------------------------

def suggest_name_position(template_img: Image.Image) -> float:
    """Auto-detect the best vertical position (0.0-1.0) to draw the participant's name."""
    w, h = template_img.size
    gray = template_img.convert("L")

    zone_top = int(h * 0.18)
    zone_bottom = int(h * 0.72)
    strip_left = int(w * 0.12)
    strip_right = int(w * 0.88)

    row_step = max(1, h // 400)
    row_scores = []
    for y in range(zone_top, zone_bottom, row_step):
        row = gray.crop((strip_left, y, strip_right, y + row_step))
        stat = ImageStat.Stat(row)
        mean = stat.mean[0]
        stddev = stat.stddev[0] if stat.stddev else 0.0
        is_blank = stddev < 18
        row_scores.append((y, is_blank, mean))

    runs = []
    current_run = []
    for y, is_blank, mean in row_scores:
        if is_blank:
            current_run.append(y)
        else:
            if current_run:
                runs.append(current_run)
            current_run = []
    if current_run:
        runs.append(current_run)

    min_gap_px = h * 0.05
    candidates = [r for r in runs if (r[-1] - r[0]) >= min_gap_px]

    if candidates:
        def score(run):
            length_pct = (run[-1] - run[0]) / h * 100
            center_pct = ((run[0] + run[-1]) / 2) / h * 100
            distance_from_center = abs(center_pct - 50)
            return length_pct - 0.6 * distance_from_center

        best_run = max(candidates, key=score)
        center_y = (best_run[0] + best_run[-1]) / 2
        return round(center_y / h, 3)

    return 0.52


def suggest_text_style(template_img: Image.Image, y_position_pct: float = 0.5):
    """Recommend a visible font size and contrasting text color for a custom template."""
    w, h = template_img.size
    font_size = max(28, min(260, round(h * 0.07)))

    band_top = max(0, int(h * y_position_pct - h * 0.06))
    band_bottom = min(h, int(h * y_position_pct + h * 0.06))
    band_left = int(w * 0.15)
    band_right = int(w * 0.85)
    if band_bottom <= band_top:
        band_bottom = band_top + 1

    region = template_img.crop((band_left, band_top, band_right, band_bottom)).convert("L")
    avg_brightness = ImageStat.Stat(region).mean[0]

    text_color = (8, 8, 64) if avg_brightness > 150 else (255, 255, 255)
    return font_size, text_color


def load_template_as_image(template_path: str) -> Image.Image:
    """Load a PNG/JPG template, or rasterize page 1 of a PDF template."""
    ext = os.path.splitext(template_path)[1].lower()
    if ext == ".pdf":
        if not HAS_FITZ:
            raise RuntimeError(
                "PyMuPDF (pymupdf) is required to use a PDF certificate template. "
                "Install it with: pip install pymupdf"
            )
        doc = fitz.open(template_path)
        page = doc[0]
        pix = page.get_pixmap(matrix=fitz.Matrix(2, 2))
        img_bytes = pix.tobytes("png")
        doc.close()
        from io import BytesIO
        return Image.open(BytesIO(img_bytes)).convert("RGB")
    return Image.open(template_path).convert("RGB")


def render_certificate_image(
    template_img: Image.Image,
    name: str,
    font_path: str = None,
    font_size: int = 60,
    text_color: tuple = (5, 3, 116),
    y_position_pct: float = 0.50,
    x_position_pct: float = 0.50,
    extra_fields: list = None,
) -> Image.Image:
    """Render `name` (and optional `extra_fields`) onto a custom template image."""
    img = template_img.copy()
    draw = ImageDraw.Draw(img)
    font = get_font(font_path, font_size)

    text = str(name).strip()
    bbox = draw.textbbox((0, 0), text, font=font)
    text_w = bbox[2] - bbox[0]
    text_h = bbox[3] - bbox[1]

    x = (img.width * x_position_pct) - (text_w / 2)
    y = (img.height * y_position_pct) - (text_h / 2)

    draw.text((x, y), text, font=font, fill=text_color)

    for field in (extra_fields or []):
        f_text = str(field.get("text", "")).strip()
        if not f_text:
            continue
        f_font_size = field.get("font_size") or max(12, font_size // 2)
        f_font = get_font(font_path, f_font_size)
        f_color = field.get("color", text_color)
        align = field.get("align", "center")

        f_bbox = draw.textbbox((0, 0), f_text, font=f_font)
        f_w = f_bbox[2] - f_bbox[0]
        f_h = f_bbox[3] - f_bbox[1]

        cx = img.width * field.get("x_pct", 0.5)
        cy = img.height * field.get("y_pct", 0.68)

        if align == "left":
            fx = cx
        elif align == "right":
            fx = cx - f_w
        else:
            fx = cx - f_w / 2
        fy = cy - f_h / 2

        draw.text((fx, fy), f_text, font=f_font, fill=f_color)

    return img


def save_image_as_pdf(img: Image.Image, output_path: str):
    """Save a PIL image as a single-page print-quality PDF."""
    rgb_img = img.convert("RGB")
    rgb_img.save(output_path, "PDF", resolution=170.0)


def generate_certificate(
    template_img: Image.Image,
    name: str,
    output_dir: str,
    font_path: str = None,
    font_size: int = 60,
    text_color: tuple = (5, 3, 116),
    y_position_pct: float = 0.50,
    x_position_pct: float = 0.50,
    used_names: dict = None,
    extra_fields: list = None,
    filename_tag: str = "",
) -> str:
    """Generate one certificate from a custom template image and save it as PDF."""
    os.makedirs(output_dir, exist_ok=True)
    used_names = used_names if used_names is not None else {}

    rendered = render_certificate_image(
        template_img, name, font_path, font_size, text_color, y_position_pct,
        x_position_pct=x_position_pct, extra_fields=extra_fields,
    )

    base = sanitize_filename(name)
    tag = sanitize_filename(filename_tag) if filename_tag else ""
    key_base = f"{base}_{tag}" if tag else base
    used_names[key_base] = used_names.get(key_base, 0) + 1
    suffix = "" if used_names[key_base] == 1 else f"_{used_names[key_base]}"
    filename = f"{key_base}{suffix}_Certificate.pdf"
    output_path = os.path.join(output_dir, filename)

    save_image_as_pdf(rendered, output_path)
    return output_path
