"""Shared drawing helpers for EasyMoneySheets listing images (Pillow)."""
import subprocess
import tempfile
from pathlib import Path

from PIL import Image, ImageChops, ImageDraw, ImageFilter, ImageFont

FONTS = "/usr/share/fonts/opentype/inter/"
GREEN = (15, 81, 50)
GREEN2 = (22, 120, 74)
MINT = (52, 211, 153)
CREAM = (247, 243, 232)
GOLD = (244, 185, 66)
LINE = (214, 206, 186)
TEXT = (40, 40, 40)
WHITE = (255, 255, 255)
SOFT = (234, 247, 240)
GRAY = (110, 110, 110)
S = 2000


def font(weight, size):
    name = {"black": "Inter-Black", "xbold": "Inter-ExtraBold", "bold": "Inter-Bold",
            "semi": "Inter-SemiBold", "med": "Inter-Medium", "reg": "Inter-Regular"}[weight]
    return ImageFont.truetype(FONTS + name + ".otf", size)


# ---------------- screenshots ----------------
def render_pages(xlsx, dpi=220):
    """xlsx -> list of PIL images, one per printed page (LibreOffice -> PDF -> PNG)."""
    tmp = Path(tempfile.mkdtemp())
    subprocess.run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", str(tmp), str(xlsx)],
                   check=True, capture_output=True)
    pdf = next(tmp.glob("*.pdf"))
    subprocess.run(["pdftoppm", "-r", str(dpi), "-png", str(pdf), str(tmp / "p")], check=True)
    return [Image.open(p).convert("RGB") for p in sorted(tmp.glob("p-*.png"), key=lambda p: int(p.stem.split("-")[1]))]


def autocrop(img, pad=30, bg=WHITE):
    diff = ImageChops.difference(img, Image.new("RGB", img.size, bg))
    box = diff.convert("L").point(lambda v: 255 if v > 12 else 0).getbbox()
    if not box:
        return img
    l, t, r, b = box
    return img.crop((max(0, l - pad), max(0, t - pad), min(img.width, r + pad), min(img.height, b + pad)))


def fit(img, w, h):
    k = min(w / img.width, h / img.height)
    return img.resize((int(img.width * k), int(img.height * k)), Image.LANCZOS)


# ---------------- canvas & decor ----------------
def canvas(bg=CREAM, grid=True):
    im = Image.new("RGB", (S, S), bg)
    d = ImageDraw.Draw(im)
    if grid:
        c = tuple(max(0, v - 10) for v in bg)
        for x in range(0, S, 100):
            d.line([x, 0, x, S], fill=c, width=2)
        for y in range(0, S, 50):
            d.line([0, y, S, y], fill=c, width=2)
    return im


def shadow_paste(base, img, xy, radius=28, offset=(0, 18), opacity=90, corner=0):
    x, y = xy
    sh = Image.new("L", (img.width + radius * 4, img.height + radius * 4), 0)
    ImageDraw.Draw(sh).rounded_rectangle([radius * 2, radius * 2, radius * 2 + img.width, radius * 2 + img.height],
                                         radius=corner, fill=opacity)
    sh = sh.filter(ImageFilter.GaussianBlur(radius))
    black = Image.new("RGB", sh.size, (20, 40, 30))
    base.paste(black, (x - radius * 2 + offset[0], y - radius * 2 + offset[1]), sh)
    if corner:
        m = Image.new("L", img.size, 0)
        ImageDraw.Draw(m).rounded_rectangle([0, 0, img.width - 1, img.height - 1], radius=corner, fill=255)
        base.paste(img, (x, y), m)
    else:
        base.paste(img, (x, y))


def footer_band(im, text="EasyMoneySheets", h=90):
    d = ImageDraw.Draw(im)
    d.rectangle([0, S - h, S, S], fill=GREEN)
    d.text((S // 2, S - h // 2), text, font=font("xbold", 38), fill=WHITE, anchor="mm")


def title(im, text, y, size=120, color=GREEN, weight="black", max_w=1800):
    d = ImageDraw.Draw(im)
    f = font(weight, size)
    lines = wrap(d, text, f, max_w)
    for ln in lines:
        d.text((S // 2, y), ln, font=f, fill=color, anchor="mt")
        y += int(size * 1.12)
    return y


def wrap(d, text, f, max_w):
    words, lines, cur = text.split(), [], ""
    for w in words:
        t = (cur + " " + w).strip()
        if d.textlength(t, font=f) <= max_w:
            cur = t
        else:
            lines.append(cur)
            cur = w
    if cur:
        lines.append(cur)
    return lines


def pill(d, center, text, f, fg=GREEN, bg=GOLD, padx=36, pady=18):
    w = d.textlength(text, font=f)
    cx, cy = center
    h = f.size + pady * 2
    d.rounded_rectangle([cx - w / 2 - padx, cy - h / 2, cx + w / 2 + padx, cy + h / 2], radius=h / 2, fill=bg)
    d.text((cx, cy), text, font=f, fill=fg, anchor="mm")


# ---------------- device mockups ----------------
def laptop(screen_img, width):
    """Returns RGBA laptop mockup with screen_img on the screen."""
    sw = width * 0.84
    sh = sw * 0.625
    bez = width * 0.018
    h = int(sh + bez * 2 + width * 0.07)
    im = Image.new("RGBA", (width, h), (0, 0, 0, 0))
    d = ImageDraw.Draw(im)
    lx = (width - sw) / 2 - bez
    d.rounded_rectangle([lx, 0, lx + sw + bez * 2, sh + bez * 2], radius=bez * 1.6, fill=(34, 38, 36))
    scr = screen_fill(screen_img, int(sw), int(sh))
    im.paste(scr, (int(lx + bez), int(bez)))
    by = sh + bez * 2
    d.polygon([(0, by + width * 0.035), (width, by + width * 0.035), (width - width * 0.03, by + width * 0.07),
               (width * 0.03, by + width * 0.07)], fill=(170, 172, 170))
    d.rounded_rectangle([0, by, width, by + width * 0.04], radius=width * 0.01, fill=(206, 208, 206))
    d.rounded_rectangle([width / 2 - width * 0.08, by, width / 2 + width * 0.08, by + width * 0.014],
                        radius=width * 0.006, fill=(160, 162, 160))
    return im


def tablet(screen_img, width, landscape=True):
    h = int(width * (0.72 if landscape else 1.38))
    bez = int(width * 0.04)
    im = Image.new("RGBA", (width, h), (0, 0, 0, 0))
    d = ImageDraw.Draw(im)
    d.rounded_rectangle([0, 0, width - 1, h - 1], radius=bez * 1.4, fill=(34, 38, 36))
    scr = screen_fill(screen_img, width - bez * 2, h - bez * 2)
    m = Image.new("L", scr.size, 0)
    ImageDraw.Draw(m).rounded_rectangle([0, 0, scr.width - 1, scr.height - 1], radius=bez // 2, fill=255)
    im.paste(scr, (bez, bez), m)
    return im


def screen_fill(img, w, h):
    """Fit screenshot into a w x h screen: scale to width, crop top part, white fill."""
    k = w / img.width
    r = img.resize((w, int(img.height * k)), Image.LANCZOS)
    scr = Image.new("RGB", (w, h), WHITE)
    scr.paste(r.crop((0, 0, w, min(h, r.height))), (0, max(0, (h - r.height) // 2) if r.height < h else 0))
    return scr


def paste_rgba(base, im, xy, shadow=True):
    if shadow:
        a = im.split()[3]
        sh = Image.new("L", (im.width + 160, im.height + 160), 0)
        sh.paste(a.point(lambda v: 80 if v else 0), (80, 80))
        sh = sh.filter(ImageFilter.GaussianBlur(30))
        base.paste(Image.new("RGB", sh.size, (20, 40, 30)), (xy[0] - 80, xy[1] - 60), sh)
    base.paste(im, xy, im)


# ---------------- icons (drawn, no external assets) ----------------
def icon(d, kind, cx, cy, r, fg=WHITE, bg=GREEN2):
    d.ellipse([cx - r, cy - r, cx + r, cy + r], fill=bg)
    u = r / 10
    w = max(3, int(u * 1.1))
    if kind == "bars":
        for i, hgt in enumerate((3, 5, 7)):
            x = cx - 4.5 * u + i * 3.3 * u
            d.rounded_rectangle([x, cy + 4 * u - hgt * u, x + 2.3 * u, cy + 4 * u], radius=u * 0.4, fill=fg)
    elif kind == "list":
        for i in range(3):
            y = cy - 3.5 * u + i * 3.5 * u
            d.ellipse([cx - 5 * u, y - 0.8 * u, cx - 3.4 * u, y + 0.8 * u], fill=fg)
            d.rounded_rectangle([cx - 2.2 * u, y - 0.6 * u, cx + 5 * u, y + 0.6 * u], radius=u * 0.5, fill=fg)
    elif kind == "pie":
        d.pieslice([cx - 5 * u, cy - 5 * u, cx + 5 * u, cy + 5 * u], -90, 180, fill=fg)
        d.pieslice([cx - 4.4 * u, cy - 5.6 * u, cx + 5.6 * u, cy + 4.4 * u], 180, 270, fill=MINT)
    elif kind == "alert":
        d.polygon([(cx, cy - 5.5 * u), (cx + 5.5 * u, cy + 4.5 * u), (cx - 5.5 * u, cy + 4.5 * u)], fill=fg)
        d.rounded_rectangle([cx - 0.6 * u, cy - 2.2 * u, cx + 0.6 * u, cy + 1.6 * u], radius=u * 0.5, fill=bg)
        d.ellipse([cx - 0.7 * u, cy + 2.4 * u, cx + 0.7 * u, cy + 3.8 * u], fill=bg)
    elif kind == "coin":
        d.ellipse([cx - 5 * u, cy - 5 * u, cx + 5 * u, cy + 5 * u], fill=GOLD)
        d.text((cx, cy), "$", font=font("xbold", int(7.5 * u)), fill=GREEN, anchor="mm")
    elif kind == "check":
        d.line([(cx - 4.5 * u, cy), (cx - 1.2 * u, cy + 3.5 * u), (cx + 5 * u, cy - 3.5 * u)], fill=fg, width=int(w * 1.6), joint="curve")
    elif kind == "download":
        d.line([(cx, cy - 5 * u), (cx, cy + 2 * u)], fill=fg, width=int(w * 1.4))
        d.line([(cx - 3.2 * u, cy - 1 * u), (cx, cy + 2.4 * u), (cx + 3.2 * u, cy - 1 * u)], fill=fg, width=int(w * 1.4), joint="curve")
        d.line([(cx - 5 * u, cy + 4.6 * u), (cx + 5 * u, cy + 4.6 * u)], fill=fg, width=int(w * 1.4))
    elif kind == "edit":
        d.polygon([(cx + 2.5 * u, cy - 5 * u), (cx + 5 * u, cy - 2.5 * u), (cx - 2.5 * u, cy + 5 * u),
                   (cx - 5 * u, cy + 5 * u), (cx - 5 * u, cy + 2.5 * u)], fill=fg)
    elif kind == "sheet":
        d.rounded_rectangle([cx - 5 * u, cy - 5.5 * u, cx + 5 * u, cy + 5.5 * u], radius=u, fill=fg)
        d.rectangle([cx - 5 * u, cy - 5.5 * u + u, cx + 5 * u, cy - 2.5 * u], fill=MINT)
        for yy in (cy, cy + 2.6 * u):
            d.line([(cx - 4 * u, yy), (cx + 4 * u, yy)], fill=bg, width=max(2, int(u * 0.6)))
        d.line([(cx - 0.8 * u, cy - 2.5 * u), (cx - 0.8 * u, cy + 5 * u)], fill=bg, width=max(2, int(u * 0.6)))
    elif kind == "doc":
        d.rounded_rectangle([cx - 4 * u, cy - 5.5 * u, cx + 4 * u, cy + 5.5 * u], radius=u, fill=fg)
        for i in range(4):
            y = cy - 3 * u + i * 2.2 * u
            d.line([(cx - 2.6 * u, y), (cx + (2.6 if i < 3 else 0.5) * u, y)], fill=bg, width=max(2, int(u * 0.7)))
