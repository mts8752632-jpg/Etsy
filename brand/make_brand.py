from PIL import Image, ImageDraw, ImageFont

F = "/usr/share/fonts/opentype/inter/"
GREEN = (15, 81, 50)
GREEN2 = (22, 120, 74)
MINT = (52, 211, 153)
CREAM = (247, 243, 232)
GOLD = (244, 185, 66)
LINE = (214, 206, 186)


def font(name, size):
    return ImageFont.truetype(F + name, size)


def draw_icon(d, x, y, s):
    """Spreadsheet card with rising bars and a coin. (x, y) top-left, s = size."""
    u = s / 100
    # sheet card
    d.rounded_rectangle([x + 14*u, y + 18*u, x + 80*u, y + 86*u], radius=7*u, fill=CREAM)
    # header row
    d.rounded_rectangle([x + 14*u, y + 18*u, x + 80*u, y + 32*u], radius=7*u, fill=GREEN2)
    d.rectangle([x + 14*u, y + 26*u, x + 80*u, y + 32*u], fill=GREEN2)
    # grid lines
    for gx in (36, 58):
        d.line([x + gx*u, y + 32*u, x + gx*u, y + 86*u], fill=LINE, width=max(1, int(1.2*u)))
    for gy in (46, 60, 74):
        d.line([x + 14*u, y + gy*u, x + 80*u, y + gy*u], fill=LINE, width=max(1, int(1.2*u)))
    # rising bars
    bars = [(20, 64), (42, 52), (64, 38)]
    for bx, top in bars:
        d.rounded_rectangle([x + bx*u, y + top*u, x + (bx + 11)*u, y + 80*u], radius=2*u, fill=MINT)
    # coin
    cx, cy, r = x + 78*u, y + 24*u, 15*u
    d.ellipse([cx - r, cy - r, cx + r, cy + r], fill=GOLD, outline=GREEN, width=int(2.5*u))
    f = font("Inter-ExtraBold.otf", int(19*u))
    d.text((cx, cy + 0.5*u), "$", font=f, fill=GREEN, anchor="mm")


# ---------- shop icon 500x500 ----------
S = 4
W = 500 * S
img = Image.new("RGB", (W, W), GREEN)
d = ImageDraw.Draw(img)
draw_icon(d, W*0.06, W*0.05, W*0.88)
img.resize((500, 500), Image.LANCZOS).save("/home/claude/brand/EasyMoneySheets_shop_icon_500.png")

# ---------- big banner 3360x840 ----------
S = 2
BW, BH = 3360 * S, 840 * S
b = Image.new("RGB", (BW, BH), CREAM)
d = ImageDraw.Draw(b)
# faint spreadsheet grid background
for gx in range(0, BW, 120 * S):
    d.line([gx, 0, gx, BH], fill=(236, 230, 214), width=2*S)
for gy in range(0, BH, 60 * S):
    d.line([0, gy, BW, gy], fill=(236, 230, 214), width=2*S)
# green band at bottom
d.rectangle([0, BH - 40*S, BW, BH], fill=GREEN)

title = font("Inter-Black.otf", 150 * S)
tag = font("Inter-SemiBold.otf", 64 * S)
sub = font("Inter-Medium.otf", 46 * S)

icon_size = 400 * S
t1 = "EasyMoneySheets"
t2 = "Budget, debt & business spreadsheets"
t3 = "Google Sheets + Excel  •  Instant download"
tw = max(d.textlength(t1, font=title), d.textlength(t2, font=tag))
gap = 70 * S
total = icon_size + gap + tw
x0 = (BW - total) / 2
iy = (BH - 40*S - icon_size) / 2
d.rounded_rectangle([x0, iy, x0 + icon_size, iy + icon_size], radius=60*S, fill=GREEN)
draw_icon(d, x0 + icon_size*0.06, iy + icon_size*0.05, icon_size*0.88)

tx = x0 + icon_size + gap
cy = (BH - 40*S) / 2
d.text((tx, cy - 95*S), "Easy", font=title, fill=GREEN, anchor="ls")
ew = d.textlength("Easy", font=title)
d.text((tx + ew, cy - 95*S), "Money", font=title, fill=GREEN2, anchor="ls")
mw = d.textlength("Money", font=title)
d.text((tx + ew + mw, cy - 95*S), "Sheets", font=title, fill=GREEN, anchor="ls")
d.text((tx, cy + 25*S), t2, font=tag, fill=(40, 40, 40), anchor="ls")
d.text((tx, cy + 115*S), t3, font=sub, fill=(110, 104, 90), anchor="ls")
b.resize((3360, 840), Image.LANCZOS).save("/home/claude/brand/EasyMoneySheets_banner_3360x840.png")
print("done")
