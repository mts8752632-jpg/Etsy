"""Listing images 2000x2000 for product 01 (Monthly Budget Planner).
Image 01 is a plain real render of the spreadsheet (Etsy rule), the rest are branded mockups
built only from real renders of the same file.
Run:  python3 tools/images_01_monthly_budget.py
"""
from pathlib import Path

from PIL import ImageDraw

from ems_img import (CREAM, GOLD, GRAY, GREEN, GREEN2, LINE, MINT, S, SOFT, TEXT, WHITE, autocrop, canvas, fit,
                     font, footer_band, icon, laptop, paste_rgba, pill, render_pages, shadow_paste, tablet, title,
                     wrap)

ROOT = Path(__file__).resolve().parents[1]
DIR = ROOT / "listings/01-monthly-budget"
OUT = DIR / "images"
OUT.mkdir(parents=True, exist_ok=True)

pages = render_pages(DIR / "01-monthly-budget.xlsx", dpi=240)
start, dash, budget, trans, settings = (autocrop(pages[0]), autocrop(pages[1]), autocrop(pages[2]),
                                        autocrop(pages[3]), autocrop(pages[-1]))
dash_top = autocrop(dash.crop((0, 0, dash.width, int(dash.height * 0.47))))
dash_charts = autocrop(dash.crop((0, int(dash.height * 0.55), dash.width, dash.height)))


def save(im, n):
    p = OUT / f"{n:02d}.png"
    im.save(p, optimize=True)
    print("saved", p, im.size)


# ---------- 01: real screenshot, nothing added ----------
im = canvas(WHITE, grid=False)
shot = fit(budget, 1940, 1940)
im.paste(shot, ((S - shot.width) // 2, (S - shot.height) // 2))
save(im, 1)

# ---------- 02: cover ----------
im = canvas()
d = ImageDraw.Draw(im)
y = title(im, "Monthly Budget Planner", 110, 132, max_w=1900)
d.text((S // 2, y + 10), "Spreadsheet Template for Google Sheets & Excel", font=font("semi", 60), fill=GREEN2, anchor="mt")
LY = y + 130
lap = laptop(dash, 1500)
paste_rgba(im, lap, ((S - lap.width) // 2 - 130, LY))
tab = tablet(budget, 720)
paste_rgba(im, tab, (S - tab.width - 70, LY + lap.height - tab.height + 40))
pill(d, (S // 2, 1745), "INSTANT DOWNLOAD  •  EXAMPLE DATA INCLUDED", font("xbold", 46))
footer_band(im)
save(im, 2)

# ---------- 03: features ----------
im = canvas()
d = ImageDraw.Draw(im)
y = title(im, "Everything You Need", 110, 130)
d.text((S // 2, y + 5), "to plan and track your monthly budget", font=font("semi", 56), fill=GREEN2, anchor="mt")
feats = [
    ("bars", "Planned vs Actual", "Set a plan for every category and see the real numbers next to it."),
    ("list", "Expense Log", "Add each purchase once - totals by category fill in automatically."),
    ("pie", "Dashboard & Charts", "Income, expenses, left over and savings rate on one page."),
    ("alert", "Over-Budget Alerts", "Categories you overspend turn red, with a progress bar for each."),
    ("coin", "Balance & Savings Rate", "See money left to budget, ending balance and savings rate."),
]
cy = 470
for kind, head, body in feats:
    d.rounded_rectangle([140, cy, S - 140, cy + 250], radius=36, fill=WHITE, outline=LINE, width=3)
    icon(d, kind, 290, cy + 125, 82)
    d.text((420, cy + 58), head, font=font("xbold", 62), fill=GREEN)
    fy = cy + 140
    for ln in wrap(d, body, font("med", 42), 1380):
        d.text((420, fy), ln, font=font("med", 42), fill=TEXT)
        fy += 52
    cy += 280
footer_band(im)
save(im, 3)

# ---------- 04: dashboard close-up ----------
im = canvas()
d = ImageDraw.Draw(im)
y = title(im, "Your Month at a Glance", 110, 130)
d.text((S // 2, y + 5), "The dashboard and charts update automatically", font=font("semi", 56), fill=GREEN2, anchor="mt")
top = fit(dash_top, 1800, 800)
card_y = 420
shadow_paste(im, top, ((S - top.width) // 2, card_y), corner=20)
ch = fit(dash_charts, 1800, 760)
shadow_paste(im, ch, ((S - ch.width) // 2, card_y + top.height + 60), corner=20)
footer_band(im)
save(im, 4)

# ---------- 05: what's included ----------
im = canvas()
d = ImageDraw.Draw(im)
title(im, "What's Included", 110, 130)
items = [("sheet", "1 spreadsheet file (.xlsx)", "for Microsoft Excel and Google Sheets"),
         ("doc", "PDF how-to guide", "download, open and start in minutes"),
         ("check", "Example month filled in", "see how it works, then clear it")]
iy = 320
for kind, head, sub in items:
    icon(d, kind, 250, iy + 60, 62)
    d.text((350, iy + 8), head, font=font("xbold", 56), fill=GREEN)
    d.text((350, iy + 76), sub, font=font("med", 40), fill=GRAY)
    iy += 165
d.text((S // 2, 840), "5 TABS INSIDE", font=font("black", 52), fill=GREEN2, anchor="mt")
d.text((S // 2, 910), "Start Here  •  Dashboard  •  Budget  •  Transactions  •  Settings", font=font("med", 38), fill=GRAY, anchor="mt")
thumbs = [("Start Here", start), ("Dashboard", dash), ("Budget", budget), ("Transactions", trans)]
tw, th = 820, 360
for i, (lab, img) in enumerate(thumbs):
    x = 130 + (i % 2) * (tw + 60)
    yy = 1000 + (i // 2) * (th + 95)
    card = img.crop((0, 0, img.width, min(img.height, int(img.width * th / tw))))
    card = fit(card, tw, th)
    bg = canvas(WHITE, grid=False).crop((0, 0, tw, th))
    bg.paste(card, ((tw - card.width) // 2, 0))
    shadow_paste(im, bg, (x, yy), radius=18, offset=(0, 10), corner=16)
    d.text((x + tw // 2, yy + th + 18), lab, font=font("xbold", 42), fill=GREEN, anchor="mt")
footer_band(im)
save(im, 5)

# ---------- 06: compatibility ----------
im = canvas()
d = ImageDraw.Draw(im)
y = title(im, "Works in Google Sheets & Microsoft Excel", 120, 118, max_w=1700)
lap = laptop(budget, 1300)
paste_rgba(im, lap, (120, y + 80))
tab = tablet(dash, 640, landscape=False)
paste_rgba(im, tab, (S - tab.width - 150, y + 120))
badges = [("download", "Instant download"), ("check", "No subscription"), ("sheet", "Mac & PC")]
bf = font("xbold", 46)
widths = [150 + d.textlength(lab, font=bf) for _, lab in badges]
gap = 90
bx = (S - sum(widths) - gap * (len(badges) - 1)) / 2
for (kind, lab), w in zip(badges, widths):
    icon(d, kind, bx + 62, 1640, 62)
    d.text((bx + 150, 1640), lab, font=bf, fill=GREEN, anchor="lm")
    bx += w + gap
footer_band(im)
save(im, 6)

# ---------- 07: how it works ----------
im = canvas()
d = ImageDraw.Draw(im)
title(im, "How It Works", 110, 130)
steps = [("download", "Download", "Buy and download the files from your Etsy purchases (web browser)."),
         ("sheet", "Open", "Open the .xlsx in Excel or import it into Google Sheets."),
         ("edit", "Fill In", "Type your numbers in the cream cells - everything else updates automatically.")]
sy = 330
for n, (kind, head, body) in enumerate(steps, 1):
    d.rounded_rectangle([140, sy, S - 140, sy + 300], radius=40, fill=WHITE, outline=LINE, width=3)
    d.ellipse([190, sy + 90, 310, sy + 210], fill=GOLD)
    d.text((250, sy + 150), str(n), font=font("black", 72), fill=GREEN, anchor="mm")
    icon(d, kind, 440, sy + 150, 78)
    d.text((570, sy + 70), head, font=font("black", 70), fill=GREEN)
    fy = sy + 165
    for ln in wrap(d, body, font("med", 44), 1240):
        d.text((570, fy), ln, font=font("med", 44), fill=TEXT)
        fy += 54
    sy += 340
tr = fit(trans.crop((0, 0, trans.width, int(trans.width * 0.33))), 1720, 520)
shadow_paste(im, tr, ((S - tr.width) // 2, 1360), corner=16)
footer_band(im)
save(im, 7)
