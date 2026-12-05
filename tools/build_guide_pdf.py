"""Build shared/How-to-use-EasyMoneySheets.pdf (one guide reused by every product).

HTML -> PDF through headless Chromium, using the Inter brand font.
Run:  python3 tools/build_guide_pdf.py
"""
import base64
from pathlib import Path

import shutil
import subprocess

ROOT = Path(__file__).resolve().parents[1]
OUT = ROOT / "shared/How-to-use-EasyMoneySheets.pdf"
FONTS = Path("/usr/share/fonts/opentype/inter")
logo = base64.b64encode((ROOT / "brand/EasyMoneySheets_shop_icon_500.png").read_bytes()).decode()


def face(name, weight):
    return (f"@font-face{{font-family:Inter;font-weight:{weight};"
            f"src:url('file://{FONTS / name}') format('opentype');}}")


CSS = "".join(face(n, w) for n, w in [("Inter-Regular.otf", 400), ("Inter-Medium.otf", 500),
                                      ("Inter-SemiBold.otf", 600), ("Inter-ExtraBold.otf", 800),
                                      ("Inter-Black.otf", 900)]) + """
@page { size: Letter; margin: 0; }
* { box-sizing: border-box; }
body { margin: 0; font-family: Inter; color: #282828; font-size: 10.5pt; line-height: 1.45; }
.page { width: 8.5in; height: 11in; padding: 0.55in 0.7in; position: relative; background: #fff; page-break-after: always; }
.page:last-child { page-break-after: auto; }
.top { display: flex; align-items: center; gap: 14px; background: #0F5132; color: #fff;
       margin: -0.55in -0.7in 22px; padding: 22px 0.7in; }
.top img { width: 58px; height: 58px; border-radius: 10px; }
.top .brand { font-weight: 900; font-size: 22pt; letter-spacing: -0.5px; }
.top .tag { font-weight: 500; font-size: 10pt; color: #CFEFDF; }
h1 { font-weight: 900; font-size: 22pt; color: #0F5132; margin: 0 0 4px; letter-spacing: -0.5px; }
.lead { color: #555; margin: 0 0 18px; }
h2 { font-weight: 800; font-size: 12.5pt; color: #fff; background: #16784A; padding: 6px 12px;
     border-radius: 6px; margin: 16px 0 8px; display: flex; gap: 10px; align-items: center; }
h2 .n { background: #F4B942; color: #0F5132; border-radius: 50%; width: 22px; height: 22px;
        display: inline-flex; align-items: center; justify-content: center; font-size: 11pt; }
ol, ul { margin: 4px 0 4px 0; padding-left: 22px; }
li { margin: 3px 0; }
b { font-weight: 600; }
.path { font-weight: 600; color: #0F5132; background: #F7F3E8; padding: 1px 6px; border-radius: 4px; white-space: nowrap; }
.note { background: #F7F3E8; border-left: 4px solid #F4B942; padding: 9px 12px; border-radius: 4px; margin: 10px 0; }
.legend { display: flex; gap: 16px; margin: 6px 0; }
.sw { display: inline-block; width: 16px; height: 16px; border: 1px solid #D6CEBA; vertical-align: -3px; margin-right: 6px; }
.foot { position: absolute; bottom: 0.45in; left: 0.7in; right: 0.7in; border-top: 2px solid #0F5132;
        padding-top: 8px; font-size: 8.5pt; color: #6B6B6B; display: flex; justify-content: space-between; }
"""

HEAD = f"""<div class="top"><img src="data:image/png;base64,{logo}">
<div><div class="brand">EasyMoneySheets</div><div class="tag">Simple spreadsheets for your money</div></div></div>"""

HTML = f"""<!DOCTYPE html><html><head><meta charset="utf-8"><style>{CSS}</style></head><body>
<div class="page">{HEAD}
<h1>How to use your template</h1>
<p class="lead">Thank you for your purchase! This guide shows how to download your spreadsheet and open it
in Microsoft Excel or Google Sheets. It takes about 2 minutes.</p>

<h2><span class="n">1</span>Download your files from Etsy</h2>
<ol>
<li>Open <b>etsy.com</b> in a web browser on a computer. <b>The Etsy mobile app cannot download digital files.</b></li>
<li>Go to <span class="path">You &rsaquo; Purchases and reviews</span>.</li>
<li>Find your order and click <span class="path">Download Files</span>, then click the file name to save it.</li>
<li>If you receive a .zip file, double-click it (Mac) or right-click &rsaquo; <b>Extract All</b> (Windows).</li>
</ol>

<h2><span class="n">2</span>Open in Microsoft Excel</h2>
<ul>
<li><b>Excel on your computer:</b> double-click the <b>.xlsx</b> file.
If you see a yellow &ldquo;Protected View&rdquo; bar, click <span class="path">Enable Editing</span>.</li>
<li><b>Excel online (free):</b> upload the file to OneDrive at office.com and open it there.</li>
</ul>

<h2><span class="n">3</span>Open in Google Sheets (free)</h2>
<ol>
<li>Go to <b>sheets.google.com</b> and sign in with your Google account.</li>
<li>Create a <b>Blank spreadsheet</b>.</li>
<li>Click <span class="path">File &rsaquo; Import &rsaquo; Upload</span> and choose the .xlsx file.</li>
<li>For &ldquo;Import location&rdquo; pick <span class="path">Replace spreadsheet</span>, then click <b>Import data</b>.</li>
<li>Rename the spreadsheet and you are ready to go. It saves automatically in your Google Drive.</li>
</ol>
<div class="note"><b>Tip:</b> you can also edit the file in the Google Sheets app on your phone,
but setting it up is much easier on a computer. The template is not made for Apple Numbers.</div>
<div class="foot"><span>EasyMoneySheets &bull; How to use your template</span><span>Page 1 of 2</span></div>
</div>

<div class="page">{HEAD}
<h2><span class="n">4</span>Using the spreadsheet</h2>
<ul>
<li>Start with the <b>Start Here</b> tab: it has short, step-by-step instructions for your template.</li>
<li>The file comes filled with <b>example data</b>, so you can see how everything works.
The Start Here tab explains how to clear it.</li>
</ul>
<div class="legend">
<span><span class="sw" style="background:#FFF6DC"></span><b>Cream cells</b> &ndash; type your numbers here</span>
<span><span class="sw" style="background:#fff"></span><b>White cells</b> &ndash; automatic formulas</span>
</div>
<ul>
<li>Totals, charts and the dashboard update automatically when you change the cream cells.</li>
<li>Formula cells are protected <b>without a password</b> so they don&rsquo;t break by accident.
In Excel you can turn this off with <span class="path">Review &rsaquo; Unprotect Sheet</span>.
Google Sheets does not import the protection.</li>
</ul>

<h2><span class="n">5</span>Useful tips</h2>
<ul>
<li><b>Change the currency:</b> select the money cells, then in Excel use
<span class="path">Home &rsaquo; Number Format &rsaquo; Currency</span>; in Google Sheets use
<span class="path">Format &rsaquo; Number &rsaquo; Custom currency</span>.</li>
<li><b>Keep a clean copy:</b> save an untouched copy of the file before you start, so you can always go back.</li>
<li><b>Dates:</b> type dates in your usual format (for example 1/15/2027). The file will show them correctly.</li>
<li><b>Lists:</b> cells with a small arrow have a drop-down list &ndash; click the cell to choose from it.</li>
</ul>

<h2><span class="n">6</span>Need help?</h2>
<p>Send us a message through Etsy (open the order, then <b>Message seller</b>). We reply within 24 hours
and are happy to help you set things up.</p>
<div class="note"><b>Personal use only.</b> Please do not resell, share or redistribute the files.
This is a digital product &ndash; nothing will be shipped.</div>
<p style="margin-top:22px;font-weight:800;color:#0F5132;font-size:13pt">Happy budgeting!</p>
<div class="foot"><span>EasyMoneySheets &bull; How to use your template</span><span>Page 2 of 2</span></div>
</div>
</body></html>"""

OUT.parent.mkdir(parents=True, exist_ok=True)
tmp = OUT.with_suffix(".html")
tmp.write_text(HTML, encoding="utf-8")
CHROME = shutil.which("chromium") or shutil.which("google-chrome") or "/opt/pw-browsers/chromium"
subprocess.run([CHROME, "--headless", "--no-sandbox", "--disable-gpu", "--no-pdf-header-footer",
                "--allow-file-access-from-files", f"--print-to-pdf={OUT}", tmp.as_uri()],
               check=True, capture_output=True)
tmp.unlink()
print("saved", OUT)
