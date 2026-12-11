"""
Uztelecom modem vitrinasi — sayt generatori.

  modemlar.xlsx  ->  docs/            (GitHub Pages sayti, har modemga alohida sahifa)
                     docs/qr/*.png    (QR kodlar)
                     chop-etish/      (vitrina yorliqlari: HTML + PDF, QR kodlar)

Ishga tushirish:  python build.py
Kerakli kutubxonalar:  pip install openpyxl qrcode pillow
PDF uchun (ixtiyoriy):  pip install playwright && playwright install chromium
"""
import html
import re
import shutil
from pathlib import Path

import qrcode
from openpyxl import load_workbook

# ===================== SOZLAMALAR =====================
BASE_URL = "https://hackerak47.github.io/modemlar/"   # oxirida / bo'lsin
PHONE = "1084"
SITE = "uztelecom.uz"
# ======================================================

PRICE = "Narx (so'm)"
ROOT = Path(__file__).parent
DOCS = ROOT / "docs"
PRINT = ROOT / "chop-etish"

GROUPS = [
    ("Internet", "net", ["Texnologiya", "Internet tezligi", "SIM karta", "Optik port"]),
    ("Wi-Fi", "wifi", ["Wi-Fi standarti", "Wi-Fi diapazoni", "Wi-Fi tezligi", "Antennalar", "Ulanadigan qurilmalar"]),
    ("Portlar", "port", ["LAN portlar", "Telefon (VoIP)", "USB"]),
    ("Boshqa", "more", ["Rejimlar", "Qo'shimcha imkoniyatlar", "O'lchami", "Quvvat"]),
]


def E(s):
    return html.escape(str(s))


def typo(s):
    """O'zbekcha apostrofni chiroyli ko'rinishga keltiradi: so'm -> so’m"""
    return E(s).replace("&#x27;", "’")


def nobr(s):
    """Nomni faqat bo'sh joydan bo'ladi (chiziqchadan emas)."""
    return " ".join(f'<span style="white-space:nowrap">{w}</span>' for w in typo(s).split(" "))


def slugify(s):
    return re.sub(r"[^a-z0-9]+", "-", str(s).lower()).strip("-") or "modem"


def price(v):
    try:
        return f"{int(float(v)):,}".replace(",", " ") + " so’m"
    except (TypeError, ValueError):
        return typo(v)


def tech_tag(m):
    t = (m.get("Asosiy belgilar", "") + " " + m.get("Texnologiya", "")).lower()
    if "5g" in t:
        return "5G"
    if "4g" in t or "lte" in t:
        return "4G"
    return "PON"


def display_name(m):
    return m.get("Yorliq nomi") or f'{m.get("Marka", "")} {m["Model"]}'.strip()


def read_modems():
    ws = load_workbook(ROOT / "modemlar.xlsx", data_only=True).active
    rows = list(ws.iter_rows(values_only=True))
    head = [str(h).strip() if h else "" for h in rows[0]]
    out, seen = [], set()
    for r in rows[1:]:
        d = {}
        for i, v in enumerate(r):
            if i < len(head) and head[i]:
                d[head[i]] = v if isinstance(v, (int, float)) else ("" if v is None else str(v).strip())
        if not d.get("Model"):
            continue
        sid = slugify(d.get("ID") or f'{d.get("Marka", "")}-{d["Model"]}')
        while sid in seen:
            sid += "-2"
        seen.add(sid)
        d["ID"] = sid
        out.append(d)
    out.sort(key=lambda m: float(m.get(PRICE) or 0))
    return out


# ---------------------------------------------------------------- ikonlar
ICONS = {
    "net": '<path d="M12 3a9 9 0 1 0 0 18 9 9 0 0 0 0-18Zm0 0c2.5 2.4 3.8 5.4 3.8 9s-1.3 6.6-3.8 9m0-18C9.5 5.4 8.2 8.4 8.2 12s1.3 6.6 3.8 9M3.5 9h17M3.5 15h17"/>',
    "wifi": '<path d="M2.5 9a14 14 0 0 1 19 0M5.5 12.5a9.5 9.5 0 0 1 13 0M8.6 16a5 5 0 0 1 6.8 0"/><circle cx="12" cy="19.3" r="1.2" fill="currentColor"/>',
    "port": '<path d="M5 6h14a1 1 0 0 1 1 1v8a1 1 0 0 1-1 1h-3v2H8v-2H5a1 1 0 0 1-1-1V7a1 1 0 0 1 1-1Zm4 4v2m3-2v2m3-2v2"/>',
    "more": '<path d="M12 8.5a3.5 3.5 0 1 0 0 7 3.5 3.5 0 0 0 0-7Z"/><path d="M19.4 13.5a7.6 7.6 0 0 0 0-3l2-1.6-2-3.4-2.4 1a7.5 7.5 0 0 0-2.6-1.5L14 2.5h-4l-.4 2.5A7.5 7.5 0 0 0 7 6.5l-2.4-1-2 3.4 2 1.6a7.6 7.6 0 0 0 0 3l-2 1.6 2 3.4 2.4-1a7.5 7.5 0 0 0 2.6 1.5l.4 2.5h4l.4-2.5a7.5 7.5 0 0 0 2.6-1.5l2.4 1 2-3.4-2-1.6Z"/>',
    "phone": '<path d="M6.6 3.5h3l1.5 4-2 1.3a11 11 0 0 0 6.1 6.1l1.3-2 4 1.5v3a2 2 0 0 1-2.2 2A17 17 0 0 1 4.6 5.7a2 2 0 0 1 2-2.2Z"/>',
    "globe": '<circle cx="12" cy="12" r="9"/><path d="M3 12h18M12 3c2.6 2.5 3.9 5.5 3.9 9s-1.3 6.5-3.9 9c-2.6-2.5-3.9-5.5-3.9-9S9.4 5.5 12 3Z"/>',
    "left": '<path d="M15 5l-7 7 7 7"/>',
    "right": '<path d="M9 5l7 7-7 7"/>',
    "grid": '<rect x="4" y="4" width="7" height="7" rx="1.5"/><rect x="13" y="4" width="7" height="7" rx="1.5"/><rect x="4" y="13" width="7" height="7" rx="1.5"/><rect x="13" y="13" width="7" height="7" rx="1.5"/>',
}


def icon(name, size=20, sw=1.8):
    return (f'<svg width="{size}" height="{size}" viewBox="0 0 24 24" fill="none" stroke="currentColor" '
            f'stroke-width="{sw}" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">{ICONS[name]}</svg>')


def device_art(tag, w=220):
    """Qurilmaning umumiy (sxematik) rasmi — texnologiyaga qarab."""
    antennas = {"PON": [52, 168], "4G": [], "5G": []}[tag]
    ant = "".join(f'<rect x="{x - 4}" y="12" width="8" height="58" rx="4" fill="#cfe0f7"/>' for x in antennas)
    if tag == "PON":
        body = ('<rect x="20" y="62" width="180" height="62" rx="16" fill="#fff"/>'
                '<rect x="20" y="104" width="180" height="20" rx="0" fill="#e9f1fb"/>'
                '<rect x="20" y="62" width="180" height="62" rx="16" fill="none" stroke="#d5e3f5" stroke-width="2"/>')
        leds = "".join(f'<circle cx="{48 + i * 18}" cy="86" r="4" fill="{c}"/>'
                       for i, c in enumerate(["#22c55e", "#22c55e", "#3b82f6", "#3b82f6", "#22c55e"]))
        badge_y = 76
    else:
        body = ('<rect x="62" y="14" width="96" height="112" rx="22" fill="#fff"/>'
                '<rect x="62" y="14" width="96" height="112" rx="22" fill="none" stroke="#d5e3f5" stroke-width="2"/>'
                + "".join(f'<rect x="76" y="{86 + i * 9}" width="68" height="3" rx="1.5" fill="#e3ecf8"/>' for i in range(3)))
        leds = '<circle cx="110" cy="70" r="4" fill="#22c55e"/>'
        badge_y = 34
    bx, by = (140, 96) if tag == "PON" else (84, badge_y)
    badge = (f'<rect x="{bx}" y="{by}" width="52" height="26" rx="13" fill="#1a4a80"/>'
             f'<text x="{bx + 26}" y="{by + 18}" text-anchor="middle" font-family="Inter,Arial,sans-serif" '
             f'font-size="15" font-weight="800" fill="#fff">{tag}</text>')
    return (f'<svg class="art" viewBox="0 0 220 140" width="{w}" role="img" aria-label="{tag} qurilma">'
            f'<ellipse cx="110" cy="132" rx="90" ry="7" fill="#00000022"/>{ant}{body}{leds}{badge}</svg>')


# ---------------------------------------------------------------- CSS
CSS = r"""
:root{--navy:#1a4a80;--deep:#0d2a4d;--ink:#0f1f38;--muted:#5d6f8a;--line:#e4ebf4;--bg:#f3f6fb;--sky:#e8f1fc;--green:#16a34a}
*{box-sizing:border-box}
html{-webkit-text-size-adjust:100%}
body{margin:0;font-family:Inter,system-ui,-apple-system,"Segoe UI",Roboto,Arial,sans-serif;background:var(--bg);color:var(--ink);line-height:1.45}
a{color:inherit;text-decoration:none}
.top{background:#fff;border-bottom:1px solid var(--line)}
.top .in{max-width:880px;margin:0 auto;padding:14px 18px;display:flex;align-items:center;justify-content:space-between;gap:12px}
.top img{height:30px;width:auto;display:block}
.call{display:inline-flex;align-items:center;gap:7px;background:var(--navy);color:#fff;border-radius:999px;padding:9px 16px;font-weight:700;font-size:15px}
nav.chips{position:sticky;top:0;z-index:10;background:rgba(255,255,255,.92);backdrop-filter:blur(10px);-webkit-backdrop-filter:blur(10px);border-bottom:1px solid var(--line)}
nav.chips .in{max-width:880px;margin:0 auto;display:flex;gap:8px;overflow-x:auto;padding:10px 18px;scrollbar-width:none}
nav.chips .in::-webkit-scrollbar{display:none}
nav.chips a{flex:0 0 auto;display:inline-flex;align-items:center;gap:6px;border:1px solid var(--line);background:#fff;color:var(--ink);border-radius:999px;padding:7px 13px;font-size:14px;font-weight:600;white-space:nowrap}
nav.chips a.on{background:var(--navy);border-color:var(--navy);color:#fff}
main{max-width:880px;margin:0 auto;padding:18px}
.hero{position:relative;overflow:hidden;border-radius:26px;color:#fff;background:radial-gradient(120% 90% at 100% 0%,#2f6db3 0%,var(--navy) 45%,var(--deep) 100%);padding:26px 22px 22px;box-shadow:0 14px 34px #0d2a4d33}
.hero:after{content:"";position:absolute;right:-90px;top:-90px;width:260px;height:260px;border-radius:50%;border:38px solid #ffffff10;box-shadow:0 0 0 38px #ffffff08}
.hero .art{display:block;margin:2px auto 14px;max-width:62%;height:auto;position:relative;z-index:1}
.hero .tp{display:inline-block;background:#ffffff1f;border:1px solid #ffffff33;border-radius:999px;padding:4px 12px;font-size:13px;font-weight:600}
.hero h1{margin:10px 0 4px;font-size:30px;line-height:1.12;letter-spacing:-.4px}
.hero .mk{opacity:.75;font-size:14px;font-weight:600;letter-spacing:.6px;text-transform:uppercase}
.hero p{margin:10px 0 0;opacity:.9;font-size:15.5px;max-width:560px}
.tags{display:flex;flex-wrap:wrap;gap:6px;margin-top:14px}
.tags span{background:#fff;color:var(--navy);border-radius:8px;padding:4px 10px;font-size:13px;font-weight:700}
.pricebar{position:relative;z-index:1;margin-top:20px;display:flex;align-items:center;justify-content:space-between;gap:10px;background:#fff;color:var(--ink);border-radius:18px;padding:14px 18px}
.pricebar small{display:block;color:var(--muted);font-size:12.5px;font-weight:600}
.pricebar b{font-size:clamp(23px,7vw,32px);letter-spacing:-.5px;color:var(--navy);white-space:nowrap}
.pricebar .call{flex:0 0 auto;white-space:nowrap;padding:10px 13px;font-size:14px}
.sec{background:#fff;border-radius:20px;margin-top:14px;border:1px solid var(--line);overflow:hidden}
.sec h2{display:flex;align-items:center;gap:10px;margin:0;padding:15px 18px;font-size:16.5px}
.sec h2 i{display:inline-grid;place-items:center;width:34px;height:34px;border-radius:10px;background:var(--sky);color:var(--navy)}
.row{display:grid;grid-template-columns:38% 1fr;gap:12px;padding:12px 18px;border-top:1px solid var(--line)}
.row .k{color:var(--muted);font-size:14px}
.row .v{font-weight:600;font-size:15px}
.pager{display:grid;grid-template-columns:1fr 1fr;gap:10px;margin-top:16px}
.pager a{display:flex;align-items:center;gap:10px;background:#fff;border:1px solid var(--line);border-radius:18px;padding:13px 14px;min-width:0}
.pager a.nx{flex-direction:row-reverse;text-align:right}
.pager i{flex:0 0 auto;display:grid;place-items:center;width:36px;height:36px;border-radius:50%;background:var(--navy);color:#fff}
.pager span{min-width:0}
.pager small{display:block;color:var(--muted);font-size:12px}
.pager strong{display:block;font-size:14.5px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis}
.all{display:flex;align-items:center;justify-content:center;gap:8px;margin-top:10px;padding:14px;border-radius:18px;background:var(--sky);color:var(--navy);font-weight:700}
.head{margin:8px 2px 16px}
.head h1{margin:0;font-size:28px;letter-spacing:-.4px}
.head p{margin:6px 0 0;color:var(--muted)}
.grid{display:grid;grid-template-columns:repeat(auto-fill,minmax(160px,1fr));gap:12px}
@media (max-width:719px){.card .go{display:none!important}}
@media (min-width:720px){.grid{grid-template-columns:repeat(auto-fill,minmax(250px,1fr));gap:14px}}
.card{display:flex;flex-direction:column;background:#fff;border:1px solid var(--line);border-radius:22px;overflow:hidden;transition:transform .15s,box-shadow .15s}
.card:hover{transform:translateY(-2px);box-shadow:0 12px 26px #0d2a4d1f}
.card .pic{background:linear-gradient(160deg,#2f6db3,var(--navy) 55%,var(--deep));padding:18px 10px 8px}
.card .pic .art{display:block;margin:0 auto;width:62%;height:auto}
.card .bd{padding:12px 14px 14px;display:flex;flex-direction:column;flex:1}
.card .tp{color:var(--muted);font-size:13px;font-weight:600}
.card h3{margin:3px 0 10px;font-size:17px;line-height:1.2;letter-spacing:-.2px}
.card .ft{margin-top:auto;display:flex;align-items:center;justify-content:space-between}
.card .p{font-weight:800;color:var(--navy);font-size:16.5px}
.card .go{flex:0 0 auto;display:grid;place-items:center;width:34px;height:34px;border-radius:50%;background:var(--sky);color:var(--navy)}
footer{background:var(--deep);color:#c9d7ea;margin-top:28px}
footer .in{max-width:880px;margin:0 auto;padding:26px 18px 34px;display:flex;flex-wrap:wrap;align-items:center;justify-content:space-between;gap:16px}
footer img{height:26px}
footer .ct{display:flex;gap:16px;flex-wrap:wrap}
footer .ct a{display:inline-flex;align-items:center;gap:7px;color:#fff;font-weight:700}
footer .note{flex-basis:100%;font-size:12.5px;opacity:.7}
@media (min-width:720px){
  .hero{display:grid;grid-template-columns:1fr 300px;align-items:center;gap:10px;padding:32px}
  .hero .art{grid-column:2;grid-row:1/span 2;max-width:100%;margin:0}
  .hero .info{grid-column:1;grid-row:1}
  .hero .pricebar{grid-column:1/span 2}
  .hero h1{font-size:38px}
}
"""


def chrome(title, body, current, modems, up, desc=""):
    chips = "".join(
        f'<a href="{up}{m["ID"]}/" class="{"on" if m["ID"] == current else ""}">{typo(display_name(m))}</a>'
        for m in modems)
    allcls = "on" if current == "__all" else ""
    return f"""<!DOCTYPE html>
<html lang="uz"><head><meta charset="utf-8">
<meta name="viewport" content="width=device-width,initial-scale=1,viewport-fit=cover">
<title>{typo(title)} — Uztelecom</title>
<meta name="description" content="{typo(desc)}">
<meta name="theme-color" content="#1a4a80">
<meta property="og:title" content="{typo(title)} — Uztelecom"><meta property="og:description" content="{typo(desc)}">
<link rel="icon" href="{up}img/icon.png">
<link rel="preconnect" href="https://fonts.googleapis.com"><link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
<link href="https://fonts.googleapis.com/css2?family=Inter:wght@400;600;700;800&display=swap" rel="stylesheet">
<link rel="stylesheet" href="{up}style.css">
</head><body>
<div class="top"><div class="in"><a href="{up}"><img src="{up}img/logo.png" alt="Uztelecom" width="198" height="30"></a>
<a class="call" href="tel:{PHONE}">{icon("phone", 17, 2)} {PHONE}</a></div></div>
<nav class="chips"><div class="in"><a href="{up}" class="{allcls}">{icon("grid", 15, 2)} Barchasi</a>{chips}</div></nav>
<main>{body}</main>
<footer><div class="in"><img src="{up}img/logo-white.png" alt="Uztelecom">
<div class="ct"><a href="tel:{PHONE}">{icon("phone", 18)} {PHONE}</a><a href="https://{SITE}">{icon("globe", 18)} {SITE}</a></div>
<div class="note">Narxlar Uztelecom sotuv ofisida amal qiladi. Batafsil ma’lumot uchun xodimlarimizga murojaat qiling.</div></div></footer>
<script>var c=document.querySelector('nav.chips a.on');if(c&&c.scrollIntoView)c.scrollIntoView({{inline:'center',block:'nearest'}});</script>
</body></html>"""


def modem_page(m, prv, nxt, n, modems):
    tag = tech_tag(m)
    tags = "".join(f"<span>{typo(t.strip())}</span>" for t in str(m.get("Asosiy belgilar", "")).split(",") if t.strip())
    secs = ""
    for title, ic, keys in GROUPS:
        rows = "".join(f'<div class="row"><div class="k">{typo(k)}</div><div class="v">{typo(m[k])}</div></div>'
                       for k in keys if m.get(k))
        if rows:
            secs += f'<section class="sec"><h2><i>{icon(ic, 19)}</i>{title}</h2>{rows}</section>'
    img = (f'<img class="art" src="../img/{E(m["Rasm fayli"])}" alt="{typo(display_name(m))}">'
           if m.get("Rasm fayli") else device_art(tag))
    mk = m.get("Marka", "")
    pager = "" if n < 2 else (
        f'<div class="pager"><a href="../{prv["ID"]}/"><i>{icon("left", 18, 2.4)}</i><span><small>Oldingi</small>'
        f'<strong>{typo(display_name(prv))}</strong></span></a>'
        f'<a class="nx" href="../{nxt["ID"]}/"><i>{icon("right", 18, 2.4)}</i><span><small>Keyingi</small>'
        f'<strong>{typo(display_name(nxt))}</strong></span></a></div>')
    body = f"""<section class="hero">{img}
<div class="info">{f'<span class="tp">{typo(m["Turi"])}</span>' if m.get("Turi") else ""}
<h1>{typo(m["Model"])}</h1><div class="mk">{typo(mk)}</div>
{f'<p>{typo(m["Qisqacha"])}</p>' if m.get("Qisqacha") else ""}
{f'<div class="tags">{tags}</div>' if tags else ""}</div>
<div class="pricebar"><div><small>Narxi</small><b>{price(m.get(PRICE, ""))}</b></div>
<a class="call" href="tel:{PHONE}">{icon("phone", 16, 2)} Savol</a></div></section>
{secs}{pager}
<a class="all" href="../">{icon("grid", 18, 2)} Barcha modem va routerlar ({n})</a>"""
    return chrome(display_name(m), body, m["ID"], modems, "../", m.get("Qisqacha", ""))


def index_page(modems):
    def pic(m):
        if m.get("Rasm fayli"):
            return f'<img class="art" src="img/{E(m["Rasm fayli"])}" alt="">'
        return device_art(tech_tag(m))
    cards = "".join(
        f'<a class="card" href="{m["ID"]}/"><div class="pic">{pic(m)}</div>'
        f'<div class="bd"><div class="tp">{typo(m.get("Turi", ""))}</div><h3>{typo(display_name(m))}</h3>'
        f'<div class="ft"><span class="p">{price(m.get(PRICE, ""))}</span><span class="go">{icon("right", 17, 2.4)}</span></div></div></a>'
        for m in modems)
    body = (f'<div class="head"><h1>Modem va routerlar</h1><p>Optik tola, 4G va 5G internet uchun qurilmalar — '
            f'{len(modems)} ta model. Batafsil ko’rish uchun qurilmani tanlang.</p></div><div class="grid">{cards}</div>')
    return chrome("Modem va routerlar", body, "__all", modems, "", "Uztelecom sotuv ofisidagi modem va routerlar narxlari va xarakteristikalari")


# ---------------------------------------------------------------- chop etish
def labels_html(modems, qr_dir):
    def name_size(s):
        L = len(s)
        return "24pt" if L <= 12 else "20pt" if L <= 17 else "17pt"
    ph = f'<svg viewBox="0 0 24 24" width="13" height="13" fill="none" stroke="#fff" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round">{ICONS["phone"]}</svg>'
    gl = f'<svg viewBox="0 0 24 24" width="13" height="13" fill="none" stroke="#fff" stroke-width="2" stroke-linecap="round" stroke-linejoin="round">{ICONS["globe"]}</svg>'
    tags = []
    for m in modems:
        nm = display_name(m)
        tags.append(f"""<div class="cut"><div class="tag">
<div class="l"><div class="qr"><img src="{qr_dir}{m['ID']}.png"></div>
<p>QR kodni skanerlang va qurilma haqida to’liq ma’lumot oling</p></div>
<div class="r"><img class="logo" src="{qr_dir}../img/logo-white.png">
<div class="nm" style="font-size:{name_size(nm)}">{nobr(nm)}</div>
<div class="tp">{typo(m.get('Turi', ''))}</div>
<div class="pr">{price(m.get(PRICE, ''))}</div>
<div class="ct"><span>{ph} {PHONE}</span><span>{gl} {SITE}</span></div></div></div></div>""")
    return f"""<!DOCTYPE html><html lang="uz"><head><meta charset="utf-8"><title>Uztelecom — vitrina yorliqlari</title>
<style>
@page{{size:A4;margin:12mm 10mm}}
*{{box-sizing:border-box}}
body{{margin:0;font-family:Inter,Arial,Helvetica,sans-serif;-webkit-print-color-adjust:exact;print-color-adjust:exact}}
.hint{{max-width:190mm;margin:8mm auto;padding:10px 14px;background:#fff8db;border-radius:8px;font-size:14px}}
@media print{{.hint{{display:none}}}}
.cut{{width:190mm;margin:0 auto 6mm;padding:0;outline:.25mm dashed #9aa7b8;outline-offset:1.6mm;break-inside:avoid}}
.tag{{height:62mm;border-radius:3mm;overflow:hidden;display:flex;color:#fff;
background:radial-gradient(130% 120% at 100% 0%,#2f6db3 0%,#1a4a80 45%,#0d2a4d 100%)}}
.l{{width:42%;display:flex;flex-direction:column;align-items:center;justify-content:center;padding:4mm;border-right:.3mm solid #ffffff2a}}
.qr{{background:#fff;border-radius:2.5mm;padding:2mm}}
.qr img{{display:block;width:36mm;height:36mm}}
.l p{{margin:3mm 0 0;font-size:9.5pt;font-weight:700;text-align:center;line-height:1.3;max-width:58mm}}
.r{{width:58%;display:flex;flex-direction:column;align-items:center;justify-content:space-between;padding:5mm 5mm 4.5mm;text-align:center}}
.logo{{height:8.5mm}}
.nm{{font-weight:800;line-height:1.1;letter-spacing:-.2pt}}
.tp{{font-size:9pt;opacity:.8;margin-top:-1mm}}
.pr{{background:#fff;color:#1a4a80;border-radius:2.5mm;padding:1.6mm 6mm;font-size:21pt;font-weight:800;letter-spacing:-.3pt}}
.ct{{display:flex;gap:5mm;font-size:10pt;font-weight:700}}
.ct span{{display:inline-flex;align-items:center;gap:1.5mm}}
</style></head><body>
<div class="hint"><b>Chop etish:</b> Ctrl+P → A4 → “Фоновая графика / Background graphics” ni yoqing → masshtab 100%. Uzuq chiziq bo’yicha qirqing.</div>
{''.join(tags)}
</body></html>"""


def tents_html(modems, qr_dir):
    """Tik turadigan (ikkiga buklanadigan) kartochkalar: A4 ga 4 ta, har biri 90x140 mm, buklangach 90x70 mm."""
    def name_size(s):
        L = len(s)
        return "15pt" if L <= 12 else "13pt" if L <= 17 else "11.5pt"
    ph = f'<svg viewBox="0 0 24 24" width="9" height="9" fill="none" stroke="#fff" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round">{ICONS["phone"]}</svg>'
    cards = []
    for m in modems:
        nm = display_name(m)
        cards.append(f"""<div class="t">
<div class="face back"><img class="lg" src="{qr_dir}../img/logo-white.png"><div class="bt">{PHONE} &nbsp;·&nbsp; {SITE}</div></div>
<div class="face front">
 <div class="q"><img src="{qr_dir}{m['ID']}.png"><span>Skanerlang</span></div>
 <div class="i"><img class="lg" src="{qr_dir}../img/logo-white.png">
  <div class="nm" style="font-size:{name_size(nm)}">{nobr(nm)}</div>
  <div class="tp">{typo(m.get('Turi', ''))}</div>
  <div class="pr">{price(m.get(PRICE, ''))}</div>
  <div class="ct">{ph} {PHONE} &nbsp; {SITE}</div></div>
</div></div>""")
    pages = "".join(f'<div class="pg">{"".join(cards[i:i + 4])}</div>' for i in range(0, len(cards), 4))
    return f"""<!DOCTYPE html><html lang="uz"><head><meta charset="utf-8"><title>Uztelecom — tik turadigan kartochkalar</title>
<style>
@page{{size:A4;margin:0}}
*{{box-sizing:border-box}}
body{{margin:0;font-family:Inter,Arial,Helvetica,sans-serif;-webkit-print-color-adjust:exact;print-color-adjust:exact}}
.hint{{max-width:190mm;margin:8mm auto;padding:10px 14px;background:#fff8db;border-radius:8px;font-size:14px;line-height:1.5}}
@media print{{.hint{{display:none}}}}
.pg{{width:210mm;height:297mm;padding:8.5mm 10mm;display:grid;grid-template-columns:90mm 90mm;grid-auto-rows:140mm;justify-content:space-between;align-content:space-between;break-after:page;margin:0 auto}}
.t{{width:90mm;height:140mm;outline:.25mm dashed #9aa7b8;display:flex;flex-direction:column;position:relative}}
.t:after{{content:"";position:absolute;left:-3mm;right:-3mm;top:70mm;border-top:.3mm dashed #6b7a90}}
.face{{height:70mm;color:#fff;background:radial-gradient(130% 120% at 100% 0%,#2f6db3 0%,#1a4a80 45%,#0d2a4d 100%)}}
.back{{transform:rotate(180deg);display:flex;flex-direction:column;align-items:center;justify-content:center;gap:5mm}}
.back .lg{{height:9mm}} .bt{{font-size:10pt;font-weight:700;opacity:.85}}
.front{{display:flex;align-items:stretch;padding:4.5mm 4mm 4mm}}
.q{{width:37mm;display:flex;flex-direction:column;align-items:center;justify-content:center;gap:1.6mm}}
.q img{{width:35mm;height:35mm;background:#fff;border-radius:2mm;padding:1.6mm}}
.q span{{font-size:8.5pt;font-weight:800;letter-spacing:.2pt}}
.i{{flex:1;display:flex;flex-direction:column;align-items:center;justify-content:space-between;text-align:center;padding-left:3mm}}
.i .lg{{height:5.2mm}}
.nm{{font-weight:800;line-height:1.1}}
.tp{{font-size:7pt;opacity:.8;line-height:1.2;margin-top:-1mm}}
.pr{{background:#fff;color:#1a4a80;border-radius:2mm;padding:1.2mm 3mm;font-size:13pt;font-weight:800;white-space:nowrap}}
.ct{{font-size:7.5pt;font-weight:700;display:flex;align-items:center;gap:1mm}}
</style></head><body>
<div class="hint"><b>Chop etish:</b> Ctrl+P → A4 → masshtab 100% → “Background graphics” yoqilgan. Qalin qog'oz (200–300 g/m²) tavsiya etiladi.<br>
Tashqi uzuq chiziq bo'yicha qirqing, o'rtadagi chiziq bo'yicha buklang — kartochka uycha shaklida tik turadi.</div>
{pages}
</body></html>"""


def make_qr(data, path, box):
    qr = qrcode.QRCode(error_correction=qrcode.constants.ERROR_CORRECT_M, box_size=box, border=2)
    qr.add_data(data)
    qr.make(fit=True)
    qr.make_image(fill_color="#0d2a4d", back_color="white").save(path)


def build():
    modems = read_modems()
    n = len(modems)
    # eski sahifalarni tozalash (img/ saqlanadi)
    DOCS.mkdir(exist_ok=True)
    for p in DOCS.iterdir():
        if p.is_dir() and p.name != "img":
            shutil.rmtree(p)
    (DOCS / "qr").mkdir()
    (DOCS / "style.css").write_text(CSS, encoding="utf-8")
    (DOCS / ".nojekyll").write_text("")
    for i, m in enumerate(modems):
        d = DOCS / m["ID"]
        d.mkdir()
        (d / "index.html").write_text(modem_page(m, modems[(i - 1) % n], modems[(i + 1) % n], n, modems), encoding="utf-8")
        make_qr(BASE_URL + m["ID"] + "/", DOCS / "qr" / f'{m["ID"]}.png', 12)
    (DOCS / "index.html").write_text(index_page(modems), encoding="utf-8")
    (DOCS / "404.html").write_text(
        f'<!DOCTYPE html><meta charset="utf-8"><meta http-equiv="refresh" content="0;url={BASE_URL}">'
        f'<a href="{BASE_URL}">Uztelecom — modem va routerlar</a>', encoding="utf-8")

    # chop etish papkasi
    if PRINT.exists():
        shutil.rmtree(PRINT)
    (PRINT / "qr-kodlar").mkdir(parents=True)
    for m in modems:
        make_qr(BASE_URL + m["ID"] + "/", PRINT / "qr-kodlar" / f'{m["ID"]}.png', 30)
    make_qr(BASE_URL, PRINT / "qr-kodlar" / "_barcha-modemlar.png", 30)
    lab = PRINT / "yorliqlar.html"
    lab.write_text(labels_html(modems, "../docs/qr/"), encoding="utf-8")
    make_pdf(lab, PRINT / "yorliqlar.pdf")
    tn = PRINT / "kartochkalar.html"
    tn.write_text(tents_html(modems, "../docs/qr/"), encoding="utf-8")
    make_pdf(tn, PRINT / "kartochkalar.pdf")
    print(f"Tayyor: {n} ta modem. Sayt: docs/  Chop etish: chop-etish/")


def make_pdf(src, dst):
    try:
        from playwright.sync_api import sync_playwright
    except ImportError:
        print("  (PDF yaratilmadi: playwright o'rnatilmagan — yorliqlar.html ni brauzerda ochib chop eting)")
        return
    with sync_playwright() as p:
        b = p.chromium.launch()
        pg = b.new_page()
        pg.goto(src.resolve().as_uri())
        pg.wait_for_load_state("networkidle")
        pg.pdf(path=str(dst), format="A4", print_background=True, prefer_css_page_size=True)
        b.close()
    print("  PDF:", dst)


if __name__ == "__main__":
    build()
