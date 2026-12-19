#!/usr/bin/env python3
"""
HELP INDUSTRIE — générateur du site.
Usage :  python3 build.py            (lit source/produits.xlsx ou source/produits.csv)
Produit tout le site dans le dossier docs/ (publié par GitHub Pages) : pages, une page par produit, catalogue, sitemap.
"""
import csv, json, re, os, unicodedata, html, datetime, shutil
from pathlib import Path

BASE = Path(__file__).parent
SRC, OUT = BASE / "source", BASE / "docs"
DOMAIN = "https://www.helpindustrie.com/"
TEL1, TEL1_H = "+2252721357548", "+225 27 21 35 75 48"
TEL2, TEL2_H = "+2252721243601", "+225 27 21 24 36 01"
FAX_H = "+225 27 21 35 75 49"
MAIL = "ventes@helpindustrie.com"
ADDR = "13, Rue des Selliers, Zone 1, Treichville"
AGREES = {"FESTO", "AIGNEP", "COMEX", "M&M", "ROTORK", "ROTORK / M&M", "MEI", "JORC"}
e = lambda s: html.escape(str(s or ""), quote=True)

# ------------------------------------------------------------------ données
def read_sheet(name, key):
    from openpyxl import load_workbook
    wb = load_workbook(SRC / "produits.xlsx", read_only=True, data_only=True)
    if name not in wb.sheetnames: return []
    it = wb[name].iter_rows(values_only=True)
    head = [str(h).strip() if h else "" for h in next(it)]
    out = []
    for r in it:
        d = {h: ("" if v is None else (str(int(v)) if isinstance(v, float) and v.is_integer() else str(v)).strip()) for h, v in zip(head, r)}
        if d.get(key): out.append(d)
    return out

def load_gammes():
    return read_sheet("Gammes", "code") if (SRC / "produits.xlsx").exists() else []

def load_products():
    rows = []
    x, c = SRC / "produits.xlsx", SRC / "produits.csv"
    if x.exists():
        rows = [d for d in read_sheet("Produits", "reference") if d.get("nom")]
    elif c.exists():
        with open(c, encoding="utf-8-sig") as f:
            sample = f.readline(); f.seek(0)
            for d in csv.DictReader(f, delimiter=";" if sample.count(";") > sample.count(",") else ","):
                d = {k.strip(): (v or "").strip() for k, v in d.items() if k}
                if d.get("reference") and d.get("nom"): rows.append(d)
    return rows

def slugify(s):
    s = unicodedata.normalize("NFKD", s).encode("ascii", "ignore").decode().lower()
    return re.sub(r"[^a-z0-9]+", "-", s).strip("-") or "produit"

def link(v, root, folder):
    if not v: return ""
    v = re.split(r"\s*\|\s*", v.strip())[0]
    return v if re.match(r"^(https?:)?//", v) else f"{root}{folder}/{v}"

def specs(s):
    out = []
    for part in re.split(r"\s*\|\s*|\n", s or ""):
        if ":" in part:
            k, v = part.split(":", 1); out.append((k.strip(), v.strip()))
        elif part.strip(): out.append(("", part.strip()))
    return out

# ------------------------------------------------------------------ icônes
SVG = lambda inner, sw=2: f'<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="{sw}" stroke-linecap="round" stroke-linejoin="round">{inner}</svg>'
I_ARROW = SVG('<path d="M5 12h14M13 6l6 6-6 6"/>', 2.4)
I_SEARCH = SVG('<circle cx="11" cy="11" r="7"/><path d="M20 20l-3.5-3.5"/>', 2.2)
I_DOC = SVG('<path d="M9 11h6M9 15h4M7 3h7l5 5v11a2 2 0 0 1-2 2H7a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2z"/>')
I_PHONE = SVG('<path d="M22 16.9v3a2 2 0 0 1-2.2 2 19.8 19.8 0 0 1-8.6-3.1 19.5 19.5 0 0 1-6-6A19.8 19.8 0 0 1 2.1 4.2 2 2 0 0 1 4.1 2h3a2 2 0 0 1 2 1.7c.1.9.4 1.8.7 2.7a2 2 0 0 1-.5 2.1L8 9.8a16 16 0 0 0 6 6l1.3-1.3a2 2 0 0 1 2.1-.4c.9.3 1.8.6 2.7.7a2 2 0 0 1 1.7 2z"/>')
I_MAIL = SVG('<rect x="3" y="5" width="18" height="14" rx="2"/><path d="M3 7l9 6 9-6"/>')
I_PIN = SVG('<path d="M12 22s-8-6.5-8-12a8 8 0 0 1 16 0c0 5.5-8 12-8 12z"/><circle cx="12" cy="10" r="3"/>')
I_CHECK = SVG('<path d="M20 6L9 17l-5-5"/>', 2.4)
I_SHIELD = SVG('<path d="M12 22s8-4 8-10V5l-8-3-8 3v7c0 6 8 10 8 10z"/><path d="M9 12l2 2 4-4"/>')
I_TRUCK = SVG('<path d="M1 3h15v13H1zM16 8h4l3 3v5h-7z"/><circle cx="5.5" cy="18.5" r="2.5"/><circle cx="18.5" cy="18.5" r="2.5"/>')
I_TOOL = SVG('<path d="M14.7 6.3a4 4 0 0 0-5.4 5.4L3 18l3 3 6.3-6.3a4 4 0 0 0 5.4-5.4l-2.5 2.5-2.4-.6-.6-2.4z"/>')

CAT_ICON = {  # pictos (viewBox 0 0 200 140) par catégorie
 "Pneumatique": '<rect x="20" y="45" width="120" height="50" rx="6"/><rect x="40" y="50" width="12" height="40" fill="currentColor"/><path d="M52 70h130"/><circle cx="40" cy="30" r="5"/><circle cx="120" cy="30" r="5"/><path d="M40 35v10M120 35v10"/>',
 "Hydraulique": '<rect x="20" y="40" width="110" height="60" rx="6"/><rect x="130" y="62" width="50" height="16" rx="3"/><path d="M45 40V20h60v20"/><circle cx="75" cy="70" r="16"/><path d="M75 54v32M59 70h32"/>',
 "Étanchéité": '<circle cx="70" cy="70" r="42"/><circle cx="70" cy="70" r="28"/><circle cx="150" cy="70" r="26"/><circle cx="150" cy="70" r="16"/>',
 "Électrique": '<rect x="40" y="20" width="120" height="100" rx="6"/><path d="M105 35l-25 38h22l-8 32 30-44h-22z" fill="currentColor" stroke="none"/>',
 "Air comprimé": '<path d="M10 70h50M140 70h50M100 20v30M100 90v30"/><circle cx="100" cy="70" r="20"/><path d="M60 50v40M140 50v40"/><path d="M100 70l12-8"/>',
 "Instrumentation": '<circle cx="100" cy="70" r="50"/><path d="M62 92a44 44 0 1 1 76 0"/><path d="M100 70l26-22"/><circle cx="100" cy="70" r="6" fill="currentColor"/>',
}
def cat_svg(cat, cls="ph-svg"):
    inner = CAT_ICON.get(cat, CAT_ICON["Pneumatique"])
    return f'<svg class="{cls}" viewBox="0 0 200 140" fill="none" stroke="currentColor" stroke-width="3">{inner}</svg>'

SERVICES = [
 ("pneumatique","Pneumatique","PNE-01","Pneumatique FESTO & AIGNEP en stock",
  "Un large stock de produits pneumatiques FESTO, du simple raccord jusqu'aux actionneurs les plus complexes, complété par la raccorderie AIGNEP et les électrovannes ROTORK / M&M.",
  ["Vérins compacts & normalisés","Actionneurs rotatifs","Distributeurs & électrovannes","Raccords & tubes","Amortisseurs","Unités de guidage"],["FESTO","AIGNEP","ROTORK","M&M"],"Pneumatique"),
 ("etancheite","Étanchéité","ETA-02","Joints & flexibles pour toute l'industrie",
  "Joints d'étanchéité et flexibles adaptés à toutes les branches de l'industrie.",
  ["Joints toriques","Joints de vérins","Garnitures","Flexibles industriels","Tuyaux industriels","Kits de réparation"],["Toutes industries"],"Étanchéité"),
 ("electrique","Électrique","ELE-03","Électricité industrielle & automatisme",
  "Automatisation industrielle, distribution et protection de l'énergie, bornes et connecteurs, interrupteurs, relais, alimentations, signalisation et transformateurs.",
  ["Automatisation","Distribution & protection","Bornes & connecteurs","Interrupteurs & relais","Alimentations","Signalisation & transformateurs"],["AUTONICS","FINDER"],"Électrique"),
 ("industriel","Industriel","IND-04","Réseaux d'air comprimé & optimisation",
  "Conception, installation et optimisation de réseaux d'air comprimé, détection de fuites par ultrasons et solutions d'économie d'air, avec un service après-vente réactif.",
  ["Réseaux d'air comprimé","Détection de fuites","Économiseurs d'air","Traitement de l'air","Purgeurs de condensats","Service après-vente"],["JORC","COMEX","MEI"],"Air comprimé"),
]
BRANDS = [("FESTO",1),("AIGNEP",1),("ROTORK",1),("M&M",1),("COMEX",1),("MEI",1),("JORC",1),("AUTONICS",0),("FINDER",0)]

# ------------------------------------------------------------------ gabarit
def layout(root, title, desc, body, current="", canonical="", extra_head="", cats=None):
    canonical = canonical or DOMAIN
    def m(href, label, key):
        return f'<li><a href="{root}{href}"{" class=current" if key==current else ""}>{label}</a></li>'
    cat_links = "".join(f'<li><a href="{root}{h}">{e(c)}<small>{n}</small></a></li>' for c, h, n in (cats or []))
    return f'''<!DOCTYPE html>
<html lang="fr">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>{e(title)}</title>
<meta name="description" content="{e(desc)}">
<meta name="theme-color" content="#2FA2DB">
<link rel="canonical" href="{e(canonical)}">
<meta property="og:title" content="{e(title)}">
<meta property="og:description" content="{e(desc)}">
<meta property="og:url" content="{e(canonical)}">
<meta property="og:type" content="website">
<meta property="og:image" content="{DOMAIN}assets/img/logo-blue.png">
<link rel="icon" type="image/png" href="{root}assets/img/icon-blue.png">
<link rel="preconnect" href="https://fonts.googleapis.com"><link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
<link href="https://fonts.googleapis.com/css2?family=Barlow:wght@400;500;600;700;800&family=IBM+Plex+Mono:wght@400;500;600&display=swap" rel="stylesheet">
<link rel="stylesheet" href="{root}assets/style.css">
{extra_head}
</head>
<body data-root="{root}">

<header class="nav" id="nav"><div class="wrap">
  <a href="{root}index.html" class="logo" aria-label="HELP INDUSTRIE — accueil"><img src="{root}assets/img/logo-blue.png" alt="HELP INDUSTRIE" width="260" height="34"></a>
  <div class="nav-cta">
    {"" if current=="home" else f'<a href="{root}catalogue.html" class="icon-btn sbtn" aria-label="Rechercher une pièce">{I_SEARCH}</a><a href="{root}contact.html" class="quote-pill" aria-label="Ma demande de devis">{I_DOC}<span class="ql">Mon devis</span><span class="quote-count" id="qCount">0</span></a>'}
    <button class="menu-btn" id="menuBtn" aria-label="Ouvrir le menu"><span class="bars"><i></i><i></i><i></i></span><span class="lbl">Menu</span></button>
  </div>
</div></header>

<div class="overlay" id="overlay" role="dialog" aria-modal="true" aria-label="Menu">
  <div class="ov-col">
    <div class="ov-top"><img src="{root}assets/img/logo-blue.png" alt="HELP INDUSTRIE"><button class="ov-close" id="menuClose">Fermer <span>×</span></button></div>
    <ul class="ov-main">
      {m("index.html","Accueil","home")}
      {m("catalogue.html","Catalogue","catalogue")}
      {m("services.html","Nos métiers","services")}
      {m("services.html#calculateur","Air comprimé & audit","audit")}
      {m("index.html#apropos","À propos","about")}
      {m("contact.html","Contact & devis","contact")}
    </ul>
  </div>
  <div class="ov-col cats">
    <h6>Rechercher une pièce</h6>
    <form class="ov-search" action="{root}catalogue.html" method="get"><input name="q" placeholder="Référence, produit, marque…" aria-label="Recherche"><button>OK</button></form>
    <h6 style="margin-top:2rem">Catalogue</h6>
    <ul class="ov-cats">{cat_links}</ul>
  </div>
  <div class="ov-col contact-col">
    <h6>Nous contacter</h6>
    <div><a class="big" href="tel:{TEL1}">{TEL1_H}</a><a class="big" href="tel:{TEL2}" style="font-size:1.05rem;font-weight:500">{TEL2_H}</a></div>
    <div><a class="big" href="mailto:{MAIL}" style="font-size:1.05rem">{MAIL}</a></div>
    <p>{ADDR}<br>16 BP 326 Abidjan 16 · Côte d'Ivoire</p>
    <a href="{root}contact.html" class="btn btn-white">Demander un devis {I_ARROW}</a>
  </div>
</div>

<main>
{body}
</main>

<footer><div class="wrap">
  <div class="f-grid">
    <div><a href="{root}index.html" class="logo"><img src="{root}assets/img/logo-white.png" alt="HELP INDUSTRIE"></a>
      <p style="margin-top:1.2rem;max-width:34ch;font-size:.95rem">Pneumatique, étanchéité, électricité industrielle et air comprimé en Côte d'Ivoire depuis 1999. Passion · Spécialisation · Innovation.</p></div>
    <div><h5>Navigation</h5><ul><li><a href="{root}index.html">Accueil</a></li><li><a href="{root}catalogue.html">Catalogue</a></li><li><a href="{root}services.html">Nos métiers</a></li><li><a href="{root}services.html#calculateur">Audit air comprimé</a></li><li><a href="{root}contact.html">Contact & devis</a></li></ul></div>
    <div><h5>Produits</h5><ul>{"".join(f'<li><a href="{root}{h}">{e(c)}</a></li>' for c,h,_ in (cats or []))}<li><a href="{root}catalogue.html">Toutes les références</a></li></ul></div>
    <div><h5>Contact</h5><ul><li><a href="tel:{TEL1}">{TEL1_H}</a></li><li><a href="tel:{TEL2}">{TEL2_H}</a></li><li>Fax : {FAX_H}</li><li><a href="mailto:{MAIL}">{MAIL}</a></li><li>{ADDR}, Abidjan</li></ul></div>
  </div>
  <div class="big-word">HELP INDUSTRIE</div>
  <div class="f-bottom"><span>© <span id="yr"></span> HELP INDUSTRIE — Tous droits réservés.</span><span>Distributeur agréé FESTO · AIGNEP · ROTORK · COMEX · M&amp;M · MEI · JORC</span></div>
</div></footer>
<a href="tel:{TEL1}" class="fab" aria-label="Appeler HELP INDUSTRIE">{I_PHONE}</a>
<div class="toast" id="toast"></div>
<script src="{root}assets/app.js"></script>
</body>
</html>'''

def page_head(root, crumbs, eyebrow, h1, lead=""):
    c = f'<a href="{root}index.html">Accueil</a>' + "".join(f'<span class="sep">/</span>' + (f'<a href="{root}{h}">{e(t)}</a>' if h else f'<span>{e(t)}</span>') for t, h in crumbs)
    return f'<section class="page-head"><div class="wrap"><nav class="crumbs" aria-label="Fil d\'Ariane">{c}</nav><h1>{h1}</h1>{f"<p class=lead>{lead}</p>" if lead else ""}</div></section>'

def dispo_badge(s):
    if not s: return ""
    cls = "b-stock" if s == "En stock" else "b-cmd" if s == "Sur commande" else "b-dem"
    return f'<span class="badge {cls}">{e(s)}</span>'

# ------------------------------------------------------------------ pages
def home(cats, n_products):
    marquee = "".join(f'<span class="brand">{e(b)}</span>' for b, a in BRANDS) * 2
    metiers = "".join(f'''<a class="metier reveal" href="services.html#{s}">{cat_svg(cat,"ico")}<h3>{e(n)}</h3><p>{e(t)}</p><span class="more">Découvrir →</span></a>'''
                      for s, n, _, t, _, _, _, cat in SERVICES)
    tiles = "".join(f'<a class="cat-tile" href="{h}"><span><b>{e(c)}</b><small>{n} référence{"s" if n>1 else ""} en ligne · configurateur</small></span>{I_ARROW}</a>' for c, h, n in cats)
    return f'''
<section class="hero" id="accueil">
  <img class="hero-swoosh" src="assets/img/icon-blue.png" alt="" aria-hidden="true">
  <div class="wrap hero-grid">
    <div>
      <h1>Vos solutions en<br><span class="hl rot" id="rot"><span>pneumatique</span></span><br>depuis 1999.</h1>
      <p class="lead">Pneumatique, étanchéité, électricité industrielle et air comprimé&nbsp;: HELP INDUSTRIE fournit, installe et optimise les équipements des industries de Côte d'Ivoire, avec les plus grandes marques européennes en stock.</p>
      <div class="hero-badges"><div>{I_CHECK}Produits d'origine</div><div>{I_CHECK}Stock local</div><div>{I_CHECK}Service après-vente</div></div>
    </div>
    <div class="blueprint reveal" aria-hidden="true">
      <svg class="cyl" viewBox="0 0 520 300" fill="none">
        <path d="M100 82 V44 H34 V256 H100 V218" stroke="#C9E3F3" stroke-width="2"/><path d="M262 82 V24 H16 V276 H262 V218" stroke="#C9E3F3" stroke-width="2"/>
        <path class="flowA" d="M100 82 V44 H34 V256 H100 V218" stroke="#2FA2DB" stroke-width="2.5"/><path class="flowB" d="M262 82 V24 H16 V276 H262 V218" stroke="#9AA9B5" stroke-width="2.5" opacity=".7"/>
        <rect x="70" y="90" width="220" height="120" rx="8" stroke="#7C8C99" stroke-width="2" fill="#F7FBFE"/>
        <rect x="60" y="84" width="16" height="132" rx="3" fill="#EAF5FC" stroke="#7C8C99" stroke-width="2"/><rect x="284" y="84" width="16" height="132" rx="3" fill="#EAF5FC" stroke="#7C8C99" stroke-width="2"/>
        <circle cx="100" cy="82" r="6" fill="#2FA2DB"/><circle cx="262" cy="82" r="6" fill="#9AA9B5"/>
        <g class="piston"><rect x="82" y="96" width="22" height="108" rx="3" fill="#2FA2DB"/></g>
        <g class="rod"><rect x="104" y="141" width="226" height="18" rx="3" fill="#B4C0CA"/><rect x="328" y="132" width="18" height="36" rx="3" fill="#B4C0CA"/></g>
        <path d="M476 120 V180" stroke="#C9E3F3" stroke-width="2" stroke-dasharray="4 6"/>
        <g transform="translate(476 70)"><circle r="26" stroke="#7C8C99" stroke-width="2" fill="#FFFFFF"/><path d="M-18 10 A21 21 0 1 1 18 10" stroke="#C9E3F3" stroke-width="3"/>
          <g class="gauge-needle"><line x1="0" y1="0" x2="0" y2="-18" stroke="#2FA2DB" stroke-width="2.5" stroke-linecap="round"/></g><circle r="3" fill="#1C2730"/></g>
      </svg>
    </div>
  </div>
</section>

<section class="brands" aria-label="Marques distribuées"><div class="wrap brands-inner"><div class="brands-label mono">Distributeur agréé</div><div class="marquee"><div class="marquee-track">{marquee}</div></div></div></section>

<section class="stats"><div class="wrap"><div class="stats-grid">
  <div class="stat reveal"><div class="n">1999</div><p>Année d'implantation à Abidjan</p></div>
  <div class="stat reveal"><div class="n"><span data-years data-count="27">27</span><sup>+</sup></div><p>Années d'expertise industrielle</p></div>
  <div class="stat reveal"><div class="n"><span data-count="9">9</span></div><p>Marques européennes et internationales</p></div>
  <div class="stat reveal"><div class="n"><span data-count="4">4</span></div><p>Pôles techniques sous un même toit</p></div>
</div></div></section>

<section id="apropos" class="about"><div class="wrap about-grid">
  <div class="reveal">
    <span class="eyebrow">Qui sommes-nous</span>
    <h2 style="margin:.8rem 0 1.2rem">Votre partenaire industriel depuis 1999.</h2>
    <p class="lead">Implantée à Treichville depuis 1999, HELP INDUSTRIE s'est imposée comme l'un des principaux fournisseurs de produits pneumatiques en Côte d'Ivoire. Notre force&nbsp;: un stock local de marques européennes reconnues et une équipe technique capable d'intervenir sur site.</p>
    <div class="psi">
      <div class="psi-item"><div class="psi-letter">P</div><div><h4>Passion</h4><p>Le goût du travail bien fait, sur chaque pièce livrée et chaque installation.</p></div></div>
      <div class="psi-item"><div class="psi-letter">S</div><div><h4>Spécialisation</h4><p>Des techniciens formés aux technologies pneumatiques, électriques et de l'air comprimé.</p></div></div>
      <div class="psi-item"><div class="psi-letter">I</div><div><h4>Innovation</h4><p>Les dernières générations de composants et de solutions d'économie d'énergie.</p></div></div>
    </div>
  </div>
  <div class="reveal">
    <div class="about-photo"><img src="assets/img/icon-blue.png" alt="" aria-hidden="true"><q>Testez-nous et faites la différence&nbsp;!</q><span>— L'engagement HELP INDUSTRIE</span></div>
    <div class="timeline">
      <div class="tl-item"><div class="tl-year">1999</div><h4>Implantation à Abidjan</h4><p>Ouverture à Treichville, avec la distribution de produits allemands (FESTO), italiens (AIGNEP, ROTORK Instrument) et espagnols (M&amp;M).</p></div>
      <div class="tl-item"><div class="tl-year">2010</div><h4>Forte croissance</h4><p>Installation de réseaux d'air comprimé dans de grandes entreprises ivoiriennes.</p></div>
      <div class="tl-item" style="padding-bottom:0"><div class="tl-year">Aujourd'hui</div><h4>Quatre pôles techniques</h4><p>Pneumatique, étanchéité, électrique et réseaux d'air comprimé : un partenaire unique pour la maintenance et les projets.</p></div>
    </div>
  </div>
</div></section>

<section><div class="wrap">
  <div class="sec-head reveal"><div><span class="eyebrow">Nos métiers</span><h2>Quatre expertises, un seul interlocuteur.</h2></div>
  <p class="lead">De la fourniture d'un simple raccord à l'installation complète d'un réseau d'air comprimé, nous couvrons toute la chaîne.</p></div>
  <div class="metiers">{metiers}</div>
</div></section>



<section><div class="wrap">
  <div class="sec-head reveal"><div><span class="eyebrow">Comment ça marche</span><h2>Du besoin à la mise en service.</h2></div></div>
  <div class="process-grid">
    <div class="step reveal">{SVG('<path d="M21 15a2 2 0 0 1-2 2H7l-4 4V5a2 2 0 0 1 2-2h14a2 2 0 0 1 2 2z"/>',1.8)}<h4>Expression du besoin</h4><p>Une référence, une photo de plaque ou un problème : nous partons de là.</p></div>
    <div class="step reveal">{SVG('<circle cx="11" cy="11" r="7"/><path d="M20 20l-3.5-3.5"/>',1.8)}<h4>Diagnostic &amp; conseil</h4><p>Nos techniciens identifient la pièce exacte ou l'équivalent adapté.</p></div>
    <div class="step reveal">{SVG('<path d="M9 11h6M9 15h4M7 3h7l5 5v11a2 2 0 0 1-2 2H7a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2z"/>',1.8)}<h4>Offre claire</h4><p>Prix, délai et disponibilité en stock clairement indiqués.</p></div>
    <div class="step reveal">{SVG('<path d="M14.7 6.3a4 4 0 0 0-5.4 5.4L3 18l3 3 6.3-6.3a4 4 0 0 0 5.4-5.4l-2.5 2.5-2.4-.6-.6-2.4z"/>',1.8)}<h4>Livraison &amp; SAV</h4><p>Retrait au comptoir, livraison, installation et suivi après-vente.</p></div>
  </div>
</div></section>

'''

def services_page():
    tabs = "".join(f'<button class="svc-tab{" active" if i==0 else ""}" role="tab" data-i="{i}" data-slug="{s}"><span class="num">0{i+1}</span><b>{e(n)}</b>{I_ARROW}</button>' for i, (s, n, *_ ) in enumerate(SERVICES))
    panels = "".join(f'''<div class="svc-panel{" active" if i==0 else ""}" data-i="{i}">
  <div><span class="eyebrow">{tag}</span><h3>{e(t)}</h3><p>{e(txt)}</p><ul class="svc-list">{"".join(f"<li>{e(l)}</li>" for l in li)}</ul>
  <div style="display:flex;gap:.7rem;flex-wrap:wrap">{f'<a href="catalogue.html" class="btn btn-primary">Voir les vérins {I_ARROW}</a>' if cat=="Pneumatique" else f'<a href="contact.html?domaine={e(n)}" class="btn btn-primary">Demander un devis {I_ARROW}</a>'}<a href="tel:{TEL1}" class="btn btn-ghost">Nous appeler</a></div></div>
  <div class="svc-visual"><span class="tag mono">{tag}</span>{cat_svg(cat,"")}<div class="brands-mini">{"".join(f"<span>{e(b)}</span>" for b in br)}</div></div></div>'''
        for i, (s, n, tag, t, txt, li, br, cat) in enumerate(SERVICES))
    faq = [("Êtes-vous distributeur officiel des marques présentées ?","Oui. HELP INDUSTRIE est distributeur agréé à Abidjan des marques FESTO, AIGNEP, COMEX, M&amp;M, ROTORK, MEI et JORC. Nous proposons aussi des gammes AUTONICS et FINDER pour l'électrique et l'automatisme."),
           ("Je n'ai qu'une ancienne référence ou une photo de la pièce. Pouvez-vous m'aider ?","Absolument. Envoyez-nous la photo de la plaque signalétique ou la référence par e-mail : nous identifions la pièce d'origine ou un équivalent compatible."),
           ("Installez-vous des réseaux d'air comprimé ?","Oui, c'est l'un de nos savoir-faire historiques : conception, installation et optimisation, avec détection de fuites par ultrasons."),
           ("Où se trouve votre comptoir ?",f"{ADDR}, Abidjan. Appelez-nous avant de passer pour vérifier la disponibilité de votre article.")]
    faq_html = "".join(f'<details{" open" if i==0 else ""}><summary>{q}<span class="pm">+</span></summary><p>{a}</p></details>' for i, (q, a) in enumerate(faq))
    return page_head("", [("Nos métiers", "")], "", "Nos métiers", "Quatre expertises techniques, un seul interlocuteur pour la maintenance et les projets industriels.") + f'''
<section id="services"><div class="wrap"><div class="services-layout reveal"><div class="svc-tabs" role="tablist" id="svcTabs">{tabs}</div><div>{panels}</div></div></div></section>
<section class="calc" id="calculateur" style="padding-top:clamp(70px,9vw,120px)"><div class="wrap"><div class="calc-card reveal">
  <img class="swoosh" src="assets/img/icon-blue.png" alt="" aria-hidden="true">
  <div style="position:relative;z-index:1"><span class="eyebrow">Outil gratuit</span><h3>Combien vous coûtent vos fuites d'air&nbsp;?</h3>
  <p class="lead">Dans la plupart des usines, une part importante de l'air comprimé produit se perd en fuites. Estimez ce gaspillage, puis demandez un audit avec nos détecteurs à ultrasons JORC LOCATOR.</p>
  <a href="contact.html?domaine=Audit" class="btn btn-white" style="margin-top:1.8rem">Demander un audit {I_ARROW}</a></div>
  <div class="calc-form">
    <div class="range-row"><label for="r1">Nombre de fuites estimées <output id="o1">20</output></label><input type="range" id="r1" min="1" max="150" value="20"></div>
    <div class="range-row"><label for="r2">Diamètre moyen de fuite <output id="o2">1,5 mm</output></label><input type="range" id="r2" min="0.5" max="4" step="0.5" value="1.5"></div>
    <div class="range-row"><label for="r3">Heures de fonctionnement / an <output id="o3">6 000 h</output></label><input type="range" id="r3" min="1000" max="8760" step="250" value="6000"></div>
    <div class="range-row"><label for="r4">Coût électricité (FCFA/kWh) <output id="o4">90</output></label><input type="range" id="r4" min="50" max="200" step="5" value="90"></div>
    <div class="calc-result"><div><div class="v" id="resKwh">—</div><div class="k">kWh perdus / an</div></div><div><div class="v" id="resCost" style="color:var(--blue)">—</div><div class="k">FCFA perdus / an</div></div></div>
    <p class="calc-note">Estimation indicative à 6 bar, ~0,12 kWh/m³ d'air produit. Un audit sur site donne le chiffre réel.</p>
  </div></div></div></section>
<section><div class="wrap faq-grid">
  <div class="reveal"><span class="eyebrow">Questions fréquentes</span><h2 style="margin-top:.8rem">Vous vous demandez…</h2><p class="lead" style="margin-top:1rem">Une autre question ? Notre équipe commerciale vous répond par téléphone ou par e-mail.</p><a href="mailto:{MAIL}" class="btn btn-dark" style="margin-top:1.6rem">Écrire à l'équipe</a></div>
  <div class="reveal">{faq_html}</div>
</div></section>'''

def contact_page():
    return page_head("", [("Contact & devis", "")], "", "Contact &amp; demande de devis", "Réponse sous 24 h ouvrées avec prix, délai et disponibilité.") + f'''
<section class="contact"><div class="wrap contact-grid">
  <div class="reveal">
    <span class="eyebrow">Coordonnées</span><h2 style="margin-top:.8rem">Parlons de votre besoin.</h2>
    <div class="contact-cards">
      <a class="c-card" href="tel:{TEL1}"><div class="c-ico">{I_PHONE}</div><div><div class="k">Téléphone</div><div class="v">{TEL1_H}</div><div class="v" style="font-weight:500;font-size:.95rem">{TEL2_H}</div></div></a>
      <a class="c-card" href="mailto:{MAIL}"><div class="c-ico">{I_MAIL}</div><div><div class="k">E-mail</div><div class="v">{MAIL}</div></div></a>
      <div class="c-card"><div class="c-ico">{I_PIN}</div><div><div class="k">Adresse</div><div class="v">13, Rue des Selliers · Zone 1</div><div style="font-size:.93rem;color:var(--grey)">Treichville · 16 BP 326 Abidjan 16 · Côte d'Ivoire</div></div></div>
    </div>
    <div class="map"><iframe loading="lazy" title="Carte HELP INDUSTRIE Treichville" src="https://www.google.com/maps?q=Rue+des+Selliers,+Zone+1,+Treichville,+Abidjan&output=embed"></iframe></div>
  </div>
  <form class="quote reveal" id="quoteForm" novalidate>
    <h3>Demande de devis</h3><p>Ajoutez des articles depuis le catalogue, ou décrivez simplement votre besoin.</p>
    <div class="quote-items"><div class="qi-head"><span>Articles sélectionnés</span><a href="catalogue.html" style="color:var(--blue);font-size:.85rem">+ Ajouter</a></div><ul id="qList"></ul></div>
    <div class="f-row"><div class="field"><label for="fn">Nom &amp; prénom *</label><input id="fn" required autocomplete="name"></div><div class="field"><label for="fc">Entreprise</label><input id="fc" autocomplete="organization"></div></div>
    <div class="f-row"><div class="field"><label for="fe">E-mail *</label><input id="fe" type="email" required autocomplete="email"></div><div class="field"><label for="ft">Téléphone</label><input id="ft" type="tel" autocomplete="tel"></div></div>
    <div class="field"><label for="fs">Domaine</label><select id="fs"><option>Pneumatique</option><option>Étanchéité</option><option>Électrique</option><option>Air comprimé / Industriel</option><option>Audit fuites d'air comprimé</option><option>Fiche technique</option><option>Autre</option></select></div>
    <div class="field"><label for="fm">Votre besoin *</label><textarea id="fm" required placeholder="Références, quantités, contexte (panne, projet, maintenance)…"></textarea></div>
    <button type="submit" class="btn btn-primary" style="width:100%;justify-content:center">Envoyer ma demande {I_ARROW}</button>
    <div class="form-ok" id="formOk">Votre logiciel de messagerie s'ouvre avec la demande pré-remplie. Il ne reste qu'à cliquer sur « Envoyer ».</div>
  </form>
</div></section>'''

# ------------------------------------------------------------------ catalogue : catégories → types → références
TYPES, SERIES = {}, {}          # code type → dict ; code série → dict
CATS = []                       # [(nom catégorie, slug)]
def slug_cat(c): return slugify(c)
def cat_url(c): return f"categories/{slug_cat(c)}.html"
def type_url(tc): return f"types/{TYPES[tc]['slug']}.html"
def ser(p): return SERIES.get(p.get("gamme", ""), {})
def ptype(p): return p.get("type_produit") or ser(p).get("type_produit", "")
def series_label(p): return f'{p["marque"]} {p.get("serie") or p.get("gamme","")}'.strip()

def opts(s):
    out = []
    for part in re.split(r"\s*\|\s*", s or ""):
        if ":" in part:
            k, v = part.split(":", 1); out.append((k.strip(), v.strip()))
    return out
def force6(d):
    import math; return round(0.6 * math.pi * float(d) ** 2 / 4)
def fmt(n): return f"{n:,}".replace(",", " ")

def cyl_svg(code, cls="ph-svg"):
    if code == "ADN":
        body = '<rect x="40" y="38" width="70" height="64" rx="4"/><rect x="48" y="44" width="10" height="52" fill="currentColor"/><path d="M58 70h112"/><rect x="166" y="62" width="14" height="16" rx="2"/><circle cx="54" cy="30" r="4"/><circle cx="96" cy="30" r="4"/>'
    elif code == "DSNU":
        body = '<rect x="18" y="52" width="16" height="36" rx="6"/><rect x="34" y="56" width="96" height="28" rx="14"/><rect x="130" y="52" width="16" height="36" rx="6"/><rect x="60" y="58" width="8" height="24" fill="currentColor"/><path d="M146 70h40"/><circle cx="26" cy="44" r="4"/><circle cx="138" cy="44" r="4"/>'
    else:
        body = '<rect x="14" y="40" width="18" height="60" rx="3"/><rect x="32" y="46" width="112" height="48" rx="3"/><path d="M32 56h112M32 84h112" opacity=".45"/><rect x="144" y="40" width="18" height="60" rx="3"/><rect x="56" y="50" width="10" height="40" fill="currentColor"/><path d="M162 70h28"/><circle cx="23" cy="32" r="4"/><circle cx="153" cy="32" r="4"/>'
    return f'<svg class="{cls}" viewBox="0 0 200 140" fill="none" stroke="currentColor" stroke-width="3">{body}</svg>'

def rac_svg(st, cls="ph-svg"):
    if st in ("Coudé fileté", "Union coudée", "Douille coudée"):
        base = '<path d="M40 40h60a20 20 0 0 1 20 20v56" fill="none"/><rect x="28" y="22" width="20" height="36" rx="4" fill="currentColor" stroke="none" opacity=".9"/><path d="M8 32h20M8 48h20" opacity=".5"/>'
        if st == "Coudé fileté":
            end = '<path d="M102 116h36v22h-36z" fill="currentColor" stroke="none" opacity=".9"/><rect x="108" y="138" width="24" height="0" /><path d="M106 96h28M106 104h28M106 112h28" opacity=".6"/><rect x="104" y="86" width="32" height="30" rx="2"/>'
            base = base.replace('v56', 'v26')
        elif st == "Union coudée":
            end = '<rect x="102" y="104" width="36" height="20" rx="4" fill="currentColor" stroke="none" opacity=".9"/><path d="M112 124v14M128 124v14" opacity=".5"/>'
        else:
            end = '<rect x="110" y="100" width="20" height="38" rx="3"/>'
        return f'<svg class="{cls}" viewBox="0 0 160 145" fill="none" stroke="currentColor" stroke-width="3">{base}{end}<path d="M56 30h44a32 32 0 0 1 32 32v40" opacity=".35"/></svg>'
    if st == "Fileté mâle":
        body = '<path d="M14 58h40M14 66h40M14 74h40M14 82h40" opacity=".6"/><rect x="14" y="52" width="40" height="36" rx="2"/><path d="M54 46h26v48H54z" fill="currentColor" stroke="none" opacity=".9"/><rect x="80" y="54" width="56" height="32" rx="6"/><rect x="136" y="50" width="20" height="40" rx="4" fill="currentColor" stroke="none" opacity=".9"/><path d="M156 62h38M156 78h38" opacity=".5"/>'
    elif st == "Union réduit":
        body = '<path d="M4 58h46M4 82h46" opacity=".5"/><rect x="50" y="48" width="22" height="44" rx="4" fill="currentColor" stroke="none" opacity=".9"/><path d="M72 54h34l16 8v16l-16 8H72z"/><rect x="122" y="56" width="18" height="28" rx="4" fill="currentColor" stroke="none" opacity=".9"/><path d="M140 64h54M140 76h54" opacity=".5"/>'
    else:
        body = '<path d="M6 62h44M6 78h44" opacity=".5"/><rect x="50" y="52" width="22" height="36" rx="4" fill="currentColor" stroke="none" opacity=".9"/><rect x="72" y="56" width="56" height="28" rx="6"/><path d="M84 56v28M116 56v28" opacity=".4"/><rect x="128" y="52" width="22" height="36" rx="4" fill="currentColor" stroke="none" opacity=".9"/><path d="M150 62h44M150 78h44" opacity=".5"/>'
    return f'<svg class="{cls}" viewBox="0 0 200 140" fill="none" stroke="currentColor" stroke-width="3">{body}</svg>'

def type_svg(t, cls="ph-svg"):
    if t["kind"] == "generique": return gen_svg(t.get("dessin", ""), cls)
    if t["kind"] == "raccord": return rac_svg("Coudé fileté" if t.get("dessin") == "coude" else "Fileté mâle", cls)
    return cyl_svg(t.get("dessin", ""), cls)
def prod_svg(p, cls="ph-svg"):
    if p.get("sous_type") and TYPES.get(ptype(p), {}).get("kind") == "raccord": return rac_svg(p["sous_type"], cls)
    t = TYPES.get(ptype(p)); return type_svg(t, cls) if t else cyl_svg("", cls)

def pcard(s, root):
    img = link(s.get("image"), root, "images/produits")
    th = f'<img src="{e(img)}" alt="" loading="lazy">' if img else prod_svg(s)
    u = f'{root}produits/{s["slug"]}.html'
    return f'''<article class="pcard"><a class="thumb" href="{u}">{th}</a><div class="body">
      <div class="meta"><span class="prod-brand">{e(series_label(s))}</span>{dispo_badge(s.get("disponibilite"))}</div>
      <h4><a href="{u}">{e(s["nom"])}</a></h4><span class="ref">Réf. {e(s["reference"])}</span>
      <div class="acts"><a class="voir" href="{u}">Voir la fiche</a><button class="add-quote" data-item="{e(s["nom"]+" — réf. "+s["reference"])}"></button></div></div></article>'''

def type_stats(tc, prods):
    """Valeurs agrégées toutes marques confondues pour un type."""
    pp = [p for p in prods if ptype(p) == tc]
    sr = [g for g in SERIES.values() if g.get("type_produit") == tc]
    sr += [SERIES[c] for c in dict.fromkeys(p.get("gamme", "") for p in pp) if c in SERIES and SERIES[c] not in sr]
    diam = sorted({int(d) for g in sr for d in g.get("diametres", "").split(",") if d.strip().isdigit()})
    return sr, diam, pp

def type_card(tc, prods, root):
    t = TYPES[tc]; sr, diam, pp = type_stats(tc, prods)
    if t["kind"] == "generique":
        ser_ = list(dict.fromkeys(series_label(p) for p in pp))
        dl = f'<div><dt>Séries</dt><dd>{e(", ".join(ser_[:4]))}{"…" if len(ser_) > 4 else ""}</dd></div>'
    elif t["kind"] == "raccord":
        tubes = sorted({int(x) for p in pp for x in re.findall(r"Ø (\d+)", p.get("raccord_1", "") + " " + p.get("raccord_2", ""))})
        dl = f'<div><dt>Ø tube</dt><dd>{" · ".join(map(str, tubes))} mm</dd></div><div><dt>Forme</dt><dd>{"Coudée à 90°" if t.get("dessin") == "coude" else "Droite"}</dd></div>'
    else:
        courses = [g.get("course", "") for g in sr]
        dl = f'<div><dt>Ø piston</dt><dd>{diam[0]} à {diam[-1]} mm</dd></div><div><dt>Norme</dt><dd>{e(t["norme"])}</dd></div>' if diam else ""
    brands = sorted({p["marque"] for p in pp})
    return f'''<a class="gcard" href="{root}{type_url(tc)}">
      <div class="gvis">{f'<span class="gnorm">{e(t["norme"])}</span>' if t.get("norme") else ""}{type_svg(t)}</div>
      <div class="gbody"><span class="eyebrow">{e(t["categorie"])}</span><h3>{e(t["nom"])}</h3><p>{e(t["resume"])}</p>
      <dl>{dl}</dl><span class="more">{len(pp)} référence{"s" if len(pp) > 1 else ""}{" · " + e(", ".join(brands)) if brands else ""} →</span></div></a>'''

def cat_card(c, prods, root):
    tcs = [tc for tc, t in TYPES.items() if t["categorie"] == c]
    n = sum(1 for p in prods if TYPES.get(ptype(p), {}).get("categorie") == c)
    t0 = TYPES[tcs[0]]
    chips = "".join(f'<span>{e(TYPES[tc]["nom"])}</span>' for tc in tcs)
    return f'''<a class="catcard" href="{root}{cat_url(c)}"><div class="cc-vis">{type_svg(t0)}</div>
      <div class="cc-body"><h3>{e(c)}</h3><div class="cc-chips">{chips}</div><span class="more">{n} références · {len(tcs)} type{"s" if len(tcs) > 1 else ""} →</span></div></a>'''

def catalogue_page(prods):
    cards = "".join(cat_card(c, prods, "") for c, _ in CATS)
    return page_head("", [("Catalogue", "")], "", "Catalogue", f"Choisissez une catégorie, ou recherchez directement parmi nos {len(prods)} références.") + f'''
<section style="padding:2.6rem 0 1rem"><div class="wrap"><div class="catcards">{cards}</div></div></section>
<section style="padding-top:2rem" id="results"><div class="wrap">
  <h2 style="font-size:clamp(1.6rem,3vw,2.2rem);margin-bottom:1.2rem">Toutes les références</h2>
  <div class="cat-controls"><div class="search">{I_SEARCH}<input type="search" id="cq" placeholder="Référence, n° d'article, type… (ex. vérin compact 32, QS-1/4-8, 153032)" aria-label="Rechercher"></div>
  <button class="btn btn-ghost filters-toggle" id="ftoggle">Filtres</button></div>
  <div class="cat-layout">
    <aside class="side"><div><h6>Type de produit</h6><ul class="side-list" id="fCat"></ul></div><div><h6>Marque</h6><ul class="side-list" id="fMq"></ul></div><div><h6>Ø piston / Ø tube</h6><ul class="side-list side-scroll" id="fBrand"></ul></div>
      <div style="background:var(--blue-l);padding:1.2rem"><b>Pas trouvé ?</b><p style="font-size:.92rem;color:var(--grey);margin:.4rem 0 .8rem">Envoyez-nous la référence de votre ancienne pièce : nous trouvons l'équivalent.</p><a href="contact.html" style="color:var(--blue);font-weight:700">Nous écrire →</a></div></aside>
    <div><div class="res-bar"><span id="rcount"></span><label>Trier : <select id="csort"><option value="pert">Pertinence</option><option value="diam">Taille</option><option value="az">Référence A → Z</option></select></label></div>
      <div class="cat-grid" id="pgrid"></div><div class="pager" id="pager"></div></div>
  </div>
</div></section>'''

def category_page(c, prods):
    root = "../"
    tcs = [tc for tc, t in TYPES.items() if t["categorie"] == c]
    cards = "".join(type_card(tc, prods, root) for tc in tcs)
    cmp = ""
    vtcs = [tc for tc in tcs if TYPES[tc]["kind"] == "verin"]
    if len(vtcs) > 1:
        tcs_all, tcs = tcs, vtcs
        rows = []
        def agg(tc):
            sr, diam, pp = type_stats(tc, prods)
            return {"norme": TYPES[tc]["norme"], "diam": " · ".join(map(str, diam)) + " mm" if diam else "—",
                    "resume": TYPES[tc]["resume"], "app": TYPES[tc]["applications"].replace(" | ", ", ")}
        A = {tc: agg(tc) for tc in tcs}
        head = "".join(f"<th>{e(TYPES[tc]['nom'])}</th>" for tc in tcs)
        line = lambda lab, k: f"<tr><th>{lab}</th>" + "".join(f"<td>{e(A[tc][k])}</td>" for tc in tcs) + "</tr>"
        cmp = f'''<div class="compare reveal"><h3>Quel vérin choisir&nbsp;?</h3><table class="specs cmp"><thead><tr><th></th>{head}</tr></thead><tbody>
          {line("En bref", "resume")}{line("Norme", "norme")}{line("Diamètres", "diam")}{line("Idéal pour", "app")}</tbody></table></div>'''
        tcs = tcs_all
    n = sum(1 for p in prods if TYPES.get(ptype(p), {}).get("categorie") == c)
    others = "".join(cat_card(o, prods, root) for o, _ in CATS if o != c)
    body = page_head(root, [("Catalogue", "catalogue.html"), (c, "")], "", e(c), f"{len(tcs)} type{'s' if len(tcs) > 1 else ''} de {c.lower()}, {n} références. Choisissez le type qui correspond à votre besoin.") + f'''
<section style="padding:2.6rem 0 1rem"><div class="wrap"><div class="gcards">{cards}</div>{cmp}</div></section>
{f'<section><div class="wrap"><div class="sec-head"><div><span class="eyebrow">Aussi au catalogue</span><h2 style="font-size:clamp(1.6rem,3vw,2.2rem)">Autres catégories</h2></div></div><div class="catcards">{others}</div></div></section>' if others else ""}'''
    return f"{c} — catalogue HELP INDUSTRIE Abidjan", body

def series_info(sr):
    out = ""
    for g in sr:
        bits = [x for x in [g.get("norme") and f"norme {g['norme']}", g.get("diametres") and f"Ø {g['diametres'].split(',')[0]} à {g['diametres'].split(',')[-1]} mm", g.get("course") and f"course {g['course']}", g.get("pression") and f"pression {g['pression']}", g.get("temperature") and f"température {g['temperature']}"] if x]
        out += f'<div class="sinfo"><b>{e(g["marque"])} {e(g["code"])}</b><span>{e(", ".join(bits))}</span></div>'
    return out

def docs_for(sr):
    return "".join(f'<a class="doc" href="{e(u)}" target="_blank" rel="noopener"><span class="di">{ic}</span><span><b>{lab}</b><small>{sub}</small></span></a>'
                   for g in sr for u, ic, lab, sub in [(g.get("catalogue"), "PDF", f"Catalogue {g['marque']} {g['code']}", "Caractéristiques, dimensions, codes de commande")] if u)

GEN_ICON = {  # pictos génériques (viewBox 0 0 200 140)
 "distributeur": '<rect x="30" y="44" width="120" height="44" rx="4"/><path d="M60 44v44M90 44v44M120 44v44" opacity=".35"/><rect x="150" y="50" width="34" height="32" rx="3" fill="currentColor" stroke="none" opacity=".9"/><path d="M52 88v20M90 88v20M128 88v20M70 44V28M110 44V28"/>',
 "terminal": '<rect x="20" y="78" width="160" height="30" rx="3"/>' + "".join(f'<rect x="{30+i*36}" y="34" width="26" height="44" rx="3"/><rect x="{34+i*36}" y="22" width="18" height="12" fill="currentColor" stroke="none" opacity=".9"/>' for i in range(4)),
 "accessoire": '<rect x="24" y="50" width="152" height="40" rx="4"/><circle cx="52" cy="70" r="8"/><circle cx="100" cy="70" r="8"/><circle cx="148" cy="70" r="8"/><path d="M24 100h152" opacity=".4"/>',
 "namur": '<rect x="40" y="40" width="90" height="50" rx="4"/><rect x="130" y="46" width="40" height="38" rx="3" fill="currentColor" stroke="none" opacity=".9"/><path d="M40 100h90M60 90v10M110 90v10M70 40V26h30v14"/>',
 "manuel": '<rect x="40" y="56" width="110" height="40" rx="4"/><path d="M95 56V30"/><circle cx="95" cy="24" r="10" fill="currentColor" stroke="none"/><path d="M60 96v18M95 96v18M130 96v18"/>',
 "logique": '<rect x="50" y="36" width="100" height="68" rx="6"/><path d="M20 56h30M20 84h30M150 70h30"/><path d="M78 56h20a14 14 0 0 1 0 28H78z" fill="currentColor" stroke="none" opacity=".9"/>',
 "vanne-bille": '<path d="M10 62h50M140 62h50M10 82h50M140 82h50" opacity=".6"/><rect x="60" y="50" width="80" height="44" rx="6"/><circle cx="100" cy="72" r="16"/><path d="M92 72h16" stroke-width="5"/><path d="M100 50V34"/><rect x="72" y="10" width="56" height="24" rx="3" fill="currentColor" stroke="none" opacity=".9"/>',
 "vanne-siege": '<path d="M10 90h50M140 90h50M10 110h50M140 110h50" opacity=".6"/><path d="M60 84h80v32H60z"/><path d="M100 84L130 30"/><rect x="112" y="6" width="44" height="34" rx="6" transform="rotate(30 134 23)" fill="currentColor" stroke="none" opacity=".9"/>',
 "electrovanne": '<path d="M10 92h50M140 92h50M10 112h50M140 112h50" opacity=".6"/><rect x="60" y="84" width="80" height="36" rx="5"/><path d="M100 84V64"/><rect x="74" y="20" width="52" height="44" rx="4" fill="currentColor" stroke="none" opacity=".9"/><path d="M126 34h20" />',
 "manchon": '<path d="M10 60h40M150 60h40M10 84h40M150 84h40" opacity=".6"/><rect x="50" y="46" width="100" height="52" rx="10"/><path d="M60 72c20-16 60-16 80 0c-20 16-60 16-80 0z"/>',
 "regulateur": '<rect x="56" y="40" width="88" height="60" rx="6"/><circle cx="100" cy="70" r="18"/><path d="M100 70l10-10"/><path d="M20 70h36M144 70h36"/><rect x="84" y="100" width="32" height="24" rx="3" fill="currentColor" stroke="none" opacity=".9"/>',
 "venturi": '<path d="M14 56h50l20 10h32l20-10h50M14 84h50l20-10h32l20 10h50"/><path d="M100 66V30"/><rect x="86" y="16" width="28" height="14" rx="3" fill="currentColor" stroke="none" opacity=".9"/>',
 "vacuostat": '<circle cx="100" cy="62" r="36"/><path d="M72 76a32 32 0 1 1 56 0"/><path d="M100 62l-18-14"/><path d="M90 98h20v26H90z" fill="currentColor" stroke="none" opacity=".9"/>',
 "purgeur": '<rect x="64" y="24" width="72" height="80" rx="10"/><path d="M64 48h72" opacity=".4"/><path d="M100 104v24"/><path d="M30 36h34M136 36h34"/><path d="M92 76c0-10 8-18 8-18s8 8 8 18a8 8 0 0 1-16 0z" fill="currentColor" stroke="none"/>',
 "fixation": '<rect x="70" y="40" width="60" height="60" rx="6"/><circle cx="100" cy="70" r="14"/><path d="M30 70h40M130 70h40"/><circle cx="30" cy="70" r="8" fill="currentColor" stroke="none"/><circle cx="170" cy="70" r="8" fill="currentColor" stroke="none"/>',
 "outil": '<path d="M40 110l50-50M90 60l40-40 20 20-40 40"/><path d="M60 40l60 60" opacity=".5"/><rect x="118" y="14" width="30" height="16" rx="3" transform="rotate(45 133 22)" fill="currentColor" stroke="none" opacity=".9"/>',
}
def gen_svg(key, cls="ph-svg"):
    return f'<svg class="{cls}" viewBox="0 0 200 140" fill="none" stroke="currentColor" stroke-width="3">{GEN_ICON.get(key, GEN_ICON["accessoire"])}</svg>'

def keyspecs_of(p, n=3):
    """Les n premières caractéristiques utiles d'une référence (hors marque/série)."""
    return [(re.sub(r"\s*\(.*?\)", "", k), v) for k, v in specs(p.get("caracteristiques")) if k][:n]

def generic_type_page(tc, prods):
    root = "../"; t = TYPES[tc]
    sr, _, pp = type_stats(tc, prods)
    pp.sort(key=lambda p: (p.get("gamme", ""), p["reference"]))
    marques = sorted({p["marque"] for p in pp})
    series = sorted(dict.fromkeys(p.get("gamme", "") for p in pp), key=lambda g: -sum(1 for p in pp if p.get("gamme") == g))
    keyspecs = [("Marques", ", ".join(marques)), ("Séries", ", ".join(series_label(p) for p in {p.get("gamme"): p for p in pp}.values())), ("Références", f"{len(pp)} en ligne")]
    ks = "".join(f'<div><dt>{e(k)}</dt><dd>{e(v)}</dd></div>' for k, v in keyspecs if v)
    adv = "".join(f"<li>{e(a)}</li>" for a in re.split(r"\s*\|\s*", t["avantages"]) if a)
    groups = ""
    for g in series:
        items = [p for p in pp if p.get("gamme", "") == g]
        gi = SERIES.get(g, {})
        rows = ""
        for p in items:
            img = link(p.get("image"), root, "images/produits")
            th = f'<img src="{e(img)}" alt="" loading="lazy">' if img else prod_svg(p)
            ksp = " · ".join(f"{v}" for k, v in keyspecs_of(p, 3))
            fu = link(p.get("fiche_technique"), root, "docs")
            rows += (f'<tr data-mq="{e(p["marque"])}" data-g="{e(g)}" data-q="{e((p["reference"] + " " + p["nom"] + " " + ksp + " " + p.get("code_article","") + " " + p.get("mots_cles","")).lower())}">'
                     f'<td class="gthm"><a href="{root}produits/{p["slug"]}.html">{th}</a></td>'
                     f'<td><a href="{root}produits/{p["slug"]}.html" class="sref">{e(p["reference"])}</a><small class="gname">{e(p["nom"])}</small></td>'
                     f'<td class="gks">{e(ksp)}</td><td>{e(p.get("code_article",""))}</td><td>{dispo_badge(p.get("disponibilite"))}</td>'
                     f'<td><div class="tact">' + (f'<a href="{e(fu)}" target="_blank" rel="noopener" class="mini">Fiche PDF</a>' if fu else "")
                     + f'<button class="add-quote" data-item="{e(p["nom"] + " — réf. " + p["reference"])}"></button></div></td></tr>')
        groups += f'''<div class="rgroup" id="s-{slugify(g)}"><div class="rg-head">{gen_svg(t.get("dessin",""))}<div><h3>{e(gi.get("marque","") + " " + (gi.get("libelle") or g))}</h3><p>{e(gi.get("sous_titre",""))}</p></div></div>
  <div class="scroll"><table class="specs sizetable gtable"><thead><tr><th></th><th>Référence</th><th>Caractéristiques</th><th>N° article</th><th>Disponibilité</th><th></th></tr></thead><tbody>{rows}</tbody></table></div></div>'''
    ser_opts = '<option value="">Toutes</option>' + "".join(f'<option value="{e(g)}">{e(SERIES.get(g,{}).get("marque","") + " " + (SERIES.get(g,{}).get("libelle") or g))}</option>' for g in series)
    others = "".join(type_card(o, prods, root) for o, ot in TYPES.items() if ot["categorie"] == t["categorie"] and o != tc)
    body = page_head(root, [("Catalogue", "catalogue.html"), (t["categorie"], cat_url(t["categorie"])), (t["nom"], "")], "", "", "").replace("<h1></h1>", "") + f"""
<section style="padding-top:2.4rem"><div class="wrap prod-hero">
  <div class="media gmedia reveal">{gen_svg(t.get("dessin",""))}{f'<span class="gnorm big">{e(t["norme"])}</span>' if t.get("norme") else ""}</div>
  <div class="pinfo">
    <span class="eyebrow">{e(t["categorie"])}</span>
    <h1>{e(t["nom"])}</h1>
    <p class="short" style="margin:.8rem 0 0">{e(t["description"].split(chr(10))[0])}</p>
    <dl class="keyspecs">{ks}</dl>
  </div>
</div></section>
<section style="padding-top:0" id="refs"><div class="wrap">
  <div class="sec-head"><div><span class="eyebrow">Trouver ma pièce</span><h2>Toutes les références.</h2></div><p class="lead">Filtrez par série ou tapez une partie de la référence, du n° d'article ou une caractéristique (ex. 5/2, G1/4, 24 V).</p></div>
  <div class="rfilter"><div class="field"><label for="gser">Série</label><select id="gser">{ser_opts}</select></div><div class="field" style="flex:2"><label for="gq">Rechercher</label><input id="gq" type="search" placeholder="Référence, n° d'article, caractéristique…"></div><span id="rcnt" class="rcnt"></span></div>
  {groups}
</div></section>
<section style="padding-top:0"><div class="wrap gamme-cols">
  <div><span class="eyebrow">Présentation</span>{"".join(f'<p class="gtext">{e(x)}</p>' for x in t["description"].split(chr(10)))}</div>
  <div><span class="eyebrow">Points forts</span><ul class="svc-list" style="grid-template-columns:1fr;margin-top:1rem">{adv}</ul></div>
</div></section>
<section class="similar"><div class="wrap">
  <div class="sec-head"><div><span class="eyebrow">Par marque et série</span><h2 style="font-size:clamp(1.6rem,3vw,2.2rem)">Séries proposées</h2></div></div>
  <div class="sinfos">{series_info(sr)}</div>
  <div class="docs" style="margin-top:1.4rem">{docs_for(sr)}<a class="doc" href="{root}contact.html?objet={html.escape("Question : " + t["nom"]).replace(" ", "%20")}"><span class="di">@</span><span><b>Une autre référence ?</b><small>Envoyez-nous le code de votre pièce</small></span></a></div>
</div></section>
{f'<section><div class="wrap"><div class="sec-head"><div><span class="eyebrow">{e(t["categorie"])}</span><h2 style="font-size:clamp(1.6rem,3vw,2.2rem)">Autres types</h2></div></div><div class="gcards two">{others}</div></div></section>' if others else ""}"""
    ld = {"@context": "https://schema.org", "@type": "ProductGroup", "name": t["nom"], "productGroupID": tc, "description": t["description"].split("\n")[0], "url": f"{DOMAIN}{type_url(tc)}"}
    return f'{t["nom"]} — HELP INDUSTRIE Abidjan', body, f'<script type="application/ld+json">{json.dumps(ld, ensure_ascii=False)}</script>'

def has_photo(p):
    return any(x and "symbole" not in x for x in re.split(r"\s*\|\s*", p.get("image", "")))

def thread_of_p(p):
    r1 = p.get("raccord_1", "")
    return re.sub(r"^Filetage mâle ", "", r1) if r1.startswith("Filetage mâle") else ""

def filters_for(t, pp):
    """[(clé, libellé, valeur(p) -> liste de valeurs, tri)] selon le type."""
    num = lambda x: float(re.sub(r"[^\d.]", "", x.replace(",", ".")) or 0)
    if t["kind"] == "verin":
        F = [("d", "Ø piston", lambda p: [p["diametre"]] if p.get("diametre") else [], num, " mm"),
             ("c", "Course", lambda p: [p["course"]] if p.get("course") else [], num, " mm")]
    elif t["kind"] == "raccord":
        F = [("f", "Forme", lambda p: [p["sous_type"]] if p.get("sous_type") else [], str, ""),
             ("th", "Filetage", lambda p: [thread_of_p(p)] if thread_of_p(p) else [], str, ""),
             ("tu", "Ø tube", lambda p: re.findall(r"Ø (\d+)", p.get("raccord_1", "") + " " + p.get("raccord_2", "")), num, " mm")]
    else:
        sp = lambda p, *ks: next((v for k, v in specs(p.get("caracteristiques")) for kk in ks if k == kk), "")
        F = [("fn", "Fonction", lambda p: [sp(p, "Fonction de distributeur")] if sp(p, "Fonction de distributeur") else [], str, ""),
             ("rc", "Raccord", lambda p: [sp(p, "Raccord de travail pneumatique", "Raccord pneumatique 1", "Raccord de vanne")] if sp(p, "Raccord de travail pneumatique", "Raccord pneumatique 1", "Raccord de vanne") else [], str, ""),
             ("tn", "Tension", lambda p: [sp(p, "Tension de service")] if sp(p, "Tension de service") else [], str, "")]
    out = []
    for k, lab, fn, key, unit in F:
        vals = sorted({v for p in pp for v in fn(p) if v and len(v) <= 28}, key=key)
        if len(vals) > 1: out.append((k, lab, fn, vals, unit))
    return out

def list_card(p, root, F):
    img = link(p.get("image"), root, "images/produits")
    u = f'{root}produits/{p["slug"]}.html'
    ks = [v for k, v in keyspecs_of(p, 3)] if TYPES.get(ptype(p), {}).get("kind") == "generique" else \
         ([x for x in [p.get("raccord_1", "").replace("Filetage mâle ", ""), p.get("raccord_2", "")] if x] if p.get("raccord_1") else
          [x for x in [p.get("diametre") and f'Ø {p["diametre"]} mm', p.get("course") and f'course {p["course"]} mm'] if x])
    q = " ".join([p["reference"], p["nom"], p.get("code_article", ""), p.get("mots_cles", ""), series_label(p)] + ks).lower()
    da = " ".join(f'data-{k}="{e(" ".join(v.replace(" ", "_") for v in fn(p)))}"' for k, lab, fn, vals, unit in F)
    return f'''<article class="pcard lcard" data-g="{e(p.get("gamme",""))}" data-q="{e(q)}" {da}><a class="thumb" href="{u}"><img src="{e(img)}" alt="{e(p["nom"])}" loading="lazy"></a><div class="body">
      <div class="meta"><span class="prod-brand">{e(series_label(p))}</span>{dispo_badge(p.get("disponibilite"))}</div>
      <h4><a href="{u}">{e(p["reference"])}</a></h4><span class="lname">{e(p["nom"])}</span>
      {f'<div class="lks">{"".join(f"<span>{e(x)}</span>" for x in ks)}</div>' if ks else ""}
      <div class="acts"><a class="voir" href="{u}">Voir la fiche</a><button class="add-quote" data-item="{e(p["nom"]+" — réf. "+p["reference"])}"></button></div></div></article>'''

def list_page(tc, prods, after=""):
    root = "../"; t = TYPES[tc]
    sr, _, pp = type_stats(tc, prods)
    def sk(p):
        n = [float(x) for x in re.findall(r"\d+(?:\.\d+)?", p["reference"])] + [0, 0, 0]
        return (p.get("gamme", ""), n[:3], p["reference"])
    cnt = {}
    for p in pp: cnt[p.get("gamme", "")] = cnt.get(p.get("gamme", ""), 0) + 1
    pp = sorted(pp, key=lambda p: (-cnt[p.get("gamme", "")],) + sk(p))
    F = filters_for(t, pp)
    series = list(dict.fromkeys(p.get("gamme", "") for p in pp))
    sel = ""
    if len(series) > 1:
        sel += '<div class="field"><label for="tf-g">Série</label><select id="tf-g" class="tf" data-k="g"><option value="">Toutes</option>' + "".join(f'<option value="{e(g)}">{e(series_label(next(p for p in pp if p.get("gamme") == g)))}</option>' for g in series) + '</select></div>'
    for k, lab, fn, vals, unit in F:
        sel += f'<div class="field"><label for="tf-{k}">{e(lab)}</label><select id="tf-{k}" class="tf" data-k="{k}"><option value="">Tous</option>' + "".join(f'<option value="{e(v.replace(" ", "_"))}">{e(v)}{unit}</option>' for v in vals) + '</select></div>'
    cards = "".join(list_card(p, root, F) for p in pp)
    others = "".join(type_card(o, prods, root) for o, ot in TYPES.items() if ot["categorie"] == t["categorie"] and o != tc)
    adv = "".join(f"<li>{e(a)}</li>" for a in re.split(r"\s*\|\s*", t.get("avantages", "")) if a)
    body = page_head(root, [("Catalogue", "catalogue.html"), (t["categorie"], cat_url(t["categorie"])), (t["nom"], "")], e(t["categorie"]), e(t["nom"]),
                     f'{len(pp)} référence{"s" if len(pp) > 1 else ""} · {e(t["resume"])}') + f'''
<section class="lsec" id="references"><div class="wrap">
  <div class="lfilter"><div class="field lsearch"><label for="tq">Rechercher</label><input id="tq" type="search" placeholder="Référence, n° d'article, caractéristique…"></div>{sel}<button type="button" class="lreset" id="treset">Effacer</button><span id="tcount" class="rcnt"></span>{'<a href="#configurateur" class="btn btn-primary lcfg">Configurer un vérin ↓</a>' if 'id="configurateur"' in after else ""}</div>
  <div class="cat-grid lgrid" id="tgrid">{cards}</div>
  <p class="lempty" id="tempty" hidden>Aucune référence ne correspond. <a href="{root}contact.html?objet={html.escape("Recherche : " + t["nom"]).replace(" ", "%20")}">Demandez-nous la pièce →</a></p>
</div></section>
{after}
<section class="similar"><div class="wrap gamme-cols">
  <div><span class="eyebrow">À propos</span><h2 style="font-size:clamp(1.4rem,2.6vw,1.9rem);margin:.6rem 0 1rem">{e(t["nom"])}</h2>{"".join(f'<p class="gtext">{e(x)}</p>' for x in t["description"].split(chr(10)))}{f'<ul class="svc-list" style="grid-template-columns:1fr;margin-top:1rem">{adv}</ul>' if adv else ""}</div>
  <div><span class="eyebrow">Par marque et série</span><div class="sinfos" style="margin-top:1rem">{series_info(sr)}</div>
  <div class="docs" style="margin-top:1.4rem">{docs_for(sr)}<a class="doc" href="{root}contact.html?objet={html.escape("Question : " + t["nom"]).replace(" ", "%20")}"><span class="di">@</span><span><b>Une question ?</b><small>Réponse de nos techniciens sous 24 h</small></span></a></div></div>
</div></section>
{f'<section><div class="wrap"><div class="sec-head"><div><span class="eyebrow">{e(t["categorie"])}</span><h2 style="font-size:clamp(1.6rem,3vw,2.2rem)">Autres types</h2></div></div><div class="gcards two">{others}</div></div></section>' if others else ""}'''
    ld = {"@context": "https://schema.org", "@type": "ProductGroup", "name": t["nom"], "productGroupID": tc, "description": t["description"].split("\n")[0], "url": f"{DOMAIN}{type_url(tc)}"}
    return f'{t["nom"]} — HELP INDUSTRIE Abidjan', body, f'<script type="application/ld+json">{json.dumps(ld, ensure_ascii=False)}</script>'

def verin_type_page(tc, prods):
    root = "../"; t = TYPES[tc]
    sr, diam, pp = type_stats(tc, prods)
    pp.sort(key=lambda p: (p["marque"], float(p["diametre"] or 0), float(p["course"] or 0)))
    brands = sorted({p["marque"] for p in pp} | {g["marque"] for g in sr})
    keyspecs = [("Norme", t["norme"]), ("Ø piston", f"{diam[0]} à {diam[-1]} mm" if diam else ""), ("Fonctionnement", "Double effet"), ("Fluide", "Air comprimé"), ("Marques", ", ".join(brands)), ("Références", f"{len(pp)} en ligne")]
    ks = "".join(f'<div><dt>{e(k)}</dt><dd>{e(v)}</dd></div>' for k, v in keyspecs if v)
    adv = "".join(f"<li>{e(a)}</li>" for a in re.split(r"\s*\|\s*", t["avantages"]) if a)
    ftable = "".join(f"<tr><td>Ø {d} mm</td><td>{fmt(force6(d))} N</td><td>≈ {round(force6(d)/9.81)} kg</td></tr>" for d in diam)
    def init_for(g):
        import itertools
        am = [k for k, _ in opts(g.get("amortissements"))] or [""]; op = [k for k, _ in opts(g.get("options"))] or [""]
        cands = sorted([p for p in pp if p.get("gamme") == g["code"] and p.get("image")], key=lambda p: (abs(float(p["diametre"] or 0) - 40), float(p["course"] or 0)))
        for p in cands:
            for a, o in itertools.product(am, op):
                ref = g["modele_reference"].replace("{d}", str(p["diametre"])).replace("{s}", str(p["course"])).replace("{amort}", a).replace("{opt}", "" if o == "-" else o)
                ref = re.sub(r"--+", "-", ref)
                if ref == p["reference"]: return {"d": str(p["diametre"]), "s": str(p["course"]), "am": a, "op": o}
        return None
    cfg = {g["code"]: {"init": init_for(g), "label": f'{g["marque"]} {g["code"]}', "nom": f'{t["nom"][:-1]} {g["marque"]} {g["code"]}', "model": g.get("modele_reference", ""),
                       "d": [x.strip() for x in g.get("diametres", "").split(",") if x.strip()], "am": opts(g.get("amortissements")), "op": opts(g.get("options")),
                       "refs": {p["reference"]: {"img": link(p.get("image"), root, "images/produits"), "url": f'{root}produits/{p["slug"]}.html'} for p in pp if p.get("gamme") == g["code"]}} for g in sr if g.get("modele_reference")}
    strokes = sorted({10, 20, 25, 30, 40, 50, 60, 70, 80, 100, 125, 150, 160, 200, 250, 300, 320, 400, 500} | {int(p["course"]) for p in pp if str(p.get("course", "")).isdigit()})
    s_opts = "".join(f'<option value="{x}"{" selected" if x == 100 else ""}>{x} mm</option>' for x in strokes) + '<option value="autre">Autre course…</option>'
    ser_opts = "".join(f'<option value="{e(k)}">{e(v["label"])}</option>' for k, v in sorted(cfg.items(), key=lambda kv: kv[1]["init"] is None))
    refs = "".join(pcard(p, root) for p in pp) or '<p style="color:var(--grey)">Aucune référence publiée pour le moment.</p>'
    others = "".join(type_card(o, prods, root) for o, ot in TYPES.items() if ot["categorie"] == t["categorie"] and o != tc)
    config = f'''<section class="config-sec" id="configurateur"><div class="wrap">
  <div class="sec-head"><div><span class="eyebrow">Configurateur</span><h2>Composez votre vérin.</h2></div><p class="lead">Choisissez la série, le diamètre, la course et les options : la référence se construit en direct. Ajoutez-la à votre devis, nos techniciens la confirment.</p></div>
  <div class="config" data-series='{html.escape(json.dumps(cfg, ensure_ascii=False), quote=True)}'>
    <div class="cfg-form">
      <div class="field"><label for="cser">Marque &amp; série</label><select id="cser">{ser_opts}</select></div>
      <div class="field"><label for="cd">Diamètre du piston</label><select id="cd"></select></div>
      <div class="field"><label for="cs">Course</label><select id="cs">{s_opts}</select></div>
      <div class="field" id="csx-wrap" style="display:none"><label for="csx">Course personnalisée (mm)</label><input id="csx" type="number" min="1" value="175"></div>
      <div class="field"><label for="ca">Amortissement</label><select id="ca"></select></div>
      <div class="field" id="co-wrap"><label for="co">Extrémité de tige</label><select id="co"></select></div>
      <div class="range-row" style="margin-top:.6rem"><label for="cp">Pression de service <output id="cpo">6 bar</output></label><input type="range" id="cp" min="1" max="10" step="0.5" value="6"></div>
    </div>
    <div class="cfg-out">
      <div class="cfg-vis"><div class="cfg-svg">{type_svg(t)}</div><img id="cimg" alt="" hidden></div>
      <span class="mono" style="color:var(--grey)">Référence indicative</span>
      <div class="cfg-ref" id="cref">—</div>
      <a id="cfiche" class="cfg-fiche" hidden>Cette référence a sa fiche produit →</a>
      <div class="cfg-stats"><div><span id="cforce">—</span><small>Force théorique en sortie</small></div><div><span id="ckg">—</span><small>Charge équivalente</small></div></div>
      <button class="add-quote cfg-add" id="cadd" data-item=""></button>
      <p class="calc-note">Désignation à confirmer par nos techniciens selon les variantes (capteurs, fixations, options).</p>
    </div>
  </div>
</div></section>''' if cfg else ""
    return list_page(tc, prods, config)
    body = page_head(root, [("Catalogue", "catalogue.html"), (t["categorie"], cat_url(t["categorie"])), (t["nom"], "")], "", "", "").replace("<h1></h1>", "") + f'''
<section style="padding-top:2.4rem"><div class="wrap prod-hero">
  <div class="media gmedia reveal">{type_svg(t)}<span class="gnorm big">{e(t["norme"])}</span></div>
  <div class="pinfo">
    <span class="eyebrow">{e(t["categorie"])}</span>
    <h1>{e(t["nom"])}</h1>
    <p class="short" style="margin:.8rem 0 0">{e(t["description"].split(chr(10))[0])}</p>
    <dl class="keyspecs">{ks}</dl>
    <div class="acts">{'<a href="#configurateur" class="btn btn-primary">Configurer mon vérin ' + I_ARROW + '</a>' if cfg else ''}<a href="#references" class="btn btn-ghost">Voir les références ({len(pp)})</a></div>
  </div>
</div></section>
<section style="padding-top:0"><div class="wrap gamme-cols">
  <div><span class="eyebrow">Présentation</span>{"".join(f'<p class="gtext">{e(x)}</p>' for x in t["description"].split(chr(10)))}
    <h3 style="margin:2rem 0 1rem">Points forts</h3><ul class="svc-list" style="grid-template-columns:1fr">{adv}</ul></div>
  <div><span class="eyebrow">Forces théoriques à 6 bar</span><table class="specs" style="margin-top:1rem"><thead><tr><th>Diamètre</th><th>Force en sortie</th><th>Charge équivalente</th></tr></thead><tbody>{ftable}</tbody></table>
    <p class="calc-note" style="margin-top:.8rem">Calcul théorique F = p × S, sans pertes par frottement. Prévoir une marge de sécurité de 30 à 50 % pour le dimensionnement.</p></div>
</div></section>
{config}
<section id="references"><div class="wrap">
  <div class="sec-head"><div><span class="eyebrow">Références en ligne</span><h2>{e(t["nom"])} disponibles</h2></div></div>
  <div class="cat-grid">{refs}</div>
</div></section>
<section class="similar"><div class="wrap">
  <div class="sec-head"><div><span class="eyebrow">Par marque et série</span><h2 style="font-size:clamp(1.6rem,3vw,2.2rem)">Séries proposées</h2></div></div>
  <div class="sinfos">{series_info(sr)}</div>
  <div class="docs" style="margin-top:1.4rem">{docs_for(sr)}<a class="doc" href="{root}contact.html?objet={html.escape("Question technique : " + t["nom"]).replace(" ", "%20")}"><span class="di">@</span><span><b>Question technique</b><small>Réponse de nos techniciens sous 24 h</small></span></a></div>
</div></section>
{f'<section><div class="wrap"><div class="sec-head"><div><span class="eyebrow">{e(t["categorie"])}</span><h2 style="font-size:clamp(1.6rem,3vw,2.2rem)">Autres types</h2></div></div><div class="gcards two">{others}</div></div></section>' if others else ""}'''
    ld = {"@context": "https://schema.org", "@type": "ProductGroup", "name": t["nom"], "productGroupID": tc, "description": t["description"].split("\n")[0], "url": f"{DOMAIN}{type_url(tc)}"}
    return f'{t["nom"]} {t["norme"]} — HELP INDUSTRIE Abidjan', body, f'<script type="application/ld+json">{json.dumps(ld, ensure_ascii=False)}</script>'

def raccord_type_page(tc, prods):
    root = "../"; t = TYPES[tc]
    sr, _, pp = type_stats(tc, prods)
    FAM = [("Coudé fileté", "coudes-filetes", "Coudés filetés mâles", "Filetage vers tube à 90° : à visser sur un vérin, un distributeur ou une tuyauterie."),
           ("Union coudée", "unions-coudees", "Unions coudées", "Relient deux tubes de même diamètre à angle droit."),
           ("Douille coudée", "douilles-coudees", "Coudés à douille enfichable", "La douille s'emboîte directement dans un raccord instantané ; l'autre côté reçoit le tube."),
           ("Fileté mâle", "filetes", "Raccords filetés mâles", "Filetage vers tube : à visser sur un vérin, un distributeur ou une tuyauterie."),
           ("Union droit", "unions", "Unions droites", "Relient deux tubes de même diamètre."),
           ("Union réduit", "reductions", "Unions réduites", "Passent d'un diamètre de tube à un autre.")]
    thread_of = lambda p: re.sub(r"^Filetage mâle ", "", p.get("raccord_1", "")) if p.get("raccord_1", "").startswith("Filetage mâle") else ""
    def tval(x):
        m = re.match(r"[A-Z]*(\d+)/(\d+)", x); return int(m.group(1)) / int(m.group(2)) if m else 99
    threads = sorted({thread_of(p) for p in pp if thread_of(p)}, key=tval)
    tubes = sorted({int(x) for p in pp for x in re.findall(r"Ø (\d+)", p.get("raccord_1", "") + " " + p.get("raccord_2", ""))})
    marques = sorted({p["marque"] for p in pp})
    keyspecs = [("Marques", ", ".join(marques)), ("Filetages", ", ".join(threads)), ("Ø tube", " · ".join(map(str, tubes)) + " mm"),
                ("Familles", ", ".join(dict.fromkeys(f[2].split(" ")[0] for f in FAM if any(p.get("sous_type") == f[0] for p in pp)))), ("Montage", "Instantané, sans outil"), ("Références", f"{len(pp)} en ligne")]
    ks = "".join(f'<div><dt>{e(k)}</dt><dd>{e(v)}</dd></div>' for k, v in keyspecs if v)
    adv = "".join(f"<li>{e(a)}</li>" for a in re.split(r"\s*\|\s*", t["avantages"]) if a)
    def sortkey(p):
        r = p["reference"]; m = re.search(r"(\d+)/(\d+)-(\d+)", r)
        if m: return (p["marque"], int(m.group(1)) / int(m.group(2)), int(m.group(3)))
        n = [int(x) for x in re.findall(r"\d+", r)] + [0, 0]; return (p["marque"], n[0], n[1])
    tcards = ""; tables = ""
    for st, anchor, title, sub in FAM:
        items = sorted([p for p in pp if p.get("sous_type") == st], key=sortkey)
        if not items: continue
        tcards += f'<a class="tcard" href="#{anchor}"><span class="tc-vis">{rac_svg(st)}</span><b>{e(title)}</b><small>{e(sub)}</small><span class="more">{len(items)} références →</span></a>'
        rows = "".join(
            f'<tr data-th="{e(thread_of(p))}" data-mq="{e(p["marque"])}" data-tubes="{e(" ".join(re.findall(r"Ø (\d+)", p.get("raccord_1","") + " " + p.get("raccord_2",""))))}">'
            f'<td><a href="{root}produits/{p["slug"]}.html" class="sref">{e(p["reference"])}</a></td><td>{e(series_label(p))}</td>'
            f'<td>{e(p.get("raccord_1",""))}</td><td>{e(p.get("raccord_2",""))}</td>'
            f'<td>{e(p.get("code_article",""))}</td><td>{dispo_badge(p.get("disponibilite"))}</td>'
            f'<td><div class="tact">' + (f'<a href="{e(p["fiche_technique"])}" target="_blank" rel="noopener" class="mini">Fiche PDF</a>' if p.get("fiche_technique") else "")
            + f'<button class="add-quote" data-item="{e(p["nom"] + " — réf. " + p["reference"])}"></button></div></td></tr>' for p in items)
        tables += f'''<div class="rgroup" id="{anchor}"><div class="rg-head">{rac_svg(st)}<div><h3>{e(title)}</h3><p>{e(sub)}</p></div></div>
  <div class="scroll"><table class="specs sizetable"><thead><tr><th>Référence</th><th>Marque</th><th>Raccordement 1</th><th>Raccordement 2</th><th>N° article</th><th>Disponibilité</th><th></th></tr></thead><tbody>{rows}</tbody></table></div></div>'''
    mq_opts = '<option value="">Toutes</option>' + "".join(f'<option value="{e(m)}">{e(m)}</option>' for m in marques)
    thr_opts = '<option value="">Tous</option>' + "".join(f'<option value="{x}">{x}</option>' for x in threads)
    tube_opts = '<option value="">Tous</option>' + "".join(f'<option value="{x}">Ø {x} mm</option>' for x in tubes)
    others = "".join(type_card(o, prods, root) for o, ot in TYPES.items() if ot["categorie"] == t["categorie"] and o != tc)
    body = page_head(root, [("Catalogue", "catalogue.html"), (t["categorie"], cat_url(t["categorie"])), (t["nom"], "")], "", "", "").replace("<h1></h1>", "") + f"""
<section style="padding-top:2.4rem"><div class="wrap prod-hero">
  <div class="media gmedia reveal">{type_svg(t)}<span class="gnorm big">{e(t["norme"])}</span></div>
  <div class="pinfo">
    <span class="eyebrow">{e(t["categorie"])} · Instantanés</span>
    <h1>{e(t["nom"])}</h1>
    <p class="short" style="margin:.8rem 0 0">{e(t["description"].split(chr(10))[0])}</p>
    <dl class="keyspecs">{ks}</dl>
  </div>
</div></section>
<section style="padding-top:0"><div class="wrap"><div class="tcards">{tcards}</div></div></section>
<section style="padding-top:0" id="tailles"><div class="wrap">
  <div class="sec-head"><div><span class="eyebrow">Trouver mon raccord</span><h2>Filtrez par marque, filetage et tube.</h2></div><p class="lead">Le dernier nombre de la référence est en général le diamètre extérieur du tube : un raccord « 1/4-8 » se visse en 1/4 et reçoit un tube de Ø 8 mm.</p></div>
  <div class="rfilter"><div class="field"><label for="fmq">Marque</label><select id="fmq">{mq_opts}</select></div><div class="field"><label for="fth">Filetage</label><select id="fth">{thr_opts}</select></div><div class="field"><label for="ftu">Diamètre de tube</label><select id="ftu">{tube_opts}</select></div><span id="rcnt" class="rcnt"></span></div>
  {tables}
</div></section>
<section style="padding-top:0"><div class="wrap gamme-cols">
  <div><span class="eyebrow">Présentation</span>{"".join(f'<p class="gtext">{e(x)}</p>' for x in t["description"].split(chr(10)))}</div>
  <div><span class="eyebrow">Points forts</span><ul class="svc-list" style="grid-template-columns:1fr;margin-top:1rem">{adv}</ul></div>
</div></section>
<section class="similar"><div class="wrap">
  <div class="sec-head"><div><span class="eyebrow">Par marque et série</span><h2 style="font-size:clamp(1.6rem,3vw,2.2rem)">Séries proposées</h2></div></div>
  <div class="sinfos">{series_info(sr)}</div>
  <div class="docs" style="margin-top:1.4rem">{docs_for(sr)}<a class="doc" href="{root}contact.html?objet={html.escape("Question : " + t["nom"]).replace(" ", "%20")}"><span class="di">@</span><span><b>Une autre forme ?</b><small>Coudé, en T, taraudé… demandez-nous</small></span></a></div>
</div></section>
{f'<section><div class="wrap"><div class="sec-head"><div><span class="eyebrow">{e(t["categorie"])}</span><h2 style="font-size:clamp(1.6rem,3vw,2.2rem)">Autres types</h2></div></div><div class="gcards two">{others}</div></div></section>' if others else ""}"""
    ld = {"@context": "https://schema.org", "@type": "ProductGroup", "name": t["nom"], "productGroupID": tc, "description": t["description"].split("\n")[0], "url": f"{DOMAIN}{type_url(tc)}"}
    return f'{t["nom"]} instantanés — HELP INDUSTRIE Abidjan', body, f'<script type="application/ld+json">{json.dumps(ld, ensure_ascii=False)}</script>'

def product_page(p, root, similar):
    g = ser(p); tc = ptype(p); t = TYPES.get(tc)
    marque = p["marque"]; rac = bool(t) and t["kind"] == "raccord"; gen = bool(t) and t["kind"] == "generique"
    agree = any(b in marque.upper() for b in AGREES)
    img = link(p.get("image"), root, "images/produits")
    gal = [link(x, root, "images/produits") for x in re.split(r"\s*\|\s*", p.get("image", "")) if x.strip()]
    media = f'<img id="gmain" src="{e(img)}" alt="{e(p["nom"])}">' if img else f'<div class="ph">{prod_svg(p)}<div class="bigref">{e(p["reference"])}</div></div>'
    thumbs = "".join(f'<button class="gth{" on" if i == 0 else ""}{" sym" if "symbole" in u else ""}" data-src="{e(u)}" aria-label="Vue {i+1}"><img src="{e(u)}" alt="" loading="lazy"></button>' for i, u in enumerate(gal)) if len(gal) > 1 else ""
    item = f'{p["nom"]} — réf. {p["reference"]}'
    tl = f"{root}{type_url(tc)}" if t else f"{root}catalogue.html"
    sl = series_label(p)
    if p.get("description"): desc = p["description"]
    elif gen: desc = f"{p['description_courte']} Cette référence fait partie de la série {sl} ({t['nom'].lower()}). HELP INDUSTRIE{', distributeur agréé ' + marque + ' à Abidjan,' if agree else ''} vous conseille sur le choix, le montage et les pièces associées."
    elif rac: desc = f"{p['description_courte']} Ce raccord fait partie de la série {sl} : montage et démontage sans outil, pince de serrage en acier inoxydable, filetages revêtus d'étanchéité. HELP INDUSTRIE{', distributeur agréé ' + marque + ' à Abidjan,' if agree else ''} vous conseille sur les tubes et raccords adaptés à votre installation."
    else: desc = f"{p['description_courte']} Ce vérin de la série {sl} appartient à la famille des {t['nom'].lower() if t else 'vérins'}{' (' + t['norme'] + ')' if t else ''}. HELP INDUSTRIE{', distributeur agréé ' + marque + ' à Abidjan,' if agree else ''} vous conseille sur les fixations, capteurs et accessoires adaptés."
    sp = specs(p.get("caracteristiques"))
    sp_rows = [("Référence", p["reference"]), (f"N° d'article {marque}", p.get("code_article", "")), ("Marque", marque), ("Série", p.get("serie", "")), ("Type", t["nom"] if t else "")] + sp
    table = "".join(f"<tr><th>{e(k)}</th><td>{e(v)}</td></tr>" if k else f"<tr><td colspan=2>{e(v)}</td></tr>" for k, v in sp_rows if v)
    docs = []
    for key, lab, sub, ic in [("fiche_technique", "Fiche technique", "Document PDF " + marque, "PDF"), ("catalogue", f"Catalogue {sl}", "Document PDF", "CAT")]:
        u = link(p.get(key) or (g.get(key) if key != "fiche_technique" else ""), root, "docs")
        if u: docs.append(f'<a class="doc" href="{e(u)}" target="_blank" rel="noopener"><span class="di">{ic}</span><span><b>{lab}</b><small>{e(sub)}</small></span></a>')
    ask = f'{root}contact.html?domaine=Fiche&objet=' + html.escape(f"Merci de m'envoyer un document : {item}").replace(" ", "%20")
    docs.append(f'<a class="doc" href="{ask}"><span class="di">@</span><span><b>Demander un document</b><small>Plan, fiche, certificat… sous 24 h</small></span></a>')
    if gen:
        stats = "".join(f'<div class="pstat"><b>{e(v)}</b><small>{e(k)}</small></div>' for k, v in keyspecs_of(p, 3))
    elif rac:
        stats = "".join(f'<div class="pstat"><b>{e(v.replace("Filetage mâle ", "").replace("Douille enfichable ", "Douille "))}</b><small>Raccordement {i}</small></div>' for i, v in ((1, p.get("raccord_1", "")), (2, p.get("raccord_2", ""))) if v)
    else:
        stats = "".join(x for x in [f'<div class="pstat"><b>Ø {e(p["diametre"])}</b><small>mm piston</small></div>' if p.get("diametre") else "",
                                     f'<div class="pstat"><b>{e(p["course"])}</b><small>mm de course</small></div>' if p.get("course") else "",
                                     f'<div class="pstat"><b>{fmt(force6(p["diametre"]))} N</b><small>Force théorique à 6 bar</small></div>' if p.get("diametre", "").isdigit() else ""])
    fu = link(p.get("fiche_technique"), root, "docs")
    fiche_btn = f'<a class="pdl" href="{e(fu)}" target="_blank" rel="noopener"><span class="pdl-ic">PDF</span><span class="pdl-t"><b>Fiche technique</b><small>{e(p["reference"])} · document {e(marque)}</small></span><span class="pdl-go">Télécharger ↓</span></a>' if fu else ""
    sim = "".join(pcard(s, root) for s in similar)
    crumbs = [("Catalogue", "catalogue.html")] + ([(t["categorie"], cat_url(t["categorie"])), (t["nom"], type_url(tc))] if t else []) + [(p["reference"], "")]
    body = page_head(root, crumbs, "", "", "").replace("<h1></h1>", "") + f'''
<section style="padding-top:2.6rem"><div class="wrap prod-hero">
  <div><div class="media reveal"><span class="tagbrand">{e(marque)}</span>{media}</div>{f'<div class="gthumbs">{thumbs}</div>' if thumbs else ""}</div>
  <div class="pinfo">
    <a class="eyebrow" href="{tl}">{e(t["nom"]) if t else "Catalogue"} · {e(sl)}</a>
    <h1>{e(p["nom"]).replace("-", "‑")}</h1>
    <div class="refline"><span>Réf. {e(p["reference"])}</span>{f'<span>Art. {e(p["code_article"])}</span>' if p.get("code_article") else ""}{dispo_badge(p.get("disponibilite"))}</div>
    <p class="short">{e(p["description_courte"])}</p>
    {f'<div class="pstats">{stats}</div>' if stats else ""}
    {fiche_btn}
    <div class="acts"><button class="add-quote" data-item="{e(item)}"></button><a href="tel:{TEL1}" class="btn btn-ghost">{I_PHONE} Appeler</a></div>
    <div class="trust">
      {f'<div>{I_SHIELD}Distributeur agréé {e(marque)} à Abidjan</div>' if agree else f'<div>{I_SHIELD}Produit d&#39;origine fabricant</div>'}
      <div>{I_TRUCK}Retrait au comptoir de Treichville ou livraison</div>
      <div>{I_TOOL}{"Tubes et autres formes de raccords sur demande" if rac else "Accessoires et pièces associées sur demande" if gen else "Fixations, capteurs et accessoires sur demande"}</div>
    </div>
  </div>
</div></section>
<section style="padding-top:0"><div class="wrap">
  <div class="ptabs"><button class="on" data-p="t1">Présentation</button><button data-p="t2">Caractéristiques</button><button data-p="t3">Documents ({len(docs)})</button></div>
  <div class="ppanel on" id="t1">{"".join(f"<p>{e(x)}</p>" for x in desc.split(chr(10)) if x.strip())}{f'<p><a href="{tl}" style="color:var(--blue);font-weight:700">Voir tous les {e(t["nom"].lower())} →</a></p>' if t else ""}</div>
  <div class="ppanel" id="t2"><table class="specs">{table}</table><p class="calc-note" style="margin-top:.8rem">Données issues de la fiche technique du fabricant. Se référer au document officiel pour le dimensionnement.</p></div>
  <div class="ppanel" id="t3"><div class="docs">{"".join(docs)}</div></div>
</div></section>
{f'<section class="similar"><div class="wrap"><div class="sec-head"><div><span class="eyebrow">Même type</span><h2 style="font-size:clamp(1.6rem,3vw,2.2rem)">Autres {e(t["nom"].lower())}</h2></div><a href="{tl}" class="btn btn-ghost">Tous les {e(t["nom"].lower())} {I_ARROW}</a></div><div class="sim-grid">{sim}</div></div></section>' if sim and t else ''}'''
    ld = {"@context": "https://schema.org", "@type": "Product", "name": p["nom"], "sku": p["reference"], "mpn": p.get("code_article") or p["reference"], "brand": {"@type": "Brand", "name": marque},
          "category": f'{t["categorie"]} > {t["nom"]}' if t else "", "description": p["description_courte"], "url": f"{DOMAIN}produits/{p['slug']}.html"}
    if t: ld["isVariantOf"] = {"@type": "ProductGroup", "name": t["nom"], "url": f"{DOMAIN}{type_url(tc)}"}
    return f'{p["reference"]} — {p["nom"]} | {marque} | HELP INDUSTRIE Abidjan', body, f'<script type="application/ld+json">{json.dumps(ld, ensure_ascii=False)}</script>'

# ------------------------------------------------------------------ build
def main():
    for t in read_sheet("Types", "code"): TYPES[t["code"]] = t
    for g in load_gammes(): SERIES[g["code"]] = g
    for t in TYPES.values():
        if t["categorie"] not in [c for c, _ in CATS]: CATS.append((t["categorie"], slug_cat(t["categorie"])))
    prods = [p for p in load_products() if has_photo(p)]
    seen = {}
    for p in prods:
        for k in ["serie", "sous_type", "raccord_1", "raccord_2", "marque", "categorie", "famille", "description_courte", "disponibilite", "image", "gamme", "diametre", "course", "code_article"]: p.setdefault(k, "")
        s = slugify(p["reference"]); n = seen.get(s, 0); seen[s] = n + 1
        p["slug"] = s if n == 0 else f"{s}-{n+1}"
    ncat = lambda c: sum(1 for p in prods if TYPES.get(ptype(p), {}).get("categorie") == c)
    ntyp = lambda tc: sum(1 for p in prods if ptype(p) == tc)
    nav = []
    for c, _ in CATS:
        nav.append((c, cat_url(c), ncat(c)))
        nav += [("— " + t["nom"], type_url(tc), ntyp(tc)) for tc, t in TYPES.items() if t["categorie"] == c]

    for d in ["produits", "gammes", "types", "categories"]:
        shutil.rmtree(OUT / d, ignore_errors=True)
    for d in ["produits", "types", "categories", "docs", "images/produits"]: (OUT / d).mkdir(parents=True, exist_ok=True)

    W = lambda path, s: (OUT / path).write_text(s, encoding="utf-8")
    ld_org = '<script type="application/ld+json">' + json.dumps({"@context": "https://schema.org", "@type": "LocalBusiness", "name": "HELP INDUSTRIE", "url": DOMAIN, "email": MAIL, "telephone": TEL1_H, "foundingDate": "1999", "logo": DOMAIN + "assets/img/logo-blue.png",
        "address": {"@type": "PostalAddress", "streetAddress": ADDR, "postOfficeBoxNumber": "16 BP 326 Abidjan 16", "addressLocality": "Abidjan", "addressCountry": "CI"}}, ensure_ascii=False) + "</script>"
    W("index.html", layout("", "HELP INDUSTRIE — Pneumatique, Étanchéité, Électrique & Air comprimé à Abidjan",
        "Distributeur agréé FESTO, AIGNEP, ROTORK, COMEX, M&M, MEI et JORC à Abidjan depuis 1999. Vérins pneumatiques, raccords instantanés, étanchéité, électricité industrielle.",
        home(nav, len(prods)), "home", DOMAIN, ld_org, nav))
    W("services.html", layout("", "Nos métiers — HELP INDUSTRIE Abidjan", "Pneumatique, étanchéité, électrique et réseaux d'air comprimé : les expertises HELP INDUSTRIE à Abidjan.", services_page(), "services", DOMAIN + "services.html", "", nav))
    W("contact.html", layout("", "Contact & devis — HELP INDUSTRIE Abidjan", "Demandez un devis à HELP INDUSTRIE, 13 Rue des Selliers, Treichville, Abidjan.", contact_page(), "contact", DOMAIN + "contact.html", "", nav))
    W("catalogue.html", layout("", "Catalogue — vérins et raccords pneumatiques | HELP INDUSTRIE Abidjan", f"Vérins pneumatiques (compacts, normalisés, cylindriques) et raccords instantanés à Abidjan. {len(prods)} références, configurateur et devis.",
        catalogue_page(prods), "catalogue", DOMAIN + "catalogue.html", '<script src="assets/data/produits.js" defer></script>', nav).replace('<script src="assets/app.js">', '<script src="assets/app.js" defer>'))
    urls = ["", "catalogue.html", "services.html", "contact.html"]
    for c, _ in CATS:
        title, body = category_page(c, prods)
        W(cat_url(c), layout("../", title, f"{c} : tous les types et références disponibles chez HELP INDUSTRIE à Abidjan.", body, "catalogue", DOMAIN + cat_url(c), "", nav)); urls.append(cat_url(c))
    for tc, t in TYPES.items():
        title, body, ld = verin_type_page(tc, prods) if t["kind"] == "verin" else list_page(tc, prods)
        W(type_url(tc), layout("../", title, f'{t["nom"]} : {t["resume"]} Références, caractéristiques et devis chez HELP INDUSTRIE à Abidjan.', body, "catalogue", DOMAIN + type_url(tc), ld, nav)); urls.append(type_url(tc))
    for p in prods:
        same = [s for s in prods if s is not p and ptype(s) == ptype(p) and s.get("sous_type") == p.get("sous_type") and s.get("diametre") == p.get("diametre")]
        same += [s for s in prods if s is not p and s not in same and ptype(s) == ptype(p) and s.get("sous_type") == p.get("sous_type")]
        same = (same + [s for s in prods if s is not p and s not in same and ptype(s) == ptype(p)])[:4]
        title, body, ld = product_page(p, "../", same)
        W(f"produits/{p['slug']}.html", layout("../", title, f'{p["description_courte"]} Réf. {p["reference"]} — {p["marque"]}, chez HELP INDUSTRIE à Abidjan.', body, "catalogue", f"{DOMAIN}produits/{p['slug']}.html", ld, nav))
        urls.append(f"produits/{p['slug']}.html")
    data = [{"r": p["reference"], "n": p["nom"], "m": p["marque"], "sl": series_label(p), "g": TYPES.get(ptype(p), {}).get("nom", ""), "dm": p["diametre"], "co": p["course"], "d": p["description_courte"], "s": p.get("disponibilite", ""),
             "k": " ".join([p.get("mots_cles", ""), p.get("code_article", ""), p.get("sous_type", ""), TYPES.get(ptype(p), {}).get("categorie", "")]), "u": f"produits/{p['slug']}.html", "i": link(p.get("image"), "", "images/produits"),
             "ph": prod_svg(p)} for p in prods]
    W("assets/data/produits.js", "window.PRODUITS=" + json.dumps(data, ensure_ascii=False, separators=(",", ":")) + ";\nwindow.HI_PH=p=>p.ph||'';\n")
    today = datetime.date.today().isoformat()
    W("sitemap.xml", '<?xml version="1.0" encoding="UTF-8"?>\n<urlset xmlns="http://www.sitemaps.org/schemas/sitemap/0.9">\n' + "".join(f"  <url><loc>{DOMAIN}{u}</loc><lastmod>{today}</lastmod></url>\n" for u in urls) + "</urlset>\n")
    W("robots.txt", f"User-agent: *\nAllow: /\nSitemap: {DOMAIN}sitemap.xml\n")
    print(f"OK — {len(CATS)} catégories, {len(TYPES)} types, {len(prods)} références, {len(urls)} pages")

if __name__ == "__main__":
    main()
