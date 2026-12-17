"""Ajoute les vérins FESTO standard (ADN, DSBC, DSNU) depuis l'archive extraite.
Usage : python3 add_verins.py <dossier extrait (data.json, img/, pdf/)> <repo>"""
import json, re, sys, unicodedata, math
from pathlib import Path
import openpyxl
from PIL import Image, ImageDraw

SRC, REPO = Path(sys.argv[1]), Path(sys.argv[2])
data = json.load(open(SRC / "data.json"))
OUT_IMG = REPO / "docs/images/produits"; OUT_DOC = REPO / "docs/docs"

def slugify(s):
    s = unicodedata.normalize("NFKD", s).encode("ascii", "ignore").decode().lower()
    return re.sub(r"[^a-z0-9]+", "-", s).strip("-")

AM = {"P": "élastique aux deux extrémités", "PPS": "pneumatique auto-réglable", "PPSA": "pneumatique auto-réglable",
      "PPV": "pneumatique réglable aux deux extrémités", "PPVA": "pneumatique réglable aux deux extrémités"}
INFO = {"ADN": ("Vérin compact", "ISO 21287", "basé sur ISO 21287"), "DSBC": ("Vérin normalisé", "ISO 15552", "ISO 15552"), "DSNU": ("Vérin cylindrique", "ISO 6432", "ISO 6432")}
fr = lambda n: f"{n:,}".replace(",", " ")

def parse(oc):
    p = oc.split("-"); ser = p[0]
    try: d, s = int(p[1]), int(p[2])
    except Exception: return None
    rest = p[3:]
    tige = "filetage femelle" if "I" in rest[:1] else "filetage mâle"
    am = next((AM[x] for x in rest if x in AM), "")
    d3 = "D3" in rest
    return ser, d, s, tige, am, d3

import numpy as np
def webp(src, dst):
    im = Image.open(src).convert("RGB"); im.thumbnail((800, 800))
    a = np.asarray(im).astype(np.int16)
    alpha = np.where((a.min(axis=2) > 246), 0, 255).astype(np.uint8)
    out = Image.fromarray(np.dstack([a.astype(np.uint8), alpha]), "RGBA")
    out.save(dst, "WEBP", quality=82, method=2)

wb = openpyxl.load_workbook(REPO / "source/produits.xlsx")
ws = wb["Produits"]; H = [c.value for c in ws[1]]
existing = {str(ws.cell(r, 1).value) for r in range(2, ws.max_row + 1)}
done_img = {}
added = 0
for code, x in sorted(data.items(), key=lambda kv: kv[1]["oc"]):
    oc = x["oc"].strip()
    if oc in existing: continue
    pr = parse(oc)
    if not pr: continue
    ser, d, s, tige, am, d3 = pr
    pdf = SRC / "pdf" / f"fiche-{code}.pdf"
    m = re.search(r"catalog/(\d+)_", x.get("img") or "")
    src = SRC / "img" / f"{m.group(1)}.jpg" if m else None
    if not (src and src.exists()): continue          # pas de photo = pas sur le site
    slug = slugify(oc)
    name = f"verin-{m.group(1)}.webp"
    if name not in done_img:
        webp(src, OUT_IMG / name); done_img[name] = 1
    fiche = ""
    if pdf.exists():
        fiche = f"fiche-technique-{slug}.pdf"; (OUT_DOC / fiche).write_bytes(pdf.read_bytes())
    lib, norme, norme_txt = INFO[ser]
    F = round(0.6 * math.pi * d * d / 4)  # 6 bar = 0,6 N/mm²
    sp = [("Diamètre du piston", f"{d} mm"), ("Course", f"{s} mm"), ("Fonctionnement", "double effet"), ("Amortissement", am),
          ("Extrémité de tige", tige), ("Norme", norme_txt), ("Force théorique à 6 bar (sortie)", f"{fr(F)} N")]
    if d3: sp.insert(5, ("Détection", "rainures pour capteurs sur 3 faces"))
    short = f"Vérin {norme} Ø{d} mm, course {s} mm" + (f", amortissement {am.replace(' aux deux extrémités', '')}" if am else "") + (", rainures capteurs sur 3 faces" if d3 else "") + (", tige à filetage femelle" if tige == "filetage femelle" else "") + "."
    row = dict(reference=oc, nom=f"{lib} {ser} Ø{d} course {s}", marque="FESTO", gamme=ser, serie=ser, diametre=d, course=s,
               categorie="Pneumatique", famille="Vérins", description_courte=short,
               caracteristiques=" | ".join(f"{k}: {v}" for k, v in sp if v), fiche_technique=fiche, image=name,
               disponibilite="Sur demande", mots_cles=f"vérin {ser} {code}", code_article=code)
    ws.append([row.get(h) for h in H]); existing.add(oc); added += 1
wb.save(REPO / "source/produits.xlsx")
print("vérins ajoutés :", added)
