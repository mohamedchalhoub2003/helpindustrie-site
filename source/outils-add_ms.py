"""Ajoute au fichier produits.xlsx les références FESTO récupérées (festo-data.json).

Usage : python3 add_festo.py <festo-data.json> <dossier images extraites> <dossier pdf> <repo>
"""
import json, re, sys, os, unicodedata
from pathlib import Path
import openpyxl
from PIL import Image

data = json.load(open(sys.argv[1]))
IMGDIR, PDFDIR, REPO = Path(sys.argv[2]), Path(sys.argv[3]), Path(sys.argv[4])
import numpy as np
OUT_IMG = REPO / "docs/images/produits"; OUT_DOC = REPO / "docs/docs"
match = {}

def slugify(s):
    s = unicodedata.normalize("NFKD", s).encode("ascii", "ignore").decode().lower()
    return re.sub(r"[^a-z0-9]+", "-", s).strip("-")

def series_of(oc):
    if re.match(r"VMPA(1|14|2)-M1", oc): return "VMPA"
    if oc.startswith(("VMPA", "VMPAL")): return "VMPA-ACC"
    if oc.startswith("ZK"): return "ZK"
    if oc.startswith("ZRS"): return "ZRS"
    return re.split(r"[-\s]", oc)[0].replace("ZVA", "ZVA")

PRIO = ["Fonction de distributeur", "Fonction de vanne", "Raccord de travail pneumatique", "Raccord pneumatique 1", "Raccord pneumatique", "Raccord de vanne",
        "Tension de service", "Plage de tension de service CC", "Diamètre nominal DN", "Plage de réglage de pression", "Débit nominal normal (normalisé selon DIN 1343)",
        "Débit Kv", "Pression de service", "Pression nominale de vanne PN", "Diamètre nominal de la buse Laval", "Raccord de vide", "Volume d'aspiration max. par rapport à l'atmosphère",
        "Portée de signal d’une entrée analogique", "Mode d'actionnement", "Taille du distributeur", "Taille", "Diamètre nominal", "Fluide de service", "Fluide", "Température du fluide",
        "Température ambiante", "Matériau du boîtier", "Mode de fixation", "Degré de protection", "Poids du produit"]
SKIP = {"Symbole", "Conformité PWIS", "Note sur le matériau", "Certification", "Résistance aux vibrations", "Résistance aux chocs", "Aptitude aux salles blanches, mesurée selon ISO 14644-14",
        "Remarque sur le fluide d'exploitation/commande", "Protection contre l'explosion", "Classe de protection anticorrosion CRC", "Marquage CE (voir déclaration de conformité)",
        "Marquage UKCA (voir déclaration de conformité)", "Homologation", "Remarque sur le matériau", "Pression de service MPa", "Pression de pilotage MPa"}

def fmt_val(k, v):
    v = v.replace("-0.9, 10 bar", "-0,9 à 10 bar")
    m = re.match(r"^(-?[\d.]+), (-?[\d.]+) (.+)$", v)
    if m: v = f"{m.group(1)} à {m.group(2)} {m.group(3)}"
    return v.replace(".", ",") if re.match(r"^-?[\d.]+( à -?[\d.]+)? [^\d]", v) else v

def specs(f):
    seen, out = set(), []
    d = {}
    for k, v in f:
        k = k.replace("\xa0", " "); v = v.replace("\xa0", " ")
        if k.startswith("Marquage") or k.startswith("Référence matériau") or k.startswith("Impulsion de test"): continue
        if k in SKIP or "MPa" in v and "bar" not in v and k.startswith("Pression"): continue
        d.setdefault(k, v)
    for k in PRIO:
        if k in d and k not in seen: out.append((k, fmt_val(k, d[k]))); seen.add(k)
    for k, v in d.items():
        if len(out) >= 12: break
        if k not in seen and len(v) < 70: out.append((k, fmt_val(k, v))); seen.add(k)
    return out[:12]

def feat(f, *names):
    for n in names:
        for k, v in f:
            if k.replace("\xa0", " ") == n: return v.replace("\xa0", " ")
    return ""

NAME_FIX = {"Soupape à tête inclinée": "Vanne à siège incliné", "Vanne à boisseau spherique": "Vanne à boisseau sphérique", "Electrodistributeur": "Électrodistributeur",
            "Câble de raccordement|conduite de raccordement": "Câble de raccordement", "Pilote": "Distributeur pilote"}

def is_symbol(p):
    im = Image.open(p).convert("L"); im.thumbnail((400, 400)); h = im.histogram(); n = sum(h)
    nw = sum(h[:230]) / n; dark = sum(h[:90]) / max(1, sum(h[:230]))
    return nw < 0.22 and dark > 0.40

def webp(src, dst, symbol):
    im = Image.open(src).convert("RGB")
    if not symbol:
        from PIL import ImageDraw
        im = im.convert("RGBA"); w, h = im.size
        for xy in [(0, 0), (w - 1, 0), (0, h - 1), (w - 1, h - 1)]:
            ImageDraw.floodfill(im, xy, (255, 255, 255, 0), thresh=10)
    im.thumbnail((1000, 1000)); im.save(dst, "WEBP", quality=86)


def ms_type(oc):
    if oc.startswith("MSB"): return "TUT"
    tok = oc.split("-")[1] if "-" in oc else ""
    tok = tok.split(":")[0]
    if tok == "LFR": return "TFR"
    if tok in ("LR", "LRB", "LRP", "LRPB"): return "TLR"
    if tok in ("LF", "LFM", "LFX", "LWS"): return "TLF"
    if tok == "LOE": return "TLO"
    if tok in ("EM", "EM1", "EE", "EDE", "SV"): return "TVM"
    if tok in ("DL", "DE", "FRM"): return "TBR"
    if tok.startswith("LDM"): return "TSE"
    return "TAC"

def fast_webp(src, dst, symbol):
    im = Image.open(src).convert("RGB"); im.thumbnail((900, 900))
    if symbol: im.save(dst, "WEBP", quality=84); return
    a = np.asarray(im)
    alpha = np.where(a.min(axis=2) > 246, 0, 255).astype(np.uint8)
    Image.fromarray(np.dstack([a, alpha]), "RGBA").save(dst, "WEBP", quality=82, method=2)

wb = openpyxl.load_workbook(REPO / "source/produits.xlsx")
ws = wb["Produits"]; H = [c.value for c in ws[1]]
existing = {str(ws.cell(r, 1).value) for r in range(2, ws.max_row + 1)}
conv = {}
added = 0
for code, d in sorted(data.items(), key=lambda kv: kv[1]["oc"]):
    oc = d["oc"].strip()
    if oc in existing: continue
    size = re.match(r"MSB?(\d+)", oc).group(1); gam = "MS" + size
    f = d.get("f", [])
    nom0 = NAME_FIX.get(d.get("n", ""), d.get("n", "")).split("|")[0]
    port = feat(f, "Raccord pneumatique 1", "Raccord pneumatique", "Raccord pneumatique 1 / 2", "Raccord de travail pneumatique")
    if len(port) > 12: port = ""
    nom = " ".join(x for x in [nom0, gam, port] if x)
    slug = slugify(oc)
    ids = [i for i in (d.get("g") or []) if (IMGDIR / f"{i}.jpg").exists()]
    if d.get("main") and d["main"] not in ids and (IMGDIR / f"{d['main']}.jpg").exists(): ids.insert(0, d["main"])
    imgs = []
    for iid in ids[:4]:
        if iid not in conv:
            sym = is_symbol(IMGDIR / f"{iid}.jpg")
            name = f"ms-{iid}{'-symbole' if sym else ''}.webp"
            fast_webp(IMGDIR / f"{iid}.jpg", OUT_IMG / name, sym); conv[iid] = name
        imgs.append(conv[iid])
    imgs = [x for x in imgs if "symbole" not in x] + [x for x in imgs if "symbole" in x]
    if not any("symbole" not in x for x in imgs): continue      # pas de vraie photo : pas sur le site
    pdf = PDFDIR / f"fiche-{code}.pdf"; fiche = ""
    if pdf.exists():
        fiche = f"fiche-technique-{slug}.pdf"; (OUT_DOC / fiche).write_bytes(pdf.read_bytes())
    sp = specs(f)
    short = f"{nom0} de la série MS, taille {size}" + (f", raccord {port}" if port else "") + "."
    row = dict(reference=oc, nom=nom, marque="FESTO", gamme=gam, serie=gam, description_courte=short,
               description=short + ("\n" + " ".join(a.rstrip(".") + "." for a in d.get("adv", [])) if d.get("adv") else ""),
               caracteristiques=" | ".join(f"{k}: {v}" for k, v in sp), fiche_technique=fiche, image=" | ".join(imgs),
               disponibilite="Sur demande", code_article=code, mots_cles=f"MS{size} {d.get('cat','')} traitement air", type_produit=ms_type(oc))
    ws.append([row.get(h) for h in H]); existing.add(oc); added += 1
wb.save(REPO / "source/produits.xlsx")
print("ajoutées :", added)
