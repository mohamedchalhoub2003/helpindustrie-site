from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.worksheet.datavalidation import DataValidation
old = load_workbook("produits.xlsx")["Produits"]
old_rows = list(old.iter_rows(values_only=True))

HEAD = Font(name="Arial", bold=True, color="FFFFFF"); FILL = PatternFill("solid", fgColor="2FA2DB")
def sheet(wb, title, cols, rows, widths, wrap=()):
    ws = wb.create_sheet(title); ws.append(cols)
    for c in ws[1]: c.font = HEAD; c.fill = FILL
    for r in rows: ws.append([r.get(k, "") if isinstance(r, dict) else v for k, v in (zip(cols, r) if not isinstance(r, dict) else [(k, None) for k in cols])])
    for row in ws.iter_rows(min_row=2):
        for c in row: c.font = Font(name="Arial", size=10); c.alignment = Alignment(vertical="top", wrap_text=ws.cell(1, c.column).value in wrap)
    for i, w in enumerate(widths): ws.column_dimensions[ws.cell(1, i+1).column_letter].width = w
    ws.freeze_panes = "B2"; return ws

GC = ["code","nom","marque","sous_titre","norme","description","diametres","course","pression","temperature","amortissements","options","avantages","applications","modele_reference","catalogue","lien_fabricant","image"]
G = [
 dict(code="ADN", nom="Vérin compact ADN", marque="FESTO", sous_titre="Vérin compact double effet", norme="ISO 21287",
  description="Le vérin compact ADN offre une course utile maximale pour un encombrement en longueur minimal. Double effet, il est conforme ou basé sur la norme ISO 21287 selon le diamètre et se décline en un très grand nombre de variantes.\nC'est la solution idéale lorsque la place manque : bridage, éjection, poussée, petites manutentions et intégration dans des machines compactes.",
  diametres="12,16,20,25,32,40,50,63,80,100,125", course="1 à 500 mm", pression="Jusqu'à 10 bar (pression mini selon diamètre)", temperature="-20 à +80 °C",
  amortissements="P: Amortissement élastique aux deux extrémités | PPS: Amortissement pneumatique auto-réglable",
  options="A: Tige avec filetage mâle | I: Tige avec filetage femelle",
  avantages="Encombrement très réduit en longueur | Fixation par trous traversants, taraudages ou accessoires | Détection de position par capteur de proximité | Grand choix de variantes (tige traversante, anti-rotation, réglage de course…)",
  applications="Bridage | Éjection | Poussée | Machines compactes", modele_reference="ADN-{d}-{s}-{opt}-{amort}-A",
  catalogue="https://www.festo.com/media/catalog/203981_documentation.pdf", lien_fabricant="https://www.festo.com/adn"),
 dict(code="DSBC", nom="Vérin normalisé DSBC", marque="FESTO", sous_titre="Vérin normalisé double effet à tube profilé", norme="ISO 15552",
  description="Le DSBC est le vérin normalisé de référence selon ISO 15552, la norme qui remplace les anciennes ISO 6431, VDMA 24562 et NF E 49 003.1 : il est donc interchangeable avec la plupart des vérins normalisés du marché.\nSon tube profilé en aluminium anodisé intègre des rainures pour capteurs de position, et sa tige est en acier fortement allié.",
  diametres="32,40,50,63,80,100,125", course="1 à 2 800 mm", pression="0,4 à 12 bar (0,2 à 10 bar en Ø125)", temperature="-20 à +80 °C",
  amortissements="PPV: Amortissement pneumatique réglable aux deux extrémités | PPS: Amortissement pneumatique auto-réglable | P: Amortissement élastique aux deux extrémités",
  options="",
  avantages="Interchangeable : dimensions normalisées ISO 15552 | Courses jusqu'à 2 800 mm | Rainures pour capteurs (option D3 : sur 3 faces) | Tube profilé aluminium anodisé, tige acier fortement allié",
  applications="Machines spéciales | Process | Manutention | Automatisation de vannes", modele_reference="DSBC-{d}-{s}-{amort}A-N3",
  catalogue="https://www.festo.com/media/catalog/202904_documentation.pdf", lien_fabricant="https://www.festo.com/dsbc"),
 dict(code="DSNU", nom="Vérin rond DSNU", marque="FESTO", sous_titre="Vérin rond double effet", norme="ISO 6432",
  description="Le vérin rond DSNU est robuste, léger et économique. Sa version de base est conforme à la norme ISO 6432 (Ø8 à 25 mm), les autres diamètres et variantes étant basés sur cette norme.\nTige en acier inoxydable avec filetage mâle et femelle, bon comportement en fonctionnement et longue durée de vie.",
  diametres="8,10,12,16,20,25,32,40,50,63", course="1 à 500 mm (plus long sur demande)", pression="1 à 10 bar (1,5 à 10 bar en Ø8)", temperature="",
  amortissements="P: Amortissement élastique aux deux extrémités | PPV: Amortissement pneumatique réglable | PPS: Amortissement pneumatique auto-réglable",
  options="",
  avantages="Tige en acier inoxydable | Filetage mâle et femelle sur la tige | Très large gamme d'accessoires de fixation | Variantes : alimentation axiale, anti-rotation, montage direct…",
  applications="Petites manutentions | Agroalimentaire | Emballage | Portes et trappes", modele_reference="DSNU-{d}-{s}-{amort}-A",
  catalogue="https://www.festo.com/media/catalog/202923_documentation.pdf", lien_fabricant="https://www.festo.com/dsnu"),
]
PC = ["reference","nom","marque","gamme","diametre","course","categorie","famille","description_courte","description","caracteristiques","fiche_technique","catalogue","lien_fabricant","image","disponibilite","mots_cles","code_article"]
DS = lambda pn: f"https://www.festo.com/gb/en/a/download-document/datasheet/{pn}"
def p(ref, pn, g, d, s, nom, court, carac):
    return dict(reference=ref, nom=nom, marque="FESTO", gamme=g, diametre=d, course=s, categorie="Pneumatique", famille="Vérins",
                description_courte=court, caracteristiques=carac, fiche_technique=DS(pn), disponibilite="Sur demande", code_article=pn, mots_cles=f"vérin {g} {pn}")
P = [
 p("DSBC-50-20-D3-PPVA-N3","3659467","DSBC",50,20,"Vérin normalisé DSBC Ø50 course 20","Vérin ISO 15552 Ø50 mm, course 20 mm, amortissement pneumatique réglable, rainures capteurs sur 3 faces.",
   "Diamètre du piston: 50 mm | Course: 20 mm | Filetage de tige: M16x1,5 | Amortissement: pneumatique réglable aux deux extrémités | Force théorique à 6 bar (sortie): 1 178 N | Force théorique à 6 bar (rentrée): 990 N | Température ambiante: -20 à +80 °C | Poids: 1 372 g"),
 p("DSBC-40-500-D3-PPVA-N3","8165584","DSBC",40,500,"Vérin normalisé DSBC Ø40 course 500","Vérin ISO 15552 Ø40 mm, course 500 mm, amortissement pneumatique réglable, rainures capteurs sur 3 faces.",
   "Diamètre du piston: 40 mm | Course: 500 mm | Filetage de tige: M12x1,25 | Amortissement: pneumatique réglable aux deux extrémités"),
 p("DSBC-80-250-PPSA-N3","1383374","DSBC",80,250,"Vérin normalisé DSBC Ø80 course 250","Vérin ISO 15552 Ø80 mm, course 250 mm, amortissement pneumatique auto-réglable.",
   "Diamètre du piston: 80 mm | Course: 250 mm | Filetage de tige: M20x1,5 | Amortissement: pneumatique auto-réglable | Norme: ISO 15552"),
 p("DSBC-125-500-D3-PPSA-N3","8165681","DSBC",125,500,"Vérin normalisé DSBC Ø125 course 500","Vérin ISO 15552 Ø125 mm, course 500 mm, amortissement pneumatique auto-réglable, rainures capteurs sur 3 faces.",
   "Diamètre du piston: 125 mm | Course: 500 mm | Filetage de tige: M27x2 | Amortissement: pneumatique auto-réglable"),
 p("ADN-12-35-A-P-A","8178327","ADN",12,35,"Vérin compact ADN Ø12 course 35","Vérin compact double effet Ø12 mm, course 35 mm, tige filetage mâle, amortissement élastique.",
   "Diamètre du piston: 12 mm | Course: 35 mm | Filetage de tige: M5 (mâle) | Amortissement: élastique aux deux extrémités | Norme: basé sur ISO 21287 | Température ambiante: -20 à +80 °C | Force théorique à 6 bar (rentrée): 51 N"),
 p("ADN-32-35-A-PPS-A","8179021","ADN",32,35,"Vérin compact ADN Ø32 course 35","Vérin compact double effet Ø32 mm, course 35 mm, tige filetage mâle, amortissement pneumatique auto-réglable.",
   "Diamètre du piston: 32 mm | Course: 35 mm | Filetage de tige: M10x1,25 | Amortissement: pneumatique auto-réglable | Force théorique à 6 bar (sortie): 483 N | Force théorique à 6 bar (rentrée): 415 N | Poids: 375 g"),
 p("ADN-32-70-A-PPS-A","8179022","ADN",32,70,"Vérin compact ADN Ø32 course 70","Vérin compact double effet Ø32 mm, course 70 mm, tige filetage mâle, amortissement pneumatique auto-réglable.",
   "Diamètre du piston: 32 mm | Course: 70 mm | Filetage de tige: M10x1,25 | Amortissement: pneumatique auto-réglable | Force théorique à 6 bar (sortie): 483 N | Force théorique à 6 bar (rentrée): 415 N | Poids: 478 g"),
 p("ADN-100-25-I-P-A","536387","ADN",100,25,"Vérin compact ADN Ø100 course 25","Vérin compact double effet Ø100 mm, course 25 mm, tige filetage femelle, amortissement élastique.",
   "Diamètre du piston: 100 mm | Course: 25 mm | Filetage de tige: M12 (femelle) | Amortissement: élastique aux deux extrémités | Force théorique à 6 bar (sortie): 4 712 N | Force théorique à 6 bar (rentrée): 4 524 N | Raccord pneumatique: G1/8 | Température ambiante: -20 à +80 °C | Poids: 1 834 g"),
 p("DSNU-63-200-PPV-A","196057","DSNU",63,200,"Vérin rond DSNU Ø63 course 200","Vérin rond double effet Ø63 mm, course 200 mm, amortissement pneumatique réglable.",
   "Diamètre du piston: 63 mm | Course: 200 mm | Filetage de tige: M16x1,5 | Amortissement: pneumatique réglable aux deux extrémités | Force théorique à 6 bar (sortie): 1 870 N"),
]
wb = Workbook(); wb.remove(wb.active)
sheet(wb, "Gammes", GC, G, [10,24,10,30,12,60,30,22,30,16,50,36,60,36,28,40,28,16], ("description","amortissements","avantages","options"))
ws = sheet(wb, "Produits", PC, P, [26,34,10,9,9,9,13,10,50,40,60,40,30,26,20,14,24,12], ("description_courte","caracteristiques"))
dv = DataValidation(type="list", formula1='"En stock,Sur commande,Sur demande"', allow_blank=True); ws.add_data_validation(dv); dv.add("P2:P5000")
dv2 = DataValidation(type="list", formula1='"ADN,DSBC,DSNU"', allow_blank=True); ws.add_data_validation(dv2); dv2.add("D2:D5000")
att = wb.create_sheet("En attente")
for r in old_rows: att.append(r)
for c in att[1]: c.font = HEAD; c.fill = FILL
att["A1"].parent.sheet_properties.tabColor = "AAAAAA"
g = wb.create_sheet("Mode d'emploi")
rows = [("Onglet / colonne","Rôle"),
("Gammes","Une ligne par TYPE de vérin (ADN, DSBC, DSNU…). Chaque ligne crée une page de gamme avec configurateur."),
("Produits","Une ligne par RÉFÉRENCE exacte. Chaque ligne crée une page produit. La colonne « gamme » la rattache à sa gamme."),
("En attente","Les autres produits de l'ancien site, mis de côté : ils ne sont pas publiés pour l'instant."),
("",""),
("reference","Désignation exacte, ex. DSBC-50-100-PPVA-N3"),
("code_article","N° d'article fabricant (ex. FESTO 1376659). Sert à la recherche."),
("gamme","ADN, DSBC ou DSNU (liste déroulante)"),
("diametre / course","En mm, chiffres seuls. Servent aux filtres du catalogue."),
("caracteristiques","Format : Nom: valeur | Nom: valeur"),
("fiche_technique","Lien PDF ou nom de fichier placé dans site/docs/"),
("image","Nom de fichier placé dans site/images/produits/ (ex. dsbc-50-100.jpg) ou lien"),
("disponibilite","En stock / Sur commande / Sur demande")]
for r in rows: g.append(r)
for c in g[1]: c.font = HEAD; c.fill = FILL
g.column_dimensions["A"].width = 22; g.column_dimensions["B"].width = 100
wb.move_sheet("Mode d'emploi", offset=-3)
wb.save("produits.xlsx"); print("ok", len(G), len(P))
