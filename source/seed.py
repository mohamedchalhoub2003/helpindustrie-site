# Première base produits, issue de l'ancien site helpindustrie.com
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation

COLS=["reference","nom","marque","categorie","famille","description_courte","description","caracteristiques","fiche_technique","catalogue","lien_fabricant","image","disponibilite","mots_cles"]
P=[]
def add(ref,nom,marque,cat,fam,court,carac="",fiche="",catal="",lien="",mots=""):
    P.append(dict(reference=ref,nom=nom,marque=marque,categorie=cat,famille=fam,description_courte=court,description="",caracteristiques=carac,fiche_technique=fiche,catalogue=catal,lien_fabricant=lien,image="",disponibilite="Sur demande",mots_cles=mots))

V,PN="Vérins & actionneurs","Pneumatique"
add("ADN","Vérin compact double effet ADN","FESTO",PN,V,"Vérin compact double effet selon ISO 21287, encombrement réduit.","Diamètre de piston: 12 à 125 mm | Course: 1 à 500 mm | Fonctionnement: double effet","","","","vérin compact")
add("DSBC","Vérin normalisé DSBC","FESTO",PN,V,"Vérin standard universel selon ISO 15552.","Diamètre de piston: 32 à 125 mm | Course: 1 à 2 800 mm","","","","vérin ISO 15552 normalisé")
add("DSNU","Vérin rond DSNU","FESTO",PN,V,"Vérin rond selon ISO 6432, robuste et polyvalent.","Diamètre de piston: 8 à 63 mm | Course: 1 à 500 mm","","","","vérin rond ISO 6432")
add("ADVC-AEVC","Vérin compact à course courte ADVC / AEVC","FESTO",PN,V,"Vérin compact extra-plat à course courte.","Diamètre de piston: 4 à 100 mm","","","","vérin course courte")
add("DSBC-C","Vérin normalisé avec unité de blocage DSBC-C","FESTO",PN,V,"Vérin standard équipé d'une unité de blocage de tige.","Diamètre de piston: 32 à 125 mm","","","","vérin blocage")
add("DSNU-KP","Vérin rond avec unité de blocage DSNU-KP","FESTO",PN,V,"Vérin rond équipé d'une unité de blocage de tige.","Diamètre de piston: 8 à 63 mm","","","","vérin blocage")
add("DGC-K","Entraînement linéaire DGC-K","FESTO",PN,V,"Entraînement linéaire sans tige, interchangeable avec DGP.","Diamètre de piston: 18 à 80 mm","","","","sans tige linéaire")
add("DGC","Entraînement linéaire avec guidage DGC","FESTO",PN,V,"Entraînement linéaire sans tige avec options de guidage.","Diamètre de piston: 8 à 63 mm","","","","sans tige linéaire guidage")
add("DFM","Vérin guidé DFM","FESTO",PN,V,"Vérin à guidage intégré pour charges et couples importants.","Diamètre de piston: 6 à 100 mm","","","","vérin guidé")
add("DRVS","Actionneur semi-rotatif DRVS","FESTO",PN,V,"Actionneur oscillant compact.","Taille: 6 à 40 mm","","","","rotatif oscillant")
add("DRRD","Actionneur rotatif DRRD","FESTO",PN,V,"Module rotatif à double piston.","Taille: 8 à 63 mm | Angle de rotation: 0 à 180°","","","","rotatif")
add("DFPD","Actionneur quart de tour DFPD","FESTO",PN,V,"Actionneur rotatif pour l'industrie de process (vannes).","Couple: 10 à 2 300 Nm","","","","quart de tour vanne process")
add("DGSL","Mini-chariot DGSL","FESTO",PN,V,"Mini-chariot de précision pour manipulation et assemblage.","Version: métrique","","","","chariot guidage")
add("DYSS-DYEF","Amortisseurs DYSS / DYEF","FESTO",PN,"Fixations & accessoires","Amortisseurs et éléments d'amortissement pour fins de course.","","","","","amortisseur butée")
add("DARQ","Kits de montage DARQ","FESTO",PN,"Fixations & accessoires","Kits de montage pour actionneurs.","","","","","fixation montage")
add("HZS-CRH","Pattes de fixation (HZS…CRH)","FESTO",PN,"Fixations & accessoires","Pattes de fixation pour vérins.","","","","","patte fixation vérin")
add("TBH-CRFBN","Fixations par flasque (TBH…CRFBN)","FESTO",PN,"Fixations & accessoires","Brides et flasques de fixation pour vérins.","","","","","flasque bride")
add("ZNCF-WBN","Fixations orientables (ZNCF, WBN, DAMT, CRZNG)","FESTO",PN,"Fixations & accessoires","Fixations oscillantes et tourillons pour vérins.","","","","","tourillon chape")
add("VUVS","Distributeurs robustes VUVS","FESTO",PN,"Distributeurs & électrovannes","Distributeurs robustes et terminaux de distributeurs.","","","","https://www.festo.com/cms/en-us_us/53943.htm","distributeur électrodistributeur")
add("AIS","Système moteur pas-à-pas AiS","AUTONICS","Électrique","Motion & entraînements","Système moteur pas-à-pas 2 phases en boucle fermée.","","","","https://www.autonics.com/series/3000398","moteur pas à pas")
A="Air comprimé"
add("COMEX-ECH","Soupapes d'échappement rapide","COMEX",A,"Traitement de l'air","Soupapes d'échappement rapide pour accélérer les cycles.","","","","","échappement rapide")
add("COMEX-PRESSO","Pressostats pour compresseurs","COMEX",A,"Traitement de l'air","Pressostats de commande pour compresseurs.","","","","","pressostat compresseur")
add("161-2A","Réducteur de pression 161/2A","COMEX",A,"Traitement de l'air","Réducteur de pression 1/2\" avec filtre et manomètre.","Raccordement: 1/2\"","","","","régulateur détendeur")
add("161-1A","Réducteur de pression 161/1A","COMEX",A,"Traitement de l'air","Réducteur de pression avec filtre et manomètre.","","","","","régulateur détendeur")
add("151-4A","Réducteur de pression 151/4A","COMEX",A,"Traitement de l'air","Réducteur de pression 3/8\" avec filtre et manomètre.","Raccordement: 3/8\"","","","","régulateur détendeur")
add("CREPINE-FF","Crépine FF","COMEX",A,"Traitement de l'air","Crépine de filtration.","","","","","crépine filtre")
add("149-1","Éléments filtrants 149/1 – 149/2","COMEX",A,"Traitement de l'air","Éléments filtrants en polyuréthane.","Matière: polyuréthane","","","","cartouche filtre")
I="Instrumentation"
add("MEI-6593","Manomètres colonne d'eau 6593 / 6595","MEI",I,"Manomètres","Manomètres hydrométriques.","Diamètre: 63 / 100 mm","","","","manomètre eau")
add("MEI-7104","Thermo-manomètre 7104","MEI",I,"Manomètres","Thermo-manomètre combiné pression / température.","Diamètre: 80 mm | Pression: 0 à 6 bar | Température: 0 à 120 °C","","","","thermomanomètre chaudière")
add("MEI-INOX-FRIGO","Manomètre inox réfrigération","MEI",I,"Manomètres","Manomètre tout inox pour fluides frigorigènes.","Matière: acier inoxydable","","","","manomètre frigorifique inox")
add("MEI-6165","Manomètre CO2 6165","MEI",I,"Manomètres","Manomètre inox pour CO2.","Diamètre: 100 mm | Plage: 0 à 40 / 0 à 60 bar | Matière: inox","","","","manomètre co2")
R="ROTORK / M&M"; E="Distributeurs & électrovannes"
add("D980DKD","Électrovanne avec micro-contact D980DKD",R,PN,E,"Électrovanne équipée d'un micro-contact de position.","Dimensions: 46 × 33 mm","","","","électrovanne")
add("BOBINES-MM","Bobines 700R / UL 200R / CE 2000",R,PN,E,"Bobines d'électrovannes certifiées UL / CE.","","","","","bobine solénoïde")
add("600001000","Connecteurs DIN pour électrovannes 600001000 / 11000",R,PN,E,"Connecteurs DIN pour bobines d'électrovannes.","Indice de protection: IP65","","","","connecteur din")
add("VANNE-PISTON-MM","Vannes à piston",R,PN,E,"Vannes à piston avec joints PTFE/FKM.","Joints: PTFE / FKM | Parties internes: inox AISI 316","","","","vanne piston")
add("AT2000","Temporisateur analogique AT2000",R,A,"Purge & condensats","Temporisateur pour purgeurs et sécheurs.","","","","","timer purgeur")
add("887059","Crépines 887059 / 887057",R,A,"Purge & condensats","Crépines pour circuits de condensats.","","","","","crépine condensat")
add("888120","Purgeur automatique 888120-131",R,A,"Purge & condensats","Purgeur automatique de condensats.","Raccordement: 1/4\" à 1/2\"","","","","purgeur automatique")
add("EV-MM","Électrovannes usage général",R,PN,E,"Électrovannes de conception industrielle robuste.","","","","","électrovanne")
F,EL="FINDER","Électrique"
add("FINDER-7E","Compteur d'énergie 7E",F,EL,"Mesure & énergie","Compteur d'énergie kWh mono ou triphasé.","Réseau: monophasé ou triphasé","","","","compteur kwh")
add("FINDER-38","Interfaces relais série 38",F,EL,"Relais","Interfaces modulaires à relais électromécaniques ou statiques.","Largeur: 6,2 / 14 mm","","","","relais interface")
add("FINDER-34","Relais miniatures série 34",F,EL,"Relais","Relais miniatures pour circuit imprimé.","Largeur: 5 mm","","","","relais miniature")
add("FINDER-7T","Thermostat d'armoire série 7T",F,EL,"Régulation & temporisation","Thermostat pour armoire électrique.","Largeur: 17,5 mm","","","","thermostat armoire")
add("FINDER-80","Relais temporisés série 80",F,EL,"Régulation & temporisation","Relais temporisés modulaires.","Largeur: 17,5 mm","","","","temporisateur")
add("FINDER-12","Interrupteurs horaires série 12",F,EL,"Régulation & temporisation","Interrupteurs horaires.","Courant: 16 A","","","","horloge")
add("FINDER-40","Relais miniatures séries 40 / 30",F,EL,"Relais","Relais miniatures pour circuit imprimé.","","","","","relais")
add("FINDER-PUISSANCE","Relais industriels et de puissance (46, 55, 56, 60, 62, 65, 66, 67)",F,EL,"Relais","Relais industriels et de puissance.","Courant: 6 à 67 A","","","","relais puissance")
add("FINDER-78","Alimentations à découpage série 78",F,EL,"Alimentations","Alimentations modulaires à découpage.","Puissance: 12 à 130 W","","","","alimentation")
add("FINDER-77","Relais statiques modulaires série 77",F,EL,"Relais","Relais statiques (SSR) modulaires.","Courant: 5 à 30 A","","","","ssr statique")
add("FINDER-RB-RR","Relais bistable RB / relais rapide RR",F,EL,"Relais","Relais bistable 8 A et relais rapide 8 A.","Courant: 8 A","","","","relais bistable")
add("60.12.9.024.0040","Relais 60.12.9.024.0040",F,EL,"Relais","Relais usage général 2 contacts inverseurs.","Bobine: 24 V DC | Courant: 10 A | Contacts: 2 inverseurs (DPDT)","","","","relais 24v")
add("FINDER-SUPPORTS","Supports et modules (90, 92, 94, 95, 96, 97, 99)",F,EL,"Relais","Supports de relais et modules associés.","","","","","support socle")
AU="AUTONICS"
add("AFR-AFL","Borniers AFR / AFL",AU,EL,"Connectique","Borniers à vis ou à ressort (push-in).","","","","","bornier")
add("PG-PS","Embases de connexion PG / PS",AU,EL,"Connectique","Embases et supports de connexion.","","","","","support")
add("B2NB-B1","Buzzers B2NB-B1, B2PB-B1D, B6MA",AU,EL,"Commande & signalisation","Avertisseurs sonores pour tableaux.","","","","","buzzer")
add("SA-EG","Capot de protection d'arrêt d'urgence SA-EG",AU,EL,"Commande & signalisation","Capot de protection pour bouton d'arrêt d'urgence.","","","","","capot urgence")
add("L3RF-L3","Voyants lumineux L3RF / L2RR",AU,EL,"Commande & signalisation","Voyants de signalisation.","Diamètre: 22 / 25 / 30 mm","","","","voyant")
add("PS-PSN","Détecteurs de proximité PS / PSN, PR, PRD",AU,EL,"Capteurs","Détecteurs de proximité standards et longue portée.","","","","","capteur inductif proximité")
add("BS5","Capteurs photoélectriques (BS5, BUP, BEN, BTF…)",AU,EL,"Capteurs","Capteurs photoélectriques et accessoires.","","","","","cellule photoélectrique")
add("SPB","Alimentations à découpage SPB",AU,EL,"Alimentations","Alimentations à découpage.","","","","","alimentation")
add("SR1","Relais statiques & régulateurs de puissance (SRH1, SR1, SRC1…)",AU,EL,"Relais","Relais statiques et contrôleurs de puissance.","","","","","ssr")
add("S3SF","Commutateurs rotatifs (S3SF, S2SR)",AU,EL,"Commande & signalisation","Commutateurs rotatifs à positions.","","","","","sélecteur")
add("S2ER","Boutons d'arrêt d'urgence S2ER",AU,EL,"Commande & signalisation","Boutons d'arrêt d'urgence.","","","","","arrêt urgence")
add("S3KF","Commutateurs à clé S3KF / S2KR",AU,EL,"Commande & signalisation","Sélecteurs à clé.","","","","","clé sélecteur")
add("S3PR","Boutons-poussoirs (S3PR, S3PF, S2PRS, S2TR)",AU,EL,"Commande & signalisation","Boutons-poussoirs de commande.","","","","","bouton poussoir")
add("ATM-ATE","Temporisateurs (ATM, ATE8, AT8PSN, ATN, ATS)",AU,EL,"Régulation & temporisation","Temporisateurs analogiques et numériques.","","","","","timer")
add("FSE-LE","Compteurs & interrupteurs horaires (FSE, LE3S, LE7M…)",AU,EL,"Régulation & temporisation","Compteurs, roues codeuses et interrupteurs horaires.","","","","","compteur")
add("TK-TC","Régulateurs de température (TK, TC, TZN, TM…)",AU,EL,"Régulation & temporisation","Régulateurs et capteurs de température.","","","","","régulateur température thermostat")
J="JORC"
add("LOCATOR","Détecteur de fuites à ultrasons LOCATOR",J,A,"Détection & économie d'air","Détecteur de fuites d'air comprimé à ultrasons.","","","","","fuite ultrason")
add("LOCATOR-EV","Détecteur de fuites à ultrasons LOCATOR-EV",J,A,"Détection & économie d'air","Détecteur de fuites d'air à ultrasons.","","","","","fuite ultrason")
add("AIR-SAVER","Économiseur d'air comprimé AIR-SAVER",J,A,"Détection & économie d'air","Économiseur d'énergie pour réseaux d'air comprimé.","Raccordement: 1\" / 2\"","","","","économie énergie")
AG="AIGNEP"; RT="Raccords & tubes"
add("AIGNEP-SOUFFLETTES","Soufflettes (340, 341, 342, 343, 310…)",AG,PN,RT,"Pistolets de soufflage et pièces détachées.","","","https://www.aignep.com/eng/content/download/181243/21537897/file/Blow Guns.pdf","","soufflette pistolet")
add("AIGNEP-RACCORDS","Raccords instantanés & à visser (séries 63000, 100, 130…)",AG,PN,RT,"Raccords instantanés, cannelés et filetés, coupleurs.","","","","","raccord instantané")
add("AIGNEP-70000","Raccords alimentaires série 70000",AG,PN,RT,"Raccords pour l'industrie agroalimentaire.","","","","","raccord alimentaire inox")
add("AIGNEP-BANJO","Régleurs de débit & corps banjo",AG,PN,RT,"Régleurs de débit et raccords banjo.","","","","","régleur débit banjo")
add("TB66","Tube polyamide semi-rigide TB66",AG,PN,RT,"Tube polyamide semi-rigide.","Matière: polyamide","","","","tube pa")
add("AIGNEP-90000","Réseau d'air aluminium série 90000",AG,A,"Réseaux d'air comprimé","Tubes aluminium, raccords et prises murales pour réseaux d'air.","Matière: aluminium","","","","réseau aluminium tuyauterie")
add("GHILUX","Vannes et clapets GHILUX",AG,PN,E,"Clapets anti-retour, filtres, vannes 3 voies et vannes à boisseau.","","","","","vanne clapet")
add("90710","Vanne papillon 90710",AG,A,"Réseaux d'air comprimé","Vanne papillon pour réseaux de gros diamètre.","Diamètre: DN 80 à 110","","","","vanne papillon")
add("HYD-COMPOSANTS","Composants hydrauliques","HELP INDUSTRIE","Hydraulique","Composants hydrauliques","Composants pour hydraulique mobile, agricole et industrielle.","","","","","pompe distributeur vérin hydraulique")
add("HYD-REPARATION","Réparation d'équipements hydrauliques","HELP INDUSTRIE","Hydraulique","Services hydrauliques","Réparation et remise à neuf toutes marques.","","","","","réparation")
add("JOINTS","Joints d'étanchéité","HELP INDUSTRIE","Étanchéité","Joints","Joints pour toutes les branches de l'industrie.","","","","","joint torique")
add("FLEXIBLES","Flexibles industriels","HELP INDUSTRIE","Étanchéité","Flexibles","Flexibles et tuyaux pour toutes les branches de l'industrie.","","","","","flexible tuyau")

wb=Workbook(); ws=wb.active; ws.title="Produits"
head=Font(name="Arial",bold=True,color="FFFFFF"); fill=PatternFill("solid",fgColor="2FA2DB")
ex=PatternFill("solid",fgColor="EAF5FC")
ws.append(COLS)
for c in ws[1]: c.font=head; c.fill=fill; c.alignment=Alignment(vertical="center")
for p in P: ws.append([p[k] for k in COLS])
for row in ws.iter_rows(min_row=2):
    for c in row: c.font=Font(name="Arial",size=10); c.alignment=Alignment(vertical="top",wrap_text=c.column in (6,7,8))
widths=[22,42,16,16,26,44,50,50,30,30,30,22,14,26]
for i,w in enumerate(widths): ws.column_dimensions[chr(65+i)].width=w
ws.freeze_panes="C2"; ws.auto_filter.ref=f"A1:N{len(P)+1}"
dv=DataValidation(type="list",formula1='"En stock,Sur commande,Sur demande"',allow_blank=True); ws.add_data_validation(dv); dv.add(f"M2:M5000")

g=wb.create_sheet("Mode d'emploi")
rows=[("Colonne","Obligatoire ?","À quoi ça sert","Exemple"),
("reference","Oui","Référence unique de la pièce. Sert aussi à créer l'adresse de la page (ex. /produits/dsbc-32-100.html).","DSBC-32-100-PPVA-N3"),
("nom","Oui","Nom affiché en titre de la page.","Vérin normalisé DSBC Ø32 course 100"),
("marque","Oui","Marque du fabricant.","FESTO"),
("categorie","Oui","Grand domaine : Pneumatique, Hydraulique, Étanchéité, Électrique, Air comprimé, Instrumentation.","Pneumatique"),
("famille","Oui","Sous-famille utilisée pour les filtres et les « produits similaires ».","Vérins & actionneurs"),
("description_courte","Oui","Une phrase affichée dans le catalogue et pour Google.","Vérin standard ISO 15552, double effet."),
("description","Non","Texte de présentation complet (plusieurs phrases).","Le DSBC est un vérin…"),
("caracteristiques","Non","Tableau technique. Format : Nom: valeur | Nom: valeur","Diamètre: 32 mm | Course: 100 mm | Pression: 0,6 à 12 bar"),
("fiche_technique","Non","Lien vers la fiche technique PDF (ou nom d'un fichier PDF placé dans le dossier docs/).","dsbc-32.pdf ou https://…"),
("catalogue","Non","Lien vers le catalogue PDF de la gamme.","https://…/catalogue.pdf"),
("lien_fabricant","Non","Lien vers la page du produit chez le fabricant.","https://www.festo.com/…"),
("image","Non","Nom du fichier photo placé dans le dossier images/produits/ (ou lien complet).","dsbc-32-100.jpg"),
("disponibilite","Non","En stock / Sur commande / Sur demande.","En stock"),
("mots_cles","Non","Mots supplémentaires pour la recherche (synonymes, anciennes références).","vérin iso pneumatique")]
for r in rows: g.append(r)
for c in g[1]: c.font=head; c.fill=fill
for row in g.iter_rows(min_row=2):
    for c in row: c.font=Font(name="Arial",size=10); c.alignment=Alignment(wrap_text=True,vertical="top")
for col,w in zip("ABCD",[20,14,70,40]): g.column_dimensions[col].width=w
g.append([]); g.append(["Les lignes déjà présentes viennent de l'ancien site : complétez-les, ou ajoutez une ligne par pièce (une page sera créée pour chaque ligne)."])
g.cell(g.max_row,1).font=Font(name="Arial",bold=True,color="1B87C2")
wb.save("/home/claude/hi-site/source/produits.xlsx"); print(len(P))
