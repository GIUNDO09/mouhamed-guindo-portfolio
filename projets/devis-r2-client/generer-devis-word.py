#!/usr/bin/env python3
"""
Génération du devis Word pour M. DIAO - Bâtiment R+2
"""
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
import os

# Créer le document
doc = Document()

# Configuration des marges (en pouces)
sections = doc.sections
for section in sections:
    section.top_margin = Inches(0.8)
    section.bottom_margin = Inches(0.8)
    section.left_margin = Inches(1)
    section.right_margin = Inches(1)

# ========== EN-TÊTE ==========

# Logo et nom entreprise
heading = doc.add_paragraph()
heading.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = heading.add_run("GUINDO CONSTRUCTION BTP")
run.font.size = Pt(20)
run.font.bold = True
run.font.color.rgb = RGBColor(0, 102, 204)  # Bleu

# Slogan
slogan = doc.add_paragraph()
slogan.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = slogan.add_run("Bureau d'Études Techniques & Entreprise de Construction")
run.font.size = Pt(11)
run.font.italic = True

doc.add_paragraph()  # Espace

# ========== TITRE DU DEVIS ==========

titre = doc.add_paragraph()
titre.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = titre.add_run("DEVIS ESTIMATIF DES TRAVAUX")
run.font.size = Pt(16)
run.font.bold = True
run.font.underline = True

doc.add_paragraph()  # Espace

# ========== INFORMATIONS PROJET ==========

# Tableau infos projet
table_info = doc.add_table(rows=5, cols=2)
table_info.style = 'Light Grid Accent 1'

# Ligne 1
table_info.rows[0].cells[0].text = "CLIENT :"
table_info.rows[0].cells[1].text = "Monsieur El Hadji Seikhou DIAO"

# Ligne 2
table_info.rows[1].cells[0].text = "PROJET :"
table_info.rows[1].cells[1].text = "Construction d'un bâtiment R+2 N°645"

# Ligne 3
table_info.rows[2].cells[0].text = "LOCALISATION :"
table_info.rows[2].cells[1].text = "Ndiobène, Thiès, Sénégal"

# Ligne 4
table_info.rows[3].cells[0].text = "SURFACE :"
table_info.rows[3].cells[1].text = "675 m² (surface brute totale)"

# Ligne 5
table_info.rows[4].cells[0].text = "DATE :"
table_info.rows[4].cells[1].text = "10 mars 2026"

# Mettre en gras la première colonne
for row in table_info.rows:
    row.cells[0].paragraphs[0].runs[0].font.bold = True

doc.add_paragraph()  # Espace

# ========== RÉCAPITULATIF PAR LOTS ==========

doc.add_heading('RÉCAPITULATIF DES TRAVAUX PAR LOTS', level=2)

# Tableau récapitulatif
table_recap = doc.add_table(rows=8, cols=3)
table_recap.style = 'Medium Grid 3 Accent 1'
table_recap.alignment = WD_TABLE_ALIGNMENT.CENTER

# En-têtes
hdr_cells = table_recap.rows[0].cells
hdr_cells[0].text = 'LOT'
hdr_cells[1].text = 'DÉSIGNATION'
hdr_cells[2].text = 'MONTANT HT (FCFA)'

# Données
lots_data = [
    ('1', 'FONDATIONS', '10 949 500'),
    ('2', 'GROS ŒUVRE', '66 176 500'),
    ('3', 'SECONDES ŒUVRES', '41 305 000'),
    ('4', 'PLOMBERIE', '11 750 000'),
    ('5', 'ÉLECTRICITÉ', '8 205 000'),
    ('6', 'MENUISERIE', '11 025 000'),
]

for i, (lot, design, montant) in enumerate(lots_data, start=1):
    row_cells = table_recap.rows[i].cells
    row_cells[0].text = lot
    row_cells[1].text = design
    row_cells[2].text = montant
    # Aligner montants à droite
    row_cells[2].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT

# Ligne TOTAL HT
row_total = table_recap.rows[7].cells
row_total[0].text = ''
row_total[1].text = 'TOTAL HT'
row_total[1].paragraphs[0].runs[0].font.bold = True
row_total[2].text = '149 411 000'
row_total[2].paragraphs[0].runs[0].font.bold = True
row_total[2].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT

doc.add_paragraph()  # Espace

# ========== MONTANTS FINAUX ==========

doc.add_heading('MONTANTS TOTAUX', level=2)

# Tableau montants finaux
table_final = doc.add_table(rows=3, cols=2)
table_final.style = 'Light Shading Accent 1'

# Total HT
table_final.rows[0].cells[0].text = "TOTAL HT"
table_final.rows[0].cells[1].text = "149 411 000 FCFA"

# TVA
table_final.rows[1].cells[0].text = "TVA (18%)"
table_final.rows[1].cells[1].text = "26 893 980 FCFA"

# Total TTC
table_final.rows[2].cells[0].text = "TOTAL TTC"
table_final.rows[2].cells[1].text = "176 304 980 FCFA"

# Mettre en gras
for row in table_final.rows:
    row.cells[0].paragraphs[0].runs[0].font.bold = True
    row.cells[1].paragraphs[0].runs[0].font.bold = True
    row.cells[1].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT

# Dernière ligne en plus grand et coloré
row_ttc = table_final.rows[2]
for cell in row_ttc.cells:
    for run in cell.paragraphs[0].runs:
        run.font.size = Pt(14)
        run.font.color.rgb = RGBColor(0, 102, 204)

doc.add_paragraph()  # Espace

# ========== ARRÊTÉ ==========

arrete = doc.add_paragraph()
run = arrete.add_run("ARRÊTÉ LE PRÉSENT DEVIS À LA SOMME DE :")
run.font.bold = True
run.font.size = Pt(12)

montant_lettres = doc.add_paragraph()
montant_lettres.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = montant_lettres.add_run(
    "CENT SOIXANTE-SEIZE MILLIONS TROIS CENT QUATRE MILLE "
    "NEUF CENT QUATRE-VINGTS (176 304 980) FRANCS CFA TTC"
)
run.font.size = Pt(13)
run.font.bold = True
run.font.color.rgb = RGBColor(0, 102, 204)

doc.add_paragraph()  # Espace

# ========== CONDITIONS ==========

doc.add_heading('CONDITIONS', level=2)

conditions = [
    ("Délai d'exécution", "12 à 14 mois"),
    ("Garantie", "Décennale (conformément à la réglementation)"),
    ("Conditions de paiement", "Selon planning travaux et situations mensuelles"),
    ("Validité du devis", "60 jours à compter de la date d'émission"),
]

for titre, detail in conditions:
    p = doc.add_paragraph(style='List Bullet')
    p.add_run(f"{titre} : ").bold = True
    p.add_run(detail)

doc.add_paragraph()  # Espace

# ========== DÉTAIL DES LOTS (PAGE SUIVANTE) ==========

doc.add_page_break()

doc.add_heading('DÉTAIL DES LOTS', level=1)

# LOT 1 - FONDATIONS
doc.add_heading('LOT 1 - FONDATIONS', level=2)

table_lot1 = doc.add_table(rows=17, cols=5)
table_lot1.style = 'Light Grid Accent 1'

# En-têtes
hdr = table_lot1.rows[0].cells
hdr[0].text = 'N°'
hdr[1].text = 'DÉSIGNATION'
hdr[2].text = 'UNITÉ'
hdr[3].text = 'QUANTITÉ'
hdr[4].text = 'MONTANT (FCFA)'

# Données LOT 1
lot1_data = [
    ('1.1', 'TERRASSEMENT', '', '', ''),
    ('', 'Décapage terre végétale (20 cm)', 'm³', '45', '90 000'),
    ('', 'Fouilles en rigoles pour semelles', 'm³', '85', '297 500'),
    ('', 'Fouilles pour longrines', 'm³', '30', '105 000'),
    ('', 'Remblais et compactage', 'm³', '40', '100 000'),
    ('', 'Évacuation déblais excédentaires', 'm³', '60', '240 000'),
    ('1.2', 'BÉTON DE PROPRETÉ', '', '', ''),
    ('', 'Béton de propreté dos. 150 kg/m³, ép. 5cm', 'm²', '50', '150 000'),
    ('1.3', 'SEMELLES ISOLÉES', '', '', ''),
    ('', 'Béton armé dos. 350 kg/m³', 'm³', '22', '2 640 000'),
    ('', 'Acier HA (ferraillage)', 'kg', '1 100', '1 045 000'),
    ('', 'Coffrage/décoffrage', 'm²', '80', '640 000'),
    ('1.4', 'LONGRINES', '', '', ''),
    ('', 'Béton armé dos. 350 kg/m³', 'm³', '18', '2 160 000'),
    ('', 'Acier HA (ferraillage)', 'kg', '1 260', '1 197 000'),
    ('', 'Coffrage/décoffrage', 'm²', '120', '960 000'),
]

for i, (num, design, unite, qte, montant) in enumerate(lot1_data, start=1):
    row = table_lot1.rows[i].cells
    row[0].text = num
    row[1].text = design
    row[2].text = unite
    row[3].text = qte
    row[4].text = montant
    
    # Sous-totaux en gras
    if num and '.' in num:
        row[0].paragraphs[0].runs[0].font.bold = True
        row[1].paragraphs[0].runs[0].font.bold = True

# Total LOT 1
p = doc.add_paragraph()
p.add_run('TOTAL LOT 1 - FONDATIONS : ').bold = True
run = p.add_run('10 949 500 FCFA')
run.bold = True
run.font.color.rgb = RGBColor(0, 102, 204)

doc.add_paragraph()

# LOT 2 - GROS ŒUVRE (résumé)
doc.add_heading('LOT 2 - GROS ŒUVRE', level=2)

p = doc.add_paragraph()
p.add_run('Comprend : ').bold = True
p.add_run('Poteaux BA, Poutres BA, Dalles (planchers), Escalier BA, Maçonnerie (murs extérieurs et cloisonnement), Acrotère et garde-corps.')

p = doc.add_paragraph()
p.add_run('TOTAL LOT 2 - GROS ŒUVRE : ').bold = True
run = p.add_run('66 176 500 FCFA')
run.bold = True
run.font.color.rgb = RGBColor(0, 102, 204)

doc.add_paragraph()

# LOT 3 - SECONDES ŒUVRES (résumé)
doc.add_heading('LOT 3 - SECONDES ŒUVRES', level=2)

p = doc.add_paragraph()
p.add_run('Comprend : ').bold = True
p.add_run('Enduits extérieurs et intérieurs, Chapes et carrelage, Faïence, Peinture intérieure/extérieure, Faux plafonds, Étanchéité terrasse.')

p = doc.add_paragraph()
p.add_run('TOTAL LOT 3 - SECONDES ŒUVRES : ').bold = True
run = p.add_run('41 305 000 FCFA')
run.bold = True
run.font.color.rgb = RGBColor(0, 102, 204)

doc.add_paragraph()

# LOT 4 - PLOMBERIE (résumé)
doc.add_heading('LOT 4 - PLOMBERIE', level=2)

p = doc.add_paragraph()
p.add_run('Comprend : ').bold = True
p.add_run('Alimentation eau (réseau, citerne, surpresseur), Évacuation (EU/EV/EP, fosse septique), Appareils sanitaires (12 WC, 12 lavabos, 12 douches, 3 éviers), Robinetterie complète.')

p = doc.add_paragraph()
p.add_run('TOTAL LOT 4 - PLOMBERIE : ').bold = True
run = p.add_run('11 750 000 FCFA')
run.bold = True
run.font.color.rgb = RGBColor(0, 102, 204)

doc.add_paragraph()

# LOT 5 - ÉLECTRICITÉ (résumé)
doc.add_heading('LOT 5 - ÉLECTRICITÉ', level=2)

p = doc.add_paragraph()
p.add_run('Comprend : ').bold = True
p.add_run('Tableau général divisionnaire, Distribution 3 niveaux, Points lumineux (80), Prises de courant (120+), Luminaires LED, Paratonnerre, Éclairage extérieur.')

p = doc.add_paragraph()
p.add_run('TOTAL LOT 5 - ÉLECTRICITÉ : ').bold = True
run = p.add_run('8 205 000 FCFA')
run.bold = True
run.font.color.rgb = RGBColor(0, 102, 204)

doc.add_paragraph()

# LOT 6 - MENUISERIE (résumé)
doc.add_heading('LOT 6 - MENUISERIE', level=2)

p = doc.add_paragraph()
p.add_run('Comprend : ').bold = True
p.add_run('Menuiserie extérieure (porte blindée, portes alu, fenêtres alu, portail garage motorisé), Menuiserie intérieure (37 portes), Garde-corps balcons et rampe escalier, Quincaillerie complète.')

p = doc.add_paragraph()
p.add_run('TOTAL LOT 6 - MENUISERIE : ').bold = True
run = p.add_run('11 025 000 FCFA')
run.bold = True
run.font.color.rgb = RGBColor(0, 102, 204)

doc.add_paragraph()

# ========== PIED DE PAGE ==========

doc.add_page_break()

# Signatures
doc.add_paragraph()
doc.add_paragraph()

table_sig = doc.add_table(rows=3, cols=2)

# Client
table_sig.rows[0].cells[0].text = "LE CLIENT"
table_sig.rows[0].cells[0].paragraphs[0].runs[0].font.bold = True
table_sig.rows[1].cells[0].text = "M. El Hadji Seikhou DIAO"
table_sig.rows[2].cells[0].text = "\n\nSignature :"

# Entreprise
table_sig.rows[0].cells[1].text = "L'ENTREPRISE"
table_sig.rows[0].cells[1].paragraphs[0].runs[0].font.bold = True
table_sig.rows[1].cells[1].text = "GUINDO CONSTRUCTION BTP"
table_sig.rows[2].cells[1].text = "Le Directeur Général\nM. Mouhamed GUINDO\n\nSignature :"

doc.add_paragraph()

# Contact footer
footer = doc.add_paragraph()
footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = footer.add_run("GUINDO CONSTRUCTION BTP - www.guindoconstruction.xyz")
run.font.size = Pt(9)
run.font.italic = True

# Enregistrer
output_path = "projets/devis-r2-client/devis/Devis_DIAO_R+2_GCBTP.docx"
os.makedirs(os.path.dirname(output_path), exist_ok=True)
doc.save(output_path)

print(f"✅ Devis Word créé : {output_path}")
print(f"📄 Taille : {os.path.getsize(output_path) / 1024:.1f} KB")
