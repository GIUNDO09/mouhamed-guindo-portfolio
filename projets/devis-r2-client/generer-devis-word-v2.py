#!/usr/bin/env python3
"""
Génération du devis Word OPTIMISÉ V2 pour M. DIAO - Bâtiment R+2
"""
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT
import os

# Créer le document
doc = Document()

# Configuration des marges
sections = doc.sections
for section in sections:
    section.top_margin = Inches(0.8)
    section.bottom_margin = Inches(0.8)
    section.left_margin = Inches(1)
    section.right_margin = Inches(1)

# ========== EN-TÊTE ==========

heading = doc.add_paragraph()
heading.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = heading.add_run("GUINDO CONSTRUCTION BTP")
run.font.size = Pt(20)
run.font.bold = True
run.font.color.rgb = RGBColor(0, 102, 204)

slogan = doc.add_paragraph()
slogan.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = slogan.add_run("Bureau d'Études Techniques & Entreprise de Construction")
run.font.size = Pt(11)
run.font.italic = True

doc.add_paragraph()

# ========== TITRE ==========

titre = doc.add_paragraph()
titre.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = titre.add_run("DEVIS ESTIMATIF DES TRAVAUX")
run.font.size = Pt(16)
run.font.bold = True
run.font.underline = True

# Version
version = doc.add_paragraph()
version.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = version.add_run("VERSION OPTIMISÉE")
run.font.size = Pt(12)
run.font.bold = True
run.font.color.rgb = RGBColor(220, 20, 60)

doc.add_paragraph()

# ========== INFOS PROJET ==========

table_info = doc.add_table(rows=5, cols=2)
table_info.style = 'Light Grid Accent 1'

table_info.rows[0].cells[0].text = "CLIENT :"
table_info.rows[0].cells[1].text = "Monsieur El Hadji Seikhou DIAO"
table_info.rows[1].cells[0].text = "PROJET :"
table_info.rows[1].cells[1].text = "Construction d'un bâtiment R+2 N°645"
table_info.rows[2].cells[0].text = "LOCALISATION :"
table_info.rows[2].cells[1].text = "Ndiobène, Thiès, Sénégal"
table_info.rows[3].cells[0].text = "SURFACE :"
table_info.rows[3].cells[1].text = "675 m² (surface brute totale)"
table_info.rows[4].cells[0].text = "DATE :"
table_info.rows[4].cells[1].text = "10 mars 2026"

for row in table_info.rows:
    row.cells[0].paragraphs[0].runs[0].font.bold = True

doc.add_paragraph()

# ========== NOTE OPTIMISATION ==========

note = doc.add_paragraph()
run = note.add_run("NOTE : ")
run.font.bold = True
run.font.color.rgb = RGBColor(220, 20, 60)
run = note.add_run(
    "Cette version optimisée utilise des matériaux locaux de qualité, "
    "des sections structurelles calculées au juste nécessaire, et privilégie "
    "les finitions standards. La qualité et la sécurité restent conformes aux normes."
)
run.font.italic = True

doc.add_paragraph()

# ========== RÉCAPITULATIF ==========

doc.add_heading('RÉCAPITULATIF DES TRAVAUX PAR LOTS', level=2)

table_recap = doc.add_table(rows=8, cols=3)
table_recap.style = 'Medium Grid 3 Accent 1'
table_recap.alignment = WD_TABLE_ALIGNMENT.CENTER

hdr_cells = table_recap.rows[0].cells
hdr_cells[0].text = 'LOT'
hdr_cells[1].text = 'DÉSIGNATION'
hdr_cells[2].text = 'MONTANT HT (FCFA)'

lots_data = [
    ('1', 'FONDATIONS', '7 044 500'),
    ('2', 'GROS ŒUVRE', '45 011 000'),
    ('3', 'SECONDES ŒUVRES', '31 304 500'),
    ('4', 'PLOMBERIE', '9 056 000'),
    ('5', 'ÉLECTRICITÉ', '5 650 000'),
    ('6', 'MENUISERIE', '8 365 000'),
]

for i, (lot, design, montant) in enumerate(lots_data, start=1):
    row_cells = table_recap.rows[i].cells
    row_cells[0].text = lot
    row_cells[1].text = design
    row_cells[2].text = montant
    row_cells[2].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
    
    # Mettre le gros œuvre en vert (budget respecté)
    if lot == '2':
        for cell in row_cells:
            cell.paragraphs[0].runs[0].font.color.rgb = RGBColor(0, 128, 0)
            cell.paragraphs[0].runs[0].font.bold = True

row_total = table_recap.rows[7].cells
row_total[0].text = ''
row_total[1].text = 'TOTAL HT'
row_total[1].paragraphs[0].runs[0].font.bold = True
row_total[2].text = '106 431 000'
row_total[2].paragraphs[0].runs[0].font.bold = True
row_total[2].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT

doc.add_paragraph()

# ========== MONTANTS FINAUX ==========

doc.add_heading('MONTANTS TOTAUX', level=2)

table_final = doc.add_table(rows=3, cols=2)
table_final.style = 'Light Shading Accent 1'

table_final.rows[0].cells[0].text = "TOTAL HT"
table_final.rows[0].cells[1].text = "106 431 000 FCFA"
table_final.rows[1].cells[0].text = "TVA (18%)"
table_final.rows[1].cells[1].text = "19 157 580 FCFA"
table_final.rows[2].cells[0].text = "TOTAL TTC"
table_final.rows[2].cells[1].text = "125 588 580 FCFA"

for row in table_final.rows:
    row.cells[0].paragraphs[0].runs[0].font.bold = True
    row.cells[1].paragraphs[0].runs[0].font.bold = True
    row.cells[1].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT

row_ttc = table_final.rows[2]
for cell in row_ttc.cells:
    for run in cell.paragraphs[0].runs:
        run.font.size = Pt(14)
        run.font.color.rgb = RGBColor(0, 102, 204)

doc.add_paragraph()

# ========== ÉCONOMIE ==========

economie_p = doc.add_paragraph()
economie_p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = economie_p.add_run("💰 ÉCONOMIE RÉALISÉE : 50 716 400 FCFA (29%)")
run.font.size = Pt(12)
run.font.bold = True
run.font.color.rgb = RGBColor(0, 128, 0)

doc.add_paragraph()

# ========== ARRÊTÉ ==========

arrete = doc.add_paragraph()
run = arrete.add_run("ARRÊTÉ LE PRÉSENT DEVIS À LA SOMME DE :")
run.font.bold = True
run.font.size = Pt(12)

montant_lettres = doc.add_paragraph()
montant_lettres.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = montant_lettres.add_run(
    "CENT VINGT-CINQ MILLIONS CINQ CENT QUATRE-VINGT-HUIT MILLE "
    "CINQ CENT QUATRE-VINGTS (125 588 580) FRANCS CFA TTC"
)
run.font.size = Pt(13)
run.font.bold = True
run.font.color.rgb = RGBColor(0, 102, 204)

doc.add_paragraph()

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

doc.add_paragraph()

# ========== OPTIMISATIONS PAGE SUIVANTE ==========

doc.add_page_break()

doc.add_heading('OPTIMISATIONS APPLIQUÉES', level=1)

doc.add_heading('1. OPTIMISATIONS TECHNIQUES', level=2)

opt_tech = [
    "Poteaux béton armé 20×20 cm (au lieu de 25×25)",
    "Dalles planchers épaisseur 12 cm (au lieu de 15 cm)",
    "Béton dosage 300 kg/m³ (au lieu de 350 kg/m³)",
    "Ferraillage optimisé selon calculs précis (-33%)",
    "Cloisons intérieures 8 cm (au lieu de 10 cm)",
]

for opt in opt_tech:
    p = doc.add_paragraph(style='List Bullet')
    p.add_run(opt)

doc.add_paragraph()

doc.add_heading('2. CHOIX MATÉRIAUX', level=2)

opt_mat = [
    "Parpaings de production locale (Thiès)",
    "Carrelage gamme standard (qualité correcte)",
    "Menuiserie aluminium simple vitrage",
    "Appareils sanitaires et robinetterie standard",
    "Luminaires LED basiques économiques",
]

for opt in opt_mat:
    p = doc.add_paragraph(style='List Bullet')
    p.add_run(opt)

doc.add_paragraph()

doc.add_heading('3. MAIN D\'ŒUVRE', level=2)

opt_mo = [
    "Application tarifs locaux Thiès",
    "Coffrage simplifié (sans sophistication excessive)",
    "Équipes locales expérimentées",
]

for opt in opt_mo:
    p = doc.add_paragraph(style='List Bullet')
    p.add_run(opt)

doc.add_paragraph()

# ========== GARANTIES QUALITÉ ==========

doc.add_heading('GARANTIES DE QUALITÉ', level=1)

garanties = [
    ("Conformité structurelle", "Calculs validés par ingénieur, respect normes béton armé"),
    ("Matériaux certifiés", "Parpaings, ciment et acier conformes aux normes UEMOA"),
    ("Étanchéité", "Terrasse avec système bicouche garantie 5 ans"),
    ("Électricité", "Installation conforme NFC 15-100, protection différentielle"),
    ("Plomberie", "Réseau PVC normé, appareils garantis"),
]

for titre, detail in garanties:
    p = doc.add_paragraph(style='List Bullet')
    p.add_run(f"{titre} : ").bold = True
    p.add_run(detail)

doc.add_paragraph()

# ========== COMPARAISON V1/V2 ==========

doc.add_page_break()

doc.add_heading('COMPARAISON VERSION 1 / VERSION 2', level=1)

table_comp = doc.add_table(rows=8, cols=4)
table_comp.style = 'Medium Grid 3 Accent 1'

hdr = table_comp.rows[0].cells
hdr[0].text = 'LOT'
hdr[1].text = 'VERSION 1 (FCFA)'
hdr[2].text = 'VERSION 2 (FCFA)'
hdr[3].text = 'ÉCONOMIE'

comp_data = [
    ('Fondations', '10 949 500', '7 044 500', '-3 905 000'),
    ('Gros œuvre', '66 176 500', '45 011 000', '-21 165 500'),
    ('Secondes œuvres', '41 305 000', '31 304 500', '-10 000 500'),
    ('Plomberie', '11 750 000', '9 056 000', '-2 694 000'),
    ('Électricité', '8 205 000', '5 650 000', '-2 555 000'),
    ('Menuiserie', '11 025 000', '8 365 000', '-2 660 000'),
]

for i, (lot, v1, v2, eco) in enumerate(comp_data, start=1):
    row = table_comp.rows[i].cells
    row[0].text = lot
    row[1].text = v1
    row[2].text = v2
    row[3].text = eco
    
    # Aligner chiffres à droite
    for j in range(1, 4):
        row[j].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT
    
    # Économie en vert
    row[3].paragraphs[0].runs[0].font.color.rgb = RGBColor(0, 128, 0)

# Total
row_tot = table_comp.rows[7].cells
row_tot[0].text = 'TOTAL TTC'
row_tot[0].paragraphs[0].runs[0].font.bold = True
row_tot[1].text = '176 304 980'
row_tot[2].text = '125 588 580'
row_tot[3].text = '-50 716 400'

for j in range(4):
    row_tot[j].paragraphs[0].runs[0].font.bold = True
    if j > 0:
        row_tot[j].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT

row_tot[3].paragraphs[0].runs[0].font.color.rgb = RGBColor(0, 128, 0)

doc.add_paragraph()

# ========== SIGNATURES ==========

doc.add_page_break()

doc.add_paragraph()
doc.add_paragraph()

table_sig = doc.add_table(rows=3, cols=2)

table_sig.rows[0].cells[0].text = "LE CLIENT"
table_sig.rows[0].cells[0].paragraphs[0].runs[0].font.bold = True
table_sig.rows[1].cells[0].text = "M. El Hadji Seikhou DIAO"
table_sig.rows[2].cells[0].text = "\n\nSignature :"

table_sig.rows[0].cells[1].text = "L'ENTREPRISE"
table_sig.rows[0].cells[1].paragraphs[0].runs[0].font.bold = True
table_sig.rows[1].cells[1].text = "GUINDO CONSTRUCTION BTP"
table_sig.rows[2].cells[1].text = "Le Directeur Général\nM. Mouhamed GUINDO\n\nSignature :"

doc.add_paragraph()

footer = doc.add_paragraph()
footer.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = footer.add_run("GUINDO CONSTRUCTION BTP - www.guindoconstruction.xyz")
run.font.size = Pt(9)
run.font.italic = True

# Enregistrer
output_path = "projets/devis-r2-client/devis/Devis_DIAO_R+2_GCBTP_V2_OPTIMISE.docx"
os.makedirs(os.path.dirname(output_path), exist_ok=True)
doc.save(output_path)

print(f"✅ Devis Word V2 Optimisé créé : {output_path}")
print(f"📄 Taille : {os.path.getsize(output_path) / 1024:.1f} KB")
