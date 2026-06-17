#!/usr/bin/env python3
"""
Génération du devis Word PROFESSIONNEL V3 pour M. DIAO - Bâtiment R+2
Design soigné et structuré
"""
from docx import Document
from docx.shared import Inches, Pt, RGBColor, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import os

def add_page_border(doc):
    """Ajoute une bordure à toutes les sections"""
    for section in doc.sections:
        sectPr = section._sectPr
        pgBorders = OxmlElement('w:pgBorders')
        pgBorders.set(qn('w:offsetFrom'), 'page')
        
        for border_name in ('top', 'left', 'bottom', 'right'):
            border = OxmlElement(f'w:{border_name}')
            border.set(qn('w:val'), 'single')
            border.set(qn('w:sz'), '12')
            border.set(qn('w:space'), '24')
            border.set(qn('w:color'), '0066CC')
            pgBorders.append(border)
        
        sectPr.append(pgBorders)

def set_cell_background(cell, color):
    """Définir la couleur de fond d'une cellule"""
    shading = OxmlElement('w:shd')
    shading.set(qn('w:fill'), color)
    cell._element.get_or_add_tcPr().append(shading)

def set_cell_border(cell, **kwargs):
    """Définir les bordures d'une cellule"""
    tc = cell._element
    tcPr = tc.get_or_add_tcPr()
    tcBorders = OxmlElement('w:tcBorders')
    
    for edge in ('top', 'left', 'bottom', 'right'):
        if edge in kwargs:
            border = OxmlElement(f'w:{edge}')
            border.set(qn('w:val'), 'single')
            border.set(qn('w:sz'), str(kwargs[edge]))
            border.set(qn('w:color'), '0066CC')
            tcBorders.append(border)
    
    tcPr.append(tcBorders)

# Créer le document
doc = Document()

# Configuration des marges
for section in doc.sections:
    section.top_margin = Cm(2)
    section.bottom_margin = Cm(2)
    section.left_margin = Cm(2.5)
    section.right_margin = Cm(2.5)
    section.page_height = Cm(29.7)  # A4
    section.page_width = Cm(21)

# ========== PAGE DE GARDE ==========

# Logo (texte stylisé car pas d'image facilement accessible)
logo = doc.add_paragraph()
logo.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = logo.add_run("⚒")
run.font.size = Pt(72)
run.font.color.rgb = RGBColor(0, 102, 204)

# Nom entreprise
heading = doc.add_paragraph()
heading.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = heading.add_run("GUINDO CONSTRUCTION BTP")
run.font.size = Pt(28)
run.font.bold = True
run.font.color.rgb = RGBColor(0, 102, 204)
run.font.name = 'Arial'

# Slogan
slogan = doc.add_paragraph()
slogan.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = slogan.add_run("Bureau d'Études Techniques\n& Entreprise de Construction")
run.font.size = Pt(13)
run.font.italic = True
run.font.color.rgb = RGBColor(100, 100, 100)

# Ligne séparatrice
separator = doc.add_paragraph("_" * 70)
separator.alignment = WD_ALIGN_PARAGRAPH.CENTER
separator.runs[0].font.color.rgb = RGBColor(0, 102, 204)

doc.add_paragraph("\n\n")

# Titre du devis
titre = doc.add_paragraph()
titre.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = titre.add_run("DEVIS ESTIMATIF")
run.font.size = Pt(24)
run.font.bold = True
run.font.color.rgb = RGBColor(0, 0, 0)

sous_titre = doc.add_paragraph()
sous_titre.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = sous_titre.add_run("Construction Bâtiment R+2")
run.font.size = Pt(18)
run.font.color.rgb = RGBColor(100, 100, 100)

doc.add_paragraph("\n")

# Badge version optimisée
badge = doc.add_paragraph()
badge.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = badge.add_run("● VERSION OPTIMISÉE ●")
run.font.size = Pt(14)
run.font.bold = True
run.font.color.rgb = RGBColor(0, 128, 0)

doc.add_paragraph("\n\n\n")

# Informations projet dans un cadre élégant
table_cover = doc.add_table(rows=6, cols=2)
table_cover.alignment = WD_TABLE_ALIGNMENT.CENTER

# Style du tableau
for row in table_cover.rows:
    row.height = Cm(1)

data_cover = [
    ("CLIENT", "M. El Hadji Seikhou DIAO"),
    ("PROJET", "Construction Bâtiment R+2 N°645"),
    ("LOCALISATION", "Ndiobène, Thiès, Sénégal"),
    ("SURFACE", "675 m² (3 niveaux)"),
    ("DATE", "10 mars 2026"),
    ("RÉFÉRENCE", "GCBTP-DIAO-R2-2026"),
]

for i, (label, value) in enumerate(data_cover):
    row = table_cover.rows[i]
    cell_label = row.cells[0]
    cell_value = row.cells[1]
    
    # Cellule label (gauche)
    set_cell_background(cell_label, '0066CC')
    p = cell_label.paragraphs[0]
    p.text = label
    p.runs[0].font.bold = True
    p.runs[0].font.color.rgb = RGBColor(255, 255, 255)
    p.runs[0].font.size = Pt(11)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cell_label.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    
    # Cellule valeur (droite)
    set_cell_background(cell_value, 'F0F0F0')
    p = cell_value.paragraphs[0]
    p.text = value
    p.runs[0].font.size = Pt(11)
    p.runs[0].font.color.rgb = RGBColor(0, 0, 0)
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    cell_value.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

doc.add_paragraph("\n\n\n")

# Footer page de garde
footer_cover = doc.add_paragraph()
footer_cover.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = footer_cover.add_run("www.guindoconstruction.xyz\nDakar, Sénégal")
run.font.size = Pt(10)
run.font.italic = True
run.font.color.rgb = RGBColor(150, 150, 150)

# Nouvelle page
doc.add_page_break()

# ========== PAGE 2 : RÉCAPITULATIF ==========

# Titre section
titre_recap = doc.add_paragraph()
run = titre_recap.add_run("📊  RÉCAPITULATIF DES TRAVAUX")
run.font.size = Pt(18)
run.font.bold = True
run.font.color.rgb = RGBColor(0, 102, 204)

doc.add_paragraph()

# Note importante
note_box = doc.add_table(rows=1, cols=1)
cell_note = note_box.rows[0].cells[0]
set_cell_background(cell_note, 'FFFACD')
p = cell_note.paragraphs[0]
run = p.add_run("💡 OPTIMISATION : ")
run.font.bold = True
run.font.size = Pt(10)
run = p.add_run(
    "Ce devis utilise des matériaux locaux de qualité et des sections structurelles "
    "optimisées selon calculs précis. La sécurité et la conformité aux normes sont garanties."
)
run.font.size = Pt(10)
run.font.italic = True

doc.add_paragraph()

# Tableau récapitulatif principal
table_recap = doc.add_table(rows=8, cols=3)
table_recap.style = None  # Pas de style par défaut

# En-tête du tableau
hdr_cells = table_recap.rows[0].cells
labels_hdr = ['LOT', 'DÉSIGNATION', 'MONTANT HT (FCFA)']

for i, label in enumerate(labels_hdr):
    cell = hdr_cells[i]
    set_cell_background(cell, '0066CC')
    p = cell.paragraphs[0]
    p.text = label
    p.runs[0].font.bold = True
    p.runs[0].font.color.rgb = RGBColor(255, 255, 255)
    p.runs[0].font.size = Pt(12)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

# Données
lots_data = [
    ('1', 'FONDATIONS', '7 044 500', False),
    ('2', 'GROS ŒUVRE', '45 011 000', True),  # Highlight
    ('3', 'SECONDES ŒUVRES', '31 304 500', False),
    ('4', 'PLOMBERIE', '9 056 000', False),
    ('5', 'ÉLECTRICITÉ', '5 650 000', False),
    ('6', 'MENUISERIE', '8 365 000', False),
]

for i, (lot, design, montant, highlight) in enumerate(lots_data, start=1):
    row = table_recap.rows[i]
    
    # Numéro lot
    cell = row.cells[0]
    bg_color = 'E6F2FF' if i % 2 == 0 else 'FFFFFF'
    if highlight:
        bg_color = 'D4EDDA'  # Vert clair pour gros œuvre
    set_cell_background(cell, bg_color)
    p = cell.paragraphs[0]
    p.text = lot
    p.runs[0].font.bold = True
    p.runs[0].font.size = Pt(11)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    
    # Désignation
    cell = row.cells[1]
    set_cell_background(cell, bg_color)
    p = cell.paragraphs[0]
    p.text = design
    run = p.runs[0]
    run.font.size = Pt(11)
    if highlight:
        run.font.bold = True
        run.font.color.rgb = RGBColor(0, 128, 0)
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    
    # Montant
    cell = row.cells[2]
    set_cell_background(cell, bg_color)
    p = cell.paragraphs[0]
    p.text = montant
    run = p.runs[0]
    run.font.size = Pt(11)
    if highlight:
        run.font.bold = True
        run.font.color.rgb = RGBColor(0, 128, 0)
    p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

# Ligne TOTAL HT
row_total = table_recap.rows[7]
for cell in row_total.cells:
    set_cell_background(cell, '0066CC')

cell = row_total.cells[0]
cell.merge(row_total.cells[1])
p = cell.paragraphs[0]
p.text = "TOTAL HT"
p.runs[0].font.bold = True
p.runs[0].font.color.rgb = RGBColor(255, 255, 255)
p.runs[0].font.size = Pt(13)
p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

cell = row_total.cells[2]
p = cell.paragraphs[0]
p.text = "106 431 000"
p.runs[0].font.bold = True
p.runs[0].font.color.rgb = RGBColor(255, 255, 255)
p.runs[0].font.size = Pt(13)
p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER

doc.add_paragraph()

# Montants finaux dans un cadre élégant
table_final = doc.add_table(rows=4, cols=2)

# Total HT
row = table_final.rows[0]
set_cell_background(row.cells[0], 'F0F0F0')
set_cell_background(row.cells[1], 'F0F0F0')
row.cells[0].paragraphs[0].text = "TOTAL HT"
row.cells[0].paragraphs[0].runs[0].font.bold = True
row.cells[0].paragraphs[0].runs[0].font.size = Pt(11)
row.cells[1].paragraphs[0].text = "106 431 000 FCFA"
row.cells[1].paragraphs[0].runs[0].font.size = Pt(11)
row.cells[1].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT

# TVA
row = table_final.rows[1]
set_cell_background(row.cells[0], 'FFFFFF')
set_cell_background(row.cells[1], 'FFFFFF')
row.cells[0].paragraphs[0].text = "TVA (18%)"
row.cells[0].paragraphs[0].runs[0].font.size = Pt(11)
row.cells[1].paragraphs[0].text = "19 157 580 FCFA"
row.cells[1].paragraphs[0].runs[0].font.size = Pt(11)
row.cells[1].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT

# Total TTC
row = table_final.rows[2]
set_cell_background(row.cells[0], '0066CC')
set_cell_background(row.cells[1], '0066CC')
row.cells[0].paragraphs[0].text = "TOTAL TTC"
row.cells[0].paragraphs[0].runs[0].font.bold = True
row.cells[0].paragraphs[0].runs[0].font.color.rgb = RGBColor(255, 255, 255)
row.cells[0].paragraphs[0].runs[0].font.size = Pt(14)
row.cells[1].paragraphs[0].text = "125 588 580 FCFA"
row.cells[1].paragraphs[0].runs[0].font.bold = True
row.cells[1].paragraphs[0].runs[0].font.color.rgb = RGBColor(255, 255, 255)
row.cells[1].paragraphs[0].runs[0].font.size = Pt(14)
row.cells[1].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT

# Économie
row = table_final.rows[3]
set_cell_background(row.cells[0], 'D4EDDA')
set_cell_background(row.cells[1], 'D4EDDA')
row.cells[0].paragraphs[0].text = "💰 ÉCONOMIE RÉALISÉE"
row.cells[0].paragraphs[0].runs[0].font.bold = True
row.cells[0].paragraphs[0].runs[0].font.color.rgb = RGBColor(0, 128, 0)
row.cells[0].paragraphs[0].runs[0].font.size = Pt(11)
row.cells[1].paragraphs[0].text = "50 716 400 FCFA (29%)"
row.cells[1].paragraphs[0].runs[0].font.bold = True
row.cells[1].paragraphs[0].runs[0].font.color.rgb = RGBColor(0, 128, 0)
row.cells[1].paragraphs[0].runs[0].font.size = Pt(11)
row.cells[1].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.RIGHT

doc.add_paragraph("\n")

# Arrêté
arrete = doc.add_paragraph()
arrete.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = arrete.add_run("Arrêté le présent devis à la somme de :\n")
run.font.size = Pt(11)
run.font.italic = True

montant_lettres = doc.add_paragraph()
montant_lettres.alignment = WD_ALIGN_PARAGRAPH.CENTER
# Cadre autour du montant en lettres
table_montant = doc.add_table(rows=1, cols=1)
cell = table_montant.rows[0].cells[0]
set_cell_background(cell, 'FFFACD')
p = cell.paragraphs[0]
p.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = p.add_run(
    "CENT VINGT-CINQ MILLIONS CINQ CENT QUATRE-VINGT-HUIT MILLE\n"
    "CINQ CENT QUATRE-VINGTS (125 588 580) FRANCS CFA TTC"
)
run.font.size = Pt(12)
run.font.bold = True
run.font.color.rgb = RGBColor(0, 102, 204)

# Nouvelle page
doc.add_page_break()

# ========== PAGE 3 : OPTIMISATIONS ==========

titre_opt = doc.add_paragraph()
run = titre_opt.add_run("🔧  OPTIMISATIONS APPLIQUÉES")
run.font.size = Pt(18)
run.font.bold = True
run.font.color.rgb = RGBColor(0, 102, 204)

doc.add_paragraph()

# Tableau 3 colonnes pour les optimisations
table_opt = doc.add_table(rows=1, cols=3)

# En-têtes
headers_opt = ['TECHNIQUES', 'MATÉRIAUX', 'MAIN D\'ŒUVRE']
for i, hdr in enumerate(headers_opt):
    cell = table_opt.rows[0].cells[i]
    set_cell_background(cell, '0066CC')
    p = cell.paragraphs[0]
    p.text = hdr
    p.runs[0].font.bold = True
    p.runs[0].font.color.rgb = RGBColor(255, 255, 255)
    p.runs[0].font.size = Pt(12)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER

# Contenu optimisations
opt_tech = [
    "• Poteaux 20×20 cm",
    "• Dalles 12 cm",
    "• Béton 300 kg/m³",
    "• Ferraillage -33%",
    "• Cloisons 8 cm",
]

opt_mat = [
    "• Parpaings locaux",
    "• Carrelage standard",
    "• Menuiserie simple",
    "• Sanitaires standard",
    "• LED basiques",
]

opt_mo = [
    "• Tarifs locaux Thiès",
    "• Coffrage simplifié",
    "• Équipes locales",
    "",
    "",
]

row = table_opt.add_row()
for i, opts in enumerate([opt_tech, opt_mat, opt_mo]):
    cell = row.cells[i]
    set_cell_background(cell, 'F0F0F0')
    p = cell.paragraphs[0]
    p.text = "\n".join(opts)
    p.runs[0].font.size = Pt(10)
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    cell.vertical_alignment = WD_ALIGN_VERTICAL.TOP

doc.add_paragraph("\n")

# Garanties de qualité
titre_garanties = doc.add_paragraph()
run = titre_garanties.add_run("✅  GARANTIES DE QUALITÉ")
run.font.size = Pt(16)
run.font.bold = True
run.font.color.rgb = RGBColor(0, 128, 0)

garanties = [
    "✓ Conformité structurelle - Calculs validés par ingénieur",
    "✓ Matériaux certifiés - Normes UEMOA respectées",
    "✓ Étanchéité terrasse - Garantie 5 ans",
    "✓ Installation électrique - Conforme NFC 15-100",
    "✓ Garantie décennale - Selon réglementation",
]

for g in garanties:
    p = doc.add_paragraph(g, style='List Bullet')
    p.runs[0].font.size = Pt(11)
    p.runs[0].font.color.rgb = RGBColor(0, 128, 0)

doc.add_paragraph()

# Conditions
titre_cond = doc.add_paragraph()
run = titre_cond.add_run("📋  CONDITIONS")
run.font.size = Pt(16)
run.font.bold = True
run.font.color.rgb = RGBColor(0, 102, 204)

conditions = [
    ("Délai d'exécution", "12 à 14 mois"),
    ("Conditions de paiement", "Selon situations mensuelles"),
    ("Validité du devis", "60 jours"),
    ("Garantie", "Décennale"),
]

for titre, detail in conditions:
    p = doc.add_paragraph(style='List Bullet')
    run = p.add_run(f"{titre} : ")
    run.font.bold = True
    run.font.size = Pt(11)
    run = p.add_run(detail)
    run.font.size = Pt(11)

# Nouvelle page - Signatures
doc.add_page_break()

doc.add_paragraph("\n\n\n\n")

# Titre signatures
titre_sig = doc.add_paragraph()
titre_sig.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = titre_sig.add_run("SIGNATURES")
run.font.size = Pt(18)
run.font.bold = True
run.font.color.rgb = RGBColor(0, 102, 204)

doc.add_paragraph("\n\n")

# Tableau signatures
table_sig = doc.add_table(rows=5, cols=2)

# Client
set_cell_background(table_sig.rows[0].cells[0], '0066CC')
p = table_sig.rows[0].cells[0].paragraphs[0]
p.text = "LE CLIENT"
p.runs[0].font.bold = True
p.runs[0].font.color.rgb = RGBColor(255, 255, 255)
p.runs[0].font.size = Pt(12)
p.alignment = WD_ALIGN_PARAGRAPH.CENTER

table_sig.rows[1].cells[0].paragraphs[0].text = "M. El Hadji Seikhou DIAO"
table_sig.rows[1].cells[0].paragraphs[0].runs[0].font.size = Pt(11)
table_sig.rows[1].cells[0].paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER

table_sig.rows[2].cells[0].paragraphs[0].text = "\n\n\n"
table_sig.rows[3].cells[0].paragraphs[0].text = "Date : _______________"
table_sig.rows[3].cells[0].paragraphs[0].runs[0].font.size = Pt(10)

table_sig.rows[4].cells[0].paragraphs[0].text = "Signature :"
table_sig.rows[4].cells[0].paragraphs[0].runs[0].font.size = Pt(10)
table_sig.rows[4].cells[0].paragraphs[0].runs[0].font.bold = True

# Entreprise
set_cell_background(table_sig.rows[0].cells[1], '0066CC')
p = table_sig.rows[0].cells[1].paragraphs[0]
p.text = "L'ENTREPRISE"
p.runs[0].font.bold = True
p.runs[0].font.color.rgb = RGBColor(255, 255, 255)
p.runs[0].font.size = Pt(12)
p.alignment = WD_ALIGN_PARAGRAPH.CENTER

p = table_sig.rows[1].cells[1].paragraphs[0]
p.text = "GUINDO CONSTRUCTION BTP\nLe Directeur Général\nM. Mouhamed GUINDO"
p.runs[0].font.size = Pt(11)
p.alignment = WD_ALIGN_PARAGRAPH.CENTER

table_sig.rows[2].cells[1].paragraphs[0].text = "\n\n\n"
table_sig.rows[3].cells[1].paragraphs[0].text = "Date : _______________"
table_sig.rows[3].cells[1].paragraphs[0].runs[0].font.size = Pt(10)

table_sig.rows[4].cells[1].paragraphs[0].text = "Cachet et Signature :"
table_sig.rows[4].cells[1].paragraphs[0].runs[0].font.size = Pt(10)
table_sig.rows[4].cells[1].paragraphs[0].runs[0].font.bold = True

doc.add_paragraph("\n\n\n")

# Footer final
footer_final = doc.add_paragraph()
footer_final.alignment = WD_ALIGN_PARAGRAPH.CENTER
run = footer_final.add_run(
    "━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━\n"
    "GUINDO CONSTRUCTION BTP\n"
    "Bureau d'Études Techniques & Entreprise de Construction\n"
    "📧 contact@guindoconstruction.xyz | 🌐 www.guindoconstruction.xyz\n"
    "📍 Dakar, Sénégal\n"
    "━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━"
)
run.font.size = Pt(9)
run.font.color.rgb = RGBColor(100, 100, 100)
run.font.italic = True

# Enregistrer
output_path = "projets/devis-r2-client/devis/Devis_DIAO_R+2_GCBTP_PRO.docx"
os.makedirs(os.path.dirname(output_path), exist_ok=True)
doc.save(output_path)

print(f"✅ Devis Word PROFESSIONNEL créé : {output_path}")
print(f"📄 Taille : {os.path.getsize(output_path) / 1024:.1f} KB")
print("🎨 Design : Page de garde élégante + Tableaux colorés + Mise en page structurée")
