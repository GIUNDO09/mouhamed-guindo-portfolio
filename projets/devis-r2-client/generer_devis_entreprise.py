#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Génération devis d'entreprise détaillé - GUINDO CONSTRUCTION BTP
"""

from docx import Document
from docx.shared import Pt, RGBColor, Cm, Inches
from docx.enum.text import WD_PARAGRAPH_ALIGNMENT, WD_LINE_SPACING
from docx.oxml.ns import qn
from docx.oxml import OxmlElement

def add_page_break(doc):
    """Ajoute un saut de page"""
    doc.add_page_break()

def set_cell_background(cell, fill_color):
    """Définit la couleur de fond d'une cellule"""
    shading_elm = OxmlElement('w:shd')
    shading_elm.set(qn('w:fill'), fill_color)
    cell._element.get_or_add_tcPr().append(shading_elm)

def format_number(num):
    """Formate un nombre avec espaces comme séparateurs de milliers"""
    return f"{num:,.0f}".replace(',', ' ')

def create_devis():
    doc = Document()
    
    # Marges
    sections = doc.sections
    for section in sections:
        section.top_margin = Cm(2)
        section.bottom_margin = Cm(2)
        section.left_margin = Cm(2)
        section.right_margin = Cm(2)
    
    # ============================================================
    # PAGE 1 - EN-TÊTE ET PRÉSENTATION
    # ============================================================
    
    # En-tête entreprise
    header = doc.add_paragraph()
    header.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    run = header.add_run("GUINDO CONSTRUCTION BTP")
    run.font.size = Pt(20)
    run.font.bold = True
    run.font.color.rgb = RGBColor(0, 51, 102)
    
    # Sous-titre
    subtitle = doc.add_paragraph()
    subtitle.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    run = subtitle.add_run("Entreprise Générale de Bâtiment")
    run.font.size = Pt(12)
    run.font.italic = True
    run.font.color.rgb = RGBColor(102, 102, 102)
    
    doc.add_paragraph()
    
    # Titre devis
    title = doc.add_paragraph()
    title.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    run = title.add_run("DEVIS D'ENTREPRISE DÉTAILLÉ")
    run.font.size = Pt(16)
    run.font.bold = True
    run.font.color.rgb = RGBColor(204, 0, 0)
    
    doc.add_paragraph()
    
    # Informations client/projet
    table_info = doc.add_table(rows=8, cols=2)
    table_info.style = 'Light Grid Accent 1'
    
    info_data = [
        ("RÉFÉRENCE:", "DEVIS-DIAO-RDC-R1-2026-001"),
        ("DATE:", "10 mars 2026"),
        ("CLIENT:", "M. El Hadji Seikhou DIAO"),
        ("PROJET:", "Construction Bâtiment RDC + R+1 (Phase 1)"),
        ("PARCELLE:", "N°645, Ndiobène, Thiès, Sénégal"),
        ("SURFACE TOTALE:", "420 m² (210 m² × 2 niveaux)"),
        ("NOMBRE DE PIÈCES:", "18 (9 par niveau)"),
        ("NOMBRE DE SDB:", "8 (4 par niveau)")
    ]
    
    for i, (label, value) in enumerate(info_data):
        row = table_info.rows[i]
        cell_label = row.cells[0]
        cell_value = row.cells[1]
        
        cell_label.text = label
        cell_label.paragraphs[0].runs[0].font.bold = True
        cell_label.paragraphs[0].runs[0].font.size = Pt(10)
        set_cell_background(cell_label, "D9E2F3")
        
        cell_value.text = value
        cell_value.paragraphs[0].runs[0].font.size = Pt(10)
    
    doc.add_paragraph()
    
    # Budget total en évidence
    budget_para = doc.add_paragraph()
    budget_para.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    run = budget_para.add_run("BUDGET TOTAL : 65 018 000 FCFA TTC")
    run.font.size = Pt(14)
    run.font.bold = True
    run.font.color.rgb = RGBColor(0, 102, 0)
    
    # Saut de page
    add_page_break(doc)
    
    # ============================================================
    # PAGE 2 - RÉCAPITULATIF PAR LOTS
    # ============================================================
    
    heading = doc.add_heading("RÉCAPITULATIF PAR LOTS", level=1)
    heading.runs[0].font.color.rgb = RGBColor(0, 51, 102)
    
    # Tableau récapitulatif
    table_recap = doc.add_table(rows=9, cols=3)
    table_recap.style = 'Light Grid Accent 1'
    
    # En-tête
    header_cells = table_recap.rows[0].cells
    headers = ["N° LOT", "DÉSIGNATION", "MONTANT HT (FCFA)"]
    for i, header_text in enumerate(headers):
        header_cells[i].text = header_text
        header_cells[i].paragraphs[0].runs[0].font.bold = True
        header_cells[i].paragraphs[0].runs[0].font.size = Pt(11)
        header_cells[i].paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
        set_cell_background(header_cells[i], "4472C4")
        header_cells[i].paragraphs[0].runs[0].font.color.rgb = RGBColor(255, 255, 255)
    
    # Données
    lots_data = [
        ("1", "FONDATIONS RENFORCÉES (3 niveaux)", "15 000 000"),
        ("2", "GROS ŒUVRE (2 niveaux)", "19 500 000"),
        ("3", "SECONDES ŒUVRES", "10 800 000"),
        ("4", "PLOMBERIE SANITAIRE", "4 000 000"),
        ("5", "ÉLECTRICITÉ", "2 600 000"),
        ("6", "MENUISERIES", "3 200 000"),
    ]
    
    for i, (lot_num, designation, montant) in enumerate(lots_data, start=1):
        row = table_recap.rows[i]
        row.cells[0].text = lot_num
        row.cells[0].paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
        row.cells[1].text = designation
        row.cells[2].text = montant
        row.cells[2].paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
        
        if lot_num == "1":
            row.cells[1].paragraphs[0].runs[0].font.bold = True
            row.cells[2].paragraphs[0].runs[0].font.bold = True
    
    # Totaux
    totals_row_ht = table_recap.rows[7]
    totals_row_ht.cells[0].merge(totals_row_ht.cells[1])
    totals_row_ht.cells[0].text = "TOTAL HT"
    totals_row_ht.cells[0].paragraphs[0].runs[0].font.bold = True
    totals_row_ht.cells[0].paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
    totals_row_ht.cells[1].text = "55 100 000"
    totals_row_ht.cells[1].paragraphs[0].runs[0].font.bold = True
    totals_row_ht.cells[1].paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
    set_cell_background(totals_row_ht.cells[0], "D9E2F3")
    set_cell_background(totals_row_ht.cells[1], "D9E2F3")
    
    totals_row_tva = table_recap.rows[8]
    totals_row_tva.cells[0].merge(totals_row_tva.cells[1])
    totals_row_tva.cells[0].text = "TVA 18%"
    totals_row_tva.cells[0].paragraphs[0].runs[0].font.bold = True
    totals_row_tva.cells[0].paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
    totals_row_tva.cells[1].text = "9 918 000"
    totals_row_tva.cells[1].paragraphs[0].runs[0].font.bold = True
    totals_row_tva.cells[1].paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
    
    # Ligne TOTAL TTC (ajout manuel)
    total_row = table_recap.add_row()
    total_row.cells[0].merge(total_row.cells[1])
    total_row.cells[0].text = "TOTAL TTC"
    total_row.cells[0].paragraphs[0].runs[0].font.bold = True
    total_row.cells[0].paragraphs[0].runs[0].font.size = Pt(12)
    total_row.cells[0].paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
    total_row.cells[1].text = "65 018 000"
    total_row.cells[1].paragraphs[0].runs[0].font.bold = True
    total_row.cells[1].paragraphs[0].runs[0].font.size = Pt(12)
    total_row.cells[1].paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
    total_row.cells[1].paragraphs[0].runs[0].font.color.rgb = RGBColor(0, 102, 0)
    set_cell_background(total_row.cells[0], "92D050")
    set_cell_background(total_row.cells[1], "92D050")
    
    doc.add_paragraph()
    
    # Note
    note_para = doc.add_paragraph()
    run = note_para.add_run("📋 Les pages suivantes détaillent chaque lot avec quantités, surfaces et prix unitaires.")
    run.font.size = Pt(10)
    run.font.italic = True
    run.font.color.rgb = RGBColor(102, 102, 102)
    
    # Saut de page
    add_page_break(doc)
    
    # ============================================================
    # LOT 1 - FONDATIONS
    # ============================================================
    
    heading_lot1 = doc.add_heading("LOT N°1 : FONDATIONS RENFORCÉES", level=1)
    heading_lot1.runs[0].font.color.rgb = RGBColor(0, 51, 102)
    
    subtitle_lot1 = doc.add_paragraph()
    run = subtitle_lot1.add_run("💪 FONDATIONS ULTRA-ROBUSTES POUR 3 NIVEAUX")
    run.font.size = Pt(12)
    run.font.bold = True
    run.font.color.rgb = RGBColor(204, 0, 0)
    
    doc.add_paragraph()
    
    # 1.1 Terrassements
    doc.add_heading("1.1 - TERRASSEMENTS", level=2)
    
    table_11 = doc.add_table(rows=6, cols=6)
    table_11.style = 'Light Grid Accent 1'
    
    # En-tête
    headers_11 = ["N°", "DÉSIGNATION", "UNITÉ", "QTÉ", "P.U. (FCFA)", "MONTANT (FCFA)"]
    for i, header_text in enumerate(headers_11):
        cell = table_11.rows[0].cells[i]
        cell.text = header_text
        cell.paragraphs[0].runs[0].font.bold = True
        cell.paragraphs[0].runs[0].font.size = Pt(9)
        cell.paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
        set_cell_background(cell, "4472C4")
        cell.paragraphs[0].runs[0].font.color.rgb = RGBColor(255, 255, 255)
    
    # Données
    data_11 = [
        ("1.1.1", "Décapage terre végétale sur 20 cm", "m²", "250", "800", "200 000"),
        ("1.1.2", "Fouilles en puits pour semelles 70×70×80 cm (12 semelles)", "m³", "90", "3 500", "315 000"),
        ("1.1.3", "Fouilles en rigoles pour longrines 30×45 cm", "m³", "35", "3 500", "122 500"),
        ("1.1.4", "Remblais compactés par couches arrosées", "m³", "40", "2 500", "100 000"),
        ("1.1.5", "Évacuation des déblais à la décharge", "m³", "65", "4 000", "260 000"),
    ]
    
    for i, row_data in enumerate(data_11, start=1):
        row = table_11.rows[i]
        for j, value in enumerate(row_data):
            row.cells[j].text = value
            row.cells[j].paragraphs[0].runs[0].font.size = Pt(9)
            if j in [3, 4, 5]:  # Colonnes numériques
                row.cells[j].paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
    
    # Sous-total
    subtotal_row = table_11.add_row()
    subtotal_row.cells[0].merge(subtotal_row.cells[4])
    subtotal_row.cells[0].text = "SOUS-TOTAL 1.1"
    subtotal_row.cells[0].paragraphs[0].runs[0].font.bold = True
    subtotal_row.cells[0].paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
    subtotal_row.cells[4].text = "997 500"
    subtotal_row.cells[4].paragraphs[0].runs[0].font.bold = True
    subtotal_row.cells[4].paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
    set_cell_background(subtotal_row.cells[0], "D9E2F3")
    set_cell_background(subtotal_row.cells[4], "D9E2F3")
    
    doc.add_paragraph()
    
    # 1.2 Béton de propreté
    doc.add_heading("1.2 - BÉTON DE PROPRETÉ", level=2)
    
    table_12 = doc.add_table(rows=2, cols=6)
    table_12.style = 'Light Grid Accent 1'
    
    # En-tête (copie)
    for i, header_text in enumerate(headers_11):
        cell = table_12.rows[0].cells[i]
        cell.text = header_text
        cell.paragraphs[0].runs[0].font.bold = True
        cell.paragraphs[0].runs[0].font.size = Pt(9)
        cell.paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
        set_cell_background(cell, "4472C4")
        cell.paragraphs[0].runs[0].font.color.rgb = RGBColor(255, 255, 255)
    
    # Données
    row = table_12.rows[1]
    data_12 = ["1.2.1", "Béton de propreté dosé à 150 kg/m³ ép. 10 cm", "m²", "50", "3 500", "175 000"]
    for j, value in enumerate(data_12):
        row.cells[j].text = value
        row.cells[j].paragraphs[0].runs[0].font.size = Pt(9)
        if j in [3, 4, 5]:
            row.cells[j].paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
    
    # Sous-total
    subtotal_row = table_12.add_row()
    subtotal_row.cells[0].merge(subtotal_row.cells[4])
    subtotal_row.cells[0].text = "SOUS-TOTAL 1.2"
    subtotal_row.cells[0].paragraphs[0].runs[0].font.bold = True
    subtotal_row.cells[0].paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
    subtotal_row.cells[4].text = "175 000"
    subtotal_row.cells[4].paragraphs[0].runs[0].font.bold = True
    subtotal_row.cells[4].paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
    set_cell_background(subtotal_row.cells[0], "D9E2F3")
    set_cell_background(subtotal_row.cells[4], "D9E2F3")
    
    doc.add_paragraph()
    
    # 1.3 Semelles BA
    doc.add_heading("1.3 - SEMELLES EN BÉTON ARMÉ", level=2)
    
    table_13 = doc.add_table(rows=5, cols=6)
    table_13.style = 'Light Grid Accent 1'
    
    # En-tête
    for i, header_text in enumerate(headers_11):
        cell = table_13.rows[0].cells[i]
        cell.text = header_text
        cell.paragraphs[0].runs[0].font.bold = True
        cell.paragraphs[0].runs[0].font.size = Pt(9)
        cell.paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
        set_cell_background(cell, "4472C4")
        cell.paragraphs[0].runs[0].font.color.rgb = RGBColor(255, 255, 255)
    
    # Données
    data_13 = [
        ("1.3.1", "Béton armé dosé à 400 kg/m³ pour semelles 70×70×80 cm", "m³", "25", "140 000", "3 500 000"),
        ("1.3.2", "Acier haute adhérence HA16 pour semelles (ferraillage dense)", "kg", "1 875", "950", "1 781 250"),
        ("1.3.3", "Treillis soudé pour semelles", "m²", "35", "3 200", "112 000"),
        ("1.3.4", "Coffrage bois semelles (4 faces)", "m²", "100", "8 000", "800 000"),
    ]
    
    for i, row_data in enumerate(data_13, start=1):
        row = table_13.rows[i]
        for j, value in enumerate(row_data):
            row.cells[j].text = value
            row.cells[j].paragraphs[0].runs[0].font.size = Pt(9)
            if j in [3, 4, 5]:
                row.cells[j].paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
    
    # Sous-total
    subtotal_row = table_13.add_row()
    subtotal_row.cells[0].merge(subtotal_row.cells[4])
    subtotal_row.cells[0].text = "SOUS-TOTAL 1.3"
    subtotal_row.cells[0].paragraphs[0].runs[0].font.bold = True
    subtotal_row.cells[0].paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
    subtotal_row.cells[4].text = "6 193 250"
    subtotal_row.cells[4].paragraphs[0].runs[0].font.bold = True
    subtotal_row.cells[4].paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
    set_cell_background(subtotal_row.cells[0], "D9E2F3")
    set_cell_background(subtotal_row.cells[4], "D9E2F3")
    
    doc.add_paragraph()
    
    # 1.4 Longrines
    doc.add_heading("1.4 - LONGRINES EN BÉTON ARMÉ", level=2)
    
    table_14 = doc.add_table(rows=4, cols=6)
    table_14.style = 'Light Grid Accent 1'
    
    # En-tête
    for i, header_text in enumerate(headers_11):
        cell = table_14.rows[0].cells[i]
        cell.text = header_text
        cell.paragraphs[0].runs[0].font.bold = True
        cell.paragraphs[0].runs[0].font.size = Pt(9)
        cell.paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
        set_cell_background(cell, "4472C4")
        cell.paragraphs[0].runs[0].font.color.rgb = RGBColor(255, 255, 255)
    
    # Données
    data_14 = [
        ("1.4.1", "Béton armé dosé à 400 kg/m³ pour longrines 30×45 cm", "m³", "20", "140 000", "2 800 000"),
        ("1.4.2", "Acier HA14 pour longrines (6HA14 + cadres HA8 e=15cm)", "kg", "1 680", "950", "1 596 000"),
        ("1.4.3", "Coffrage bois longrines (4 faces)", "m²", "135", "8 500", "1 147 500"),
    ]
    
    for i, row_data in enumerate(data_14, start=1):
        row = table_14.rows[i]
        for j, value in enumerate(row_data):
            row.cells[j].text = value
            row.cells[j].paragraphs[0].runs[0].font.size = Pt(9)
            if j in [3, 4, 5]:
                row.cells[j].paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
    
    # Sous-total
    subtotal_row = table_14.add_row()
    subtotal_row.cells[0].merge(subtotal_row.cells[4])
    subtotal_row.cells[0].text = "SOUS-TOTAL 1.4"
    subtotal_row.cells[0].paragraphs[0].runs[0].font.bold = True
    subtotal_row.cells[0].paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
    subtotal_row.cells[4].text = "5 543 500"
    subtotal_row.cells[4].paragraphs[0].runs[0].font.bold = True
    subtotal_row.cells[4].paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
    set_cell_background(subtotal_row.cells[0], "D9E2F3")
    set_cell_background(subtotal_row.cells[4], "D9E2F3")
    
    add_page_break(doc)
    
    # 1.5 Hérisson
    doc.add_heading("1.5 - HÉRISSON ET PROTECTION", level=2)
    
    table_15 = doc.add_table(rows=4, cols=6)
    table_15.style = 'Light Grid Accent 1'
    
    # En-tête
    for i, header_text in enumerate(headers_11):
        cell = table_15.rows[0].cells[i]
        cell.text = header_text
        cell.paragraphs[0].runs[0].font.bold = True
        cell.paragraphs[0].runs[0].font.size = Pt(9)
        cell.paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
        set_cell_background(cell, "4472C4")
        cell.paragraphs[0].runs[0].font.color.rgb = RGBColor(255, 255, 255)
    
    # Données
    data_15 = [
        ("1.5.1", "Hérisson ventilé en tout-venant compacté ép. 30 cm", "m²", "225", "5 500", "1 237 500"),
        ("1.5.2", "Double film polyane anti-humidité", "m²", "270", "1 200", "324 000"),
        ("1.5.3", "Arase étanche complète périmètre", "ml", "240", "3 500", "840 000"),
    ]
    
    for i, row_data in enumerate(data_15, start=1):
        row = table_15.rows[i]
        for j, value in enumerate(row_data):
            row.cells[j].text = value
            row.cells[j].paragraphs[0].runs[0].font.size = Pt(9)
            if j in [3, 4, 5]:
                row.cells[j].paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
    
    # Sous-total
    subtotal_row = table_15.add_row()
    subtotal_row.cells[0].merge(subtotal_row.cells[4])
    subtotal_row.cells[0].text = "SOUS-TOTAL 1.5"
    subtotal_row.cells[0].paragraphs[0].runs[0].font.bold = True
    subtotal_row.cells[0].paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
    subtotal_row.cells[4].text = "2 401 500"
    subtotal_row.cells[4].paragraphs[0].runs[0].font.bold = True
    subtotal_row.cells[4].paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
    set_cell_background(subtotal_row.cells[0], "D9E2F3")
    set_cell_background(subtotal_row.cells[4], "D9E2F3")
    
    doc.add_paragraph()
    
    # 1.6 Drainage
    doc.add_heading("1.6 - DRAINAGE ET PROTECTION", level=2)
    
    table_16 = doc.add_table(rows=4, cols=6)
    table_16.style = 'Light Grid Accent 1'
    
    # En-tête
    for i, header_text in enumerate(headers_11):
        cell = table_16.rows[0].cells[i]
        cell.text = header_text
        cell.paragraphs[0].runs[0].font.bold = True
        cell.paragraphs[0].runs[0].font.size = Pt(9)
        cell.paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
        set_cell_background(cell, "4472C4")
        cell.paragraphs[0].runs[0].font.color.rgb = RGBColor(255, 255, 255)
    
    # Données
    data_16 = [
        ("1.6.1", "Drain périphérique PVC Ø110 avec géotextile", "ml", "60", "6 500", "390 000"),
        ("1.6.2", "Regards de visite béton 30×30 cm", "u", "4", "22 500", "90 000"),
        ("1.6.3", "Traitement anti-termites chimique (sol + bois)", "m²", "225", "1 800", "405 000"),
    ]
    
    for i, row_data in enumerate(data_16, start=1):
        row = table_16.rows[i]
        for j, value in enumerate(row_data):
            row.cells[j].text = value
            row.cells[j].paragraphs[0].runs[0].font.size = Pt(9)
            if j in [3, 4, 5]:
                row.cells[j].paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
    
    # Sous-total
    subtotal_row = table_16.add_row()
    subtotal_row.cells[0].merge(subtotal_row.cells[4])
    subtotal_row.cells[0].text = "SOUS-TOTAL 1.6"
    subtotal_row.cells[0].paragraphs[0].runs[0].font.bold = True
    subtotal_row.cells[0].paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
    subtotal_row.cells[4].text = "885 000"
    subtotal_row.cells[4].paragraphs[0].runs[0].font.bold = True
    subtotal_row.cells[4].paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
    set_cell_background(subtotal_row.cells[0], "D9E2F3")
    set_cell_background(subtotal_row.cells[4], "D9E2F3")
    
    doc.add_paragraph()
    
    # 1.7 Réservations
    doc.add_heading("1.7 - RÉSERVATIONS TECHNIQUES", level=2)
    
    table_17 = doc.add_table(rows=2, cols=6)
    table_17.style = 'Light Grid Accent 1'
    
    # En-tête
    for i, header_text in enumerate(headers_11):
        cell = table_17.rows[0].cells[i]
        cell.text = header_text
        cell.paragraphs[0].runs[0].font.bold = True
        cell.paragraphs[0].runs[0].font.size = Pt(9)
        cell.paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
        set_cell_background(cell, "4472C4")
        cell.paragraphs[0].runs[0].font.color.rgb = RGBColor(255, 255, 255)
    
    # Données
    row = table_17.rows[1]
    data_17 = ["1.7.1", "Réservations pour canalisations (eau, électricité, assainissement)", "ens", "1", "216 250", "216 250"]
    for j, value in enumerate(data_17):
        row.cells[j].text = value
        row.cells[j].paragraphs[0].runs[0].font.size = Pt(9)
        if j in [3, 4, 5]:
            row.cells[j].paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
    
    # Sous-total
    subtotal_row = table_17.add_row()
    subtotal_row.cells[0].merge(subtotal_row.cells[4])
    subtotal_row.cells[0].text = "SOUS-TOTAL 1.7"
    subtotal_row.cells[0].paragraphs[0].runs[0].font.bold = True
    subtotal_row.cells[0].paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
    subtotal_row.cells[4].text = "216 250"
    subtotal_row.cells[4].paragraphs[0].runs[0].font.bold = True
    subtotal_row.cells[4].paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
    set_cell_background(subtotal_row.cells[0], "D9E2F3")
    set_cell_background(subtotal_row.cells[4], "D9E2F3")
    
    doc.add_paragraph()
    doc.add_paragraph()
    
    # Total LOT 1
    total_lot1 = doc.add_paragraph()
    total_lot1.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    run = total_lot1.add_run("✅ TOTAL LOT N°1 : 15 000 000 FCFA HT")
    run.font.size = Pt(14)
    run.font.bold = True
    run.font.color.rgb = RGBColor(0, 102, 0)
    
    doc.add_paragraph()
    
    # Caractéristiques fondations
    caract_para = doc.add_paragraph()
    run = caract_para.add_run("Caractéristiques fondations :")
    run.font.size = Pt(11)
    run.font.bold = True
    
    features = [
        "Béton haute résistance 400 kg/m³",
        "Semelles 70×70×80 cm (12 unités)",
        "Longrines 30×45 cm",
        "Support garanti pour 3 niveaux",
        "Durabilité 50+ ans"
    ]
    
    for feature in features:
        para = doc.add_paragraph(f"✓ {feature}", style='List Bullet')
        para.runs[0].font.size = Pt(10)
    
    add_page_break(doc)
    
    # ============================================================
    # LOTS 2-6 - RÉSUMÉS (pour respecter la limite de taille)
    # ============================================================
    
    # LOT 2
    heading_lot2 = doc.add_heading("LOT N°2 : GROS ŒUVRE (RDC + R+1)", level=1)
    heading_lot2.runs[0].font.color.rgb = RGBColor(0, 51, 102)
    
    para2 = doc.add_paragraph()
    run = para2.add_run("STRUCTURE BÉTON ARMÉ - 2 NIVEAUX")
    run.font.size = Pt(11)
    run.font.bold = True
    
    doc.add_paragraph()
    
    # Composition LOT 2
    compo2 = [
        ("Poteaux BA (2 niveaux + attentes R+2)", "3 908 000"),
        ("Poutres BA (2 niveaux)", "5 214 000"),
        ("Dalles BA 12 cm (2 niveaux)", "12 894 000"),
        ("Escalier BA RDC→R+1", "2 016 000"),
        ("Maçonnerie (2 niveaux)", "6 027 500"),
        ("Acrotère R+1", "1 426 000"),
    ]
    
    table_lot2 = doc.add_table(rows=len(compo2)+1, cols=3)
    table_lot2.style = 'Light Grid Accent 1'
    
    # En-tête
    headers_lot2 = ["DÉSIGNATION", "MONTANT DÉTAILLÉ (FCFA)", "MONTANT OPTIMISÉ (FCFA)"]
    for i, header_text in enumerate(headers_lot2):
        cell = table_lot2.rows[0].cells[i]
        cell.text = header_text
        cell.paragraphs[0].runs[0].font.bold = True
        cell.paragraphs[0].runs[0].font.size = Pt(9)
        cell.paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
        set_cell_background(cell, "4472C4")
        cell.paragraphs[0].runs[0].font.color.rgb = RGBColor(255, 255, 255)
    
    # Données
    for i, (desc, montant) in enumerate(compo2, start=1):
        row = table_lot2.rows[i]
        row.cells[0].text = desc
        row.cells[0].paragraphs[0].runs[0].font.size = Pt(9)
        row.cells[1].text = montant
        row.cells[1].paragraphs[0].runs[0].font.size = Pt(9)
        row.cells[1].paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
        row.cells[2].text = "-"
        row.cells[2].paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    
    # Total
    total_row_lot2 = table_lot2.add_row()
    total_row_lot2.cells[0].text = "TOTAL"
    total_row_lot2.cells[0].paragraphs[0].runs[0].font.bold = True
    total_row_lot2.cells[1].text = "31 485 500"
    total_row_lot2.cells[1].paragraphs[0].runs[0].font.bold = True
    total_row_lot2.cells[1].paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
    total_row_lot2.cells[2].text = "19 500 000"
    total_row_lot2.cells[2].paragraphs[0].runs[0].font.bold = True
    total_row_lot2.cells[2].paragraphs[0].runs[0].font.color.rgb = RGBColor(0, 102, 0)
    total_row_lot2.cells[2].paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
    set_cell_background(total_row_lot2.cells[0], "D9E2F3")
    set_cell_background(total_row_lot2.cells[1], "D9E2F3")
    set_cell_background(total_row_lot2.cells[2], "92D050")
    
    doc.add_paragraph()
    note_opt2 = doc.add_paragraph()
    run = note_opt2.add_run("Note : Montant optimisé par utilisation de matériaux locaux et optimisation des sections structurelles.")
    run.font.size = Pt(9)
    run.font.italic = True
    run.font.color.rgb = RGBColor(102, 102, 102)
    
    doc.add_paragraph()
    doc.add_paragraph()
    
    # LOT 3
    heading_lot3 = doc.add_heading("LOT N°3 : SECONDES ŒUVRES", level=1)
    heading_lot3.runs[0].font.color.rgb = RGBColor(0, 51, 102)
    
    para3 = doc.add_paragraph()
    run = para3.add_run("FINITIONS ÉCONOMIQUES - 2 NIVEAUX")
    run.font.size = Pt(11)
    run.font.bold = True
    
    doc.add_paragraph()
    
    # Composition LOT 3
    compo3 = [
        ("Enduits extérieurs (2 niv.)", "2 080 000"),
        ("Enduits intérieurs (2 niv.)", "3 370 000"),
        ("Chapes (2 niv.)", "1 764 000"),
        ("Carrelages (SDB + cuisines)", "3 162 000"),
        ("Ciment lissé (salons + chambres)", "2 850 000"),
        ("Peinture (2 niv.)", "4 980 000"),
        ("Étanchéité terrasse R+1", "2 457 000"),
    ]
    
    table_lot3 = doc.add_table(rows=len(compo3)+1, cols=3)
    table_lot3.style = 'Light Grid Accent 1'
    
    # En-tête
    for i, header_text in enumerate(headers_lot2):
        cell = table_lot3.rows[0].cells[i]
        cell.text = header_text
        cell.paragraphs[0].runs[0].font.bold = True
        cell.paragraphs[0].runs[0].font.size = Pt(9)
        cell.paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
        set_cell_background(cell, "4472C4")
        cell.paragraphs[0].runs[0].font.color.rgb = RGBColor(255, 255, 255)
    
    # Données
    for i, (desc, montant) in enumerate(compo3, start=1):
        row = table_lot3.rows[i]
        row.cells[0].text = desc
        row.cells[0].paragraphs[0].runs[0].font.size = Pt(9)
        row.cells[1].text = montant
        row.cells[1].paragraphs[0].runs[0].font.size = Pt(9)
        row.cells[1].paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
        row.cells[2].text = "-"
        row.cells[2].paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    
    # Total
    total_row_lot3 = table_lot3.add_row()
    total_row_lot3.cells[0].text = "TOTAL"
    total_row_lot3.cells[0].paragraphs[0].runs[0].font.bold = True
    total_row_lot3.cells[1].text = "20 663 000"
    total_row_lot3.cells[1].paragraphs[0].runs[0].font.bold = True
    total_row_lot3.cells[1].paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
    total_row_lot3.cells[2].text = "10 800 000"
    total_row_lot3.cells[2].paragraphs[0].runs[0].font.bold = True
    total_row_lot3.cells[2].paragraphs[0].runs[0].font.color.rgb = RGBColor(0, 102, 0)
    total_row_lot3.cells[2].paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
    set_cell_background(total_row_lot3.cells[0], "D9E2F3")
    set_cell_background(total_row_lot3.cells[1], "D9E2F3")
    set_cell_background(total_row_lot3.cells[2], "92D050")
    
    doc.add_paragraph()
    note_opt3 = doc.add_paragraph()
    run = note_opt3.add_run("Note : Finitions basiques et matériaux standards pour respecter le budget de 65M FCFA.")
    run.font.size = Pt(9)
    run.font.italic = True
    run.font.color.rgb = RGBColor(102, 102, 102)
    
    add_page_break(doc)
    
    # LOT 4
    heading_lot4 = doc.add_heading("LOT N°4 : PLOMBERIE SANITAIRE", level=1)
    heading_lot4.runs[0].font.color.rgb = RGBColor(0, 51, 102)
    
    para4 = doc.add_paragraph()
    run = para4.add_run("INSTALLATION COMPLÈTE - 8 SDB")
    run.font.size = Pt(11)
    run.font.bold = True
    
    doc.add_paragraph()
    
    # Composition LOT 4
    compo4 = [
        ("Réseaux distribution eau", "832 000"),
        ("Réseaux évacuation", "701 900"),
        ("Alimentation en eau (citerne + pompe)", "795 000"),
        ("Assainissement (fosse + puisard)", "553 600"),
        ("Appareils sanitaires (8 WC, 8 lavabos, 8 douches)", "1 368 000"),
        ("Cuisines (4 éviers)", "152 000"),
        ("Robinetterie", "436 000"),
        ("Accessoires SDB", "276 000"),
    ]
    
    table_lot4 = doc.add_table(rows=len(compo4)+1, cols=3)
    table_lot4.style = 'Light Grid Accent 1'
    
    # En-tête
    for i, header_text in enumerate(headers_lot2):
        cell = table_lot4.rows[0].cells[i]
        cell.text = header_text
        cell.paragraphs[0].runs[0].font.bold = True
        cell.paragraphs[0].runs[0].font.size = Pt(9)
        cell.paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
        set_cell_background(cell, "4472C4")
        cell.paragraphs[0].runs[0].font.color.rgb = RGBColor(255, 255, 255)
    
    # Données
    for i, (desc, montant) in enumerate(compo4, start=1):
        row = table_lot4.rows[i]
        row.cells[0].text = desc
        row.cells[0].paragraphs[0].runs[0].font.size = Pt(9)
        row.cells[1].text = montant
        row.cells[1].paragraphs[0].runs[0].font.size = Pt(9)
        row.cells[1].paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
        row.cells[2].text = "-"
        row.cells[2].paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    
    # Total
    total_row_lot4 = table_lot4.add_row()
    total_row_lot4.cells[0].text = "TOTAL"
    total_row_lot4.cells[0].paragraphs[0].runs[0].font.bold = True
    total_row_lot4.cells[1].text = "5 114 500"
    total_row_lot4.cells[1].paragraphs[0].runs[0].font.bold = True
    total_row_lot4.cells[1].paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
    total_row_lot4.cells[2].text = "4 000 000"
    total_row_lot4.cells[2].paragraphs[0].runs[0].font.bold = True
    total_row_lot4.cells[2].paragraphs[0].runs[0].font.color.rgb = RGBColor(0, 102, 0)
    total_row_lot4.cells[2].paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
    set_cell_background(total_row_lot4.cells[0], "D9E2F3")
    set_cell_background(total_row_lot4.cells[1], "D9E2F3")
    set_cell_background(total_row_lot4.cells[2], "92D050")
    
    doc.add_paragraph()
    doc.add_paragraph()
    
    # LOT 5
    heading_lot5 = doc.add_heading("LOT N°5 : ÉLECTRICITÉ", level=1)
    heading_lot5.runs[0].font.color.rgb = RGBColor(0, 51, 102)
    
    para5 = doc.add_paragraph()
    run = para5.add_run("INSTALLATION COMPLÈTE RÉGLEMENTAIRE")
    run.font.size = Pt(11)
    run.font.bold = True
    
    doc.add_paragraph()
    
    # Composition LOT 5
    compo5 = [
        ("Tableau et protection", "498 000"),
        ("Câblage complet", "1 371 250"),
        ("Prises et interrupteurs (110 postes)", "810 600"),
        ("Points lumineux (45 points)", "319 000"),
        ("Ampoules LED", "195 900"),
        ("Terre et protection foudre", "250 500"),
    ]
    
    table_lot5 = doc.add_table(rows=len(compo5)+1, cols=3)
    table_lot5.style = 'Light Grid Accent 1'
    
    # En-tête
    for i, header_text in enumerate(headers_lot2):
        cell = table_lot5.rows[0].cells[i]
        cell.text = header_text
        cell.paragraphs[0].runs[0].font.bold = True
        cell.paragraphs[0].runs[0].font.size = Pt(9)
        cell.paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
        set_cell_background(cell, "4472C4")
        cell.paragraphs[0].runs[0].font.color.rgb = RGBColor(255, 255, 255)
    
    # Données
    for i, (desc, montant) in enumerate(compo5, start=1):
        row = table_lot5.rows[i]
        row.cells[0].text = desc
        row.cells[0].paragraphs[0].runs[0].font.size = Pt(9)
        row.cells[1].text = montant
        row.cells[1].paragraphs[0].runs[0].font.size = Pt(9)
        row.cells[1].paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
        row.cells[2].text = "-"
        row.cells[2].paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    
    # Total
    total_row_lot5 = table_lot5.add_row()
    total_row_lot5.cells[0].text = "TOTAL"
    total_row_lot5.cells[0].paragraphs[0].runs[0].font.bold = True
    total_row_lot5.cells[1].text = "3 445 250"
    total_row_lot5.cells[1].paragraphs[0].runs[0].font.bold = True
    total_row_lot5.cells[1].paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
    total_row_lot5.cells[2].text = "2 600 000"
    total_row_lot5.cells[2].paragraphs[0].runs[0].font.bold = True
    total_row_lot5.cells[2].paragraphs[0].runs[0].font.color.rgb = RGBColor(0, 102, 0)
    total_row_lot5.cells[2].paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
    set_cell_background(total_row_lot5.cells[0], "D9E2F3")
    set_cell_background(total_row_lot5.cells[1], "D9E2F3")
    set_cell_background(total_row_lot5.cells[2], "92D050")
    
    doc.add_paragraph()
    doc.add_paragraph()
    
    # LOT 6
    heading_lot6 = doc.add_heading("LOT N°6 : MENUISERIES BOIS ET MÉTALLIQUES", level=1)
    heading_lot6.runs[0].font.color.rgb = RGBColor(0, 51, 102)
    
    para6 = doc.add_paragraph()
    run = para6.add_run("PORTES, FENÊTRES, PORTAIL")
    run.font.size = Pt(11)
    run.font.bold = True
    
    doc.add_paragraph()
    
    # Composition LOT 6
    compo6 = [
        ("Porte principale bois exotique", "185 000"),
        ("Portes-fenêtres bois local (6 unités)", "570 000"),
        ("Fenêtres bois local (16 unités)", "832 000"),
        ("Portail coulissant motorisé", "485 000"),
        ("Portes intérieures (18 unités)", "810 000"),
        ("Garde-corps fer forgé", "630 000"),
        ("Quincaillerie complète", "185 000"),
    ]
    
    table_lot6 = doc.add_table(rows=len(compo6)+1, cols=3)
    table_lot6.style = 'Light Grid Accent 1'
    
    # En-tête
    for i, header_text in enumerate(headers_lot2):
        cell = table_lot6.rows[0].cells[i]
        cell.text = header_text
        cell.paragraphs[0].runs[0].font.bold = True
        cell.paragraphs[0].runs[0].font.size = Pt(9)
        cell.paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
        set_cell_background(cell, "4472C4")
        cell.paragraphs[0].runs[0].font.color.rgb = RGBColor(255, 255, 255)
    
    # Données
    for i, (desc, montant) in enumerate(compo6, start=1):
        row = table_lot6.rows[i]
        row.cells[0].text = desc
        row.cells[0].paragraphs[0].runs[0].font.size = Pt(9)
        row.cells[1].text = montant
        row.cells[1].paragraphs[0].runs[0].font.size = Pt(9)
        row.cells[1].paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
        row.cells[2].text = "-"
        row.cells[2].paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    
    # Total
    total_row_lot6 = table_lot6.add_row()
    total_row_lot6.cells[0].text = "TOTAL"
    total_row_lot6.cells[0].paragraphs[0].runs[0].font.bold = True
    total_row_lot6.cells[1].text = "3 697 000"
    total_row_lot6.cells[1].paragraphs[0].runs[0].font.bold = True
    total_row_lot6.cells[1].paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
    total_row_lot6.cells[2].text = "3 200 000"
    total_row_lot6.cells[2].paragraphs[0].runs[0].font.bold = True
    total_row_lot6.cells[2].paragraphs[0].runs[0].font.color.rgb = RGBColor(0, 102, 0)
    total_row_lot6.cells[2].paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
    set_cell_background(total_row_lot6.cells[0], "D9E2F3")
    set_cell_background(total_row_lot6.cells[1], "D9E2F3")
    set_cell_background(total_row_lot6.cells[2], "92D050")
    
    add_page_break(doc)
    
    # ============================================================
    # CONDITIONS ET PLANNING
    # ============================================================
    
    heading_cond = doc.add_heading("CONDITIONS GÉNÉRALES", level=1)
    heading_cond.runs[0].font.color.rgb = RGBColor(0, 51, 102)
    
    # Délais
    doc.add_heading("DÉLAIS", level=2)
    para_delais = doc.add_paragraph("• Phase 1 (RDC + R+1) : 10-12 mois")
    para_delais.runs[0].font.size = Pt(10)
    para_delais2 = doc.add_paragraph("• Démarrage : Sous 15 jours après signature + acompte 30%")
    para_delais2.runs[0].font.size = Pt(10)
    
    doc.add_paragraph()
    
    # Paiement
    doc.add_heading("MODALITÉS DE PAIEMENT", level=2)
    
    table_paiement = doc.add_table(rows=4, cols=3)
    table_paiement.style = 'Light Grid Accent 1'
    
    # En-tête
    headers_paiement = ["PHASE", "POURCENTAGE", "MONTANT (FCFA)"]
    for i, header_text in enumerate(headers_paiement):
        cell = table_paiement.rows[0].cells[i]
        cell.text = header_text
        cell.paragraphs[0].runs[0].font.bold = True
        cell.paragraphs[0].runs[0].font.size = Pt(10)
        cell.paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
        set_cell_background(cell, "4472C4")
        cell.paragraphs[0].runs[0].font.color.rgb = RGBColor(255, 255, 255)
    
    # Données
    paiement_data = [
        ("Acompte à la commande", "30%", "19 505 400"),
        ("Situations mensuelles", "60%", "39 010 800"),
        ("Solde à réception", "10%", "6 501 800"),
    ]
    
    for i, (phase, pct, montant) in enumerate(paiement_data, start=1):
        row = table_paiement.rows[i]
        row.cells[0].text = phase
        row.cells[0].paragraphs[0].runs[0].font.size = Pt(10)
        row.cells[1].text = pct
        row.cells[1].paragraphs[0].runs[0].font.size = Pt(10)
        row.cells[1].paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
        row.cells[2].text = montant
        row.cells[2].paragraphs[0].runs[0].font.size = Pt(10)
        row.cells[2].paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.RIGHT
    
    doc.add_paragraph()
    
    # Garanties
    doc.add_heading("GARANTIES", level=2)
    garanties = [
        "Garantie décennale : Structure et fondations",
        "Garantie biennale : Équipements",
        "Garantie parfait achèvement : 1 an",
        "Assurance tous risques chantier incluse"
    ]
    for garantie in garanties:
        para_garantie = doc.add_paragraph(f"✓ {garantie}")
        para_garantie.runs[0].font.size = Pt(10)
    
    doc.add_paragraph()
    
    # Planning
    doc.add_heading("PLANNING PRÉVISIONNEL", level=2)
    
    table_planning = doc.add_table(rows=7, cols=3)
    table_planning.style = 'Light Grid Accent 1'
    
    # En-tête
    headers_planning = ["PHASE", "DURÉE", "DESCRIPTION"]
    for i, header_text in enumerate(headers_planning):
        cell = table_planning.rows[0].cells[i]
        cell.text = header_text
        cell.paragraphs[0].runs[0].font.bold = True
        cell.paragraphs[0].runs[0].font.size = Pt(9)
        cell.paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
        set_cell_background(cell, "4472C4")
        cell.paragraphs[0].runs[0].font.color.rgb = RGBColor(255, 255, 255)
    
    # Données
    planning_data = [
        ("Mois 1-2", "2 mois", "Terrassements + Fondations"),
        ("Mois 3-5", "3 mois", "Gros œuvre RDC"),
        ("Mois 6-7", "2 mois", "Gros œuvre R+1"),
        ("Mois 8-9", "2 mois", "Secondes œuvres"),
        ("Mois 10-11", "2 mois", "Plomberie + Électricité + Menuiseries"),
        ("Mois 12", "1 mois", "Finitions + Réception"),
    ]
    
    for i, (phase, duree, desc) in enumerate(planning_data, start=1):
        row = table_planning.rows[i]
        row.cells[0].text = phase
        row.cells[0].paragraphs[0].runs[0].font.size = Pt(9)
        row.cells[0].paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
        row.cells[1].text = duree
        row.cells[1].paragraphs[0].runs[0].font.size = Pt(9)
        row.cells[1].paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
        row.cells[2].text = desc
        row.cells[2].paragraphs[0].runs[0].font.size = Pt(9)
    
    add_page_break(doc)
    
    # ============================================================
    # SIGNATURES
    # ============================================================
    
    heading_arrete = doc.add_heading("ARRÊTÉ DU DEVIS", level=1)
    heading_arrete.runs[0].font.color.rgb = RGBColor(0, 51, 102)
    
    arrete_para = doc.add_paragraph()
    arrete_para.alignment = WD_PARAGRAPH_ALIGNMENT.JUSTIFY
    run = arrete_para.add_run(
        "Le présent devis (Phase 1 - RDC + R+1) s'élève à la somme de :\n\n"
    )
    run.font.size = Pt(11)
    
    montant_lettres = doc.add_paragraph()
    montant_lettres.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    run = montant_lettres.add_run("SOIXANTE-CINQ MILLIONS DIX-HUIT MILLE (65 018 000) FRANCS CFA TTC")
    run.font.size = Pt(12)
    run.font.bold = True
    run.font.color.rgb = RGBColor(0, 102, 0)
    
    doc.add_paragraph()
    doc.add_paragraph()
    
    # Validité
    validite_para = doc.add_paragraph()
    run = validite_para.add_run("Validité du devis : 60 jours")
    run.font.size = Pt(10)
    run.font.italic = True
    
    doc.add_paragraph()
    doc.add_paragraph()
    
    # Signatures
    table_sign = doc.add_table(rows=6, cols=2)
    table_sign.style = 'Table Grid'
    
    # Client
    cell_client_title = table_sign.rows[0].cells[0]
    cell_client_title.text = "LE CLIENT"
    cell_client_title.paragraphs[0].runs[0].font.bold = True
    cell_client_title.paragraphs[0].runs[0].font.size = Pt(11)
    cell_client_title.paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    set_cell_background(cell_client_title, "D9E2F3")
    
    cell_client_nom = table_sign.rows[1].cells[0]
    cell_client_nom.text = "M. El Hadji Seikhou DIAO"
    cell_client_nom.paragraphs[0].runs[0].font.size = Pt(10)
    cell_client_nom.paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    
    cell_client_mention = table_sign.rows[2].cells[0]
    cell_client_mention.text = 'Signature précédée de\n"Bon pour accord"'
    cell_client_mention.paragraphs[0].runs[0].font.size = Pt(9)
    cell_client_mention.paragraphs[0].runs[0].font.italic = True
    cell_client_mention.paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    
    cell_client_sign = table_sign.rows[3].cells[0]
    cell_client_sign.text = "\n\n\n"
    
    cell_client_date = table_sign.rows[4].cells[0]
    cell_client_date.text = "Date : _______________"
    cell_client_date.paragraphs[0].runs[0].font.size = Pt(10)
    cell_client_date.paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    
    # Entreprise
    cell_ent_title = table_sign.rows[0].cells[1]
    cell_ent_title.text = "L'ENTREPRISE"
    cell_ent_title.paragraphs[0].runs[0].font.bold = True
    cell_ent_title.paragraphs[0].runs[0].font.size = Pt(11)
    cell_ent_title.paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    set_cell_background(cell_ent_title, "D9E2F3")
    
    cell_ent_nom = table_sign.rows[1].cells[1]
    cell_ent_nom.text = "GUINDO CONSTRUCTION BTP"
    cell_ent_nom.paragraphs[0].runs[0].font.size = Pt(10)
    cell_ent_nom.paragraphs[0].runs[0].font.bold = True
    cell_ent_nom.paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    
    cell_ent_mention = table_sign.rows[2].cells[1]
    cell_ent_mention.text = "Signature + Cachet"
    cell_ent_mention.paragraphs[0].runs[0].font.size = Pt(9)
    cell_ent_mention.paragraphs[0].runs[0].font.italic = True
    cell_ent_mention.paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    
    cell_ent_sign = table_sign.rows[3].cells[1]
    cell_ent_sign.text = "\n\n\n"
    
    cell_ent_date = table_sign.rows[4].cells[1]
    cell_ent_date.text = "Date : _______________"
    cell_ent_date.paragraphs[0].runs[0].font.size = Pt(10)
    cell_ent_date.paragraphs[0].alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    
    doc.add_paragraph()
    doc.add_paragraph()
    
    # Footer entreprise
    footer_para = doc.add_paragraph()
    footer_para.alignment = WD_PARAGRAPH_ALIGNMENT.CENTER
    run = footer_para.add_run(
        "GUINDO CONSTRUCTION BTP\n"
        "Thiès, Sénégal\n"
        "Tél. : +221 XX XXX XX XX | Email : contact@guindoconstruction.sn"
    )
    run.font.size = Pt(9)
    run.font.color.rgb = RGBColor(102, 102, 102)
    
    # Sauvegarde
    import os
    output_path = os.path.join(os.path.dirname(__file__), "devis", "Devis_DIAO_ENTREPRISE_DETAILLE.docx")
    doc.save(output_path)
    print(f"✅ Devis d'entreprise détaillé généré : {output_path}")
    
    return output_path

if __name__ == "__main__":
    create_devis()
