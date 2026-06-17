#!/usr/bin/env python3
"""
Plan RDC Hôtel avec cloisonnement
Aménagement des espaces et circulations
"""

from reportlab.lib.pagesizes import A1, landscape
from reportlab.lib.units import mm
from reportlab.pdfgen import canvas
from reportlab.lib import colors

def draw_rdc_plan(output_file):
    """Créer plan RDC avec cloisons"""
    
    page_width, page_height = landscape(A1)
    c = canvas.Canvas(output_file, pagesize=landscape(A1))
    
    # Échelle 1:50
    scale = 50.0
    
    def mm_plan(mm_val):
        return mm_val / scale
    
    # Titre
    c.setFont("Helvetica-Bold", 32)
    c.drawCentredString(page_width/2, page_height - 30*mm, "PLAN RDC - HÔTEL")
    
    c.setFont("Helvetica-Bold", 20)
    c.drawCentredString(page_width/2, page_height - 50*mm, "CLOISONNEMENT ET AMÉNAGEMENT")
    
    c.setFont("Helvetica", 14)
    c.drawCentredString(page_width/2, page_height - 65*mm, "Échelle 1:50 | Date: 14/03/2026")
    
    # Origine du dessin
    origin_x = 80*mm
    origin_y = 120*mm
    
    # Dimensions approximatives du bâtiment (à ajuster selon le plan)
    # Forme en L
    
    # CONTOUR EXTÉRIEUR (forme en L)
    c.setStrokeColor(colors.black)
    c.setLineWidth(4)
    
    # Aile gauche verticale
    aile_gauche_L = 15000  # 15m
    aile_gauche_l = 25000   # 25m
    
    # Aile droite horizontale
    aile_droite_L = 20000  # 20m
    aile_droite_l = 12000   # 12m
    
    # Dessiner contour extérieur (forme L)
    # Points du contour
    points_ext = [
        (0, 0),  # Coin bas gauche
        (mm_plan(aile_gauche_L), 0),  # Coin bas aile gauche
        (mm_plan(aile_gauche_L), mm_plan(aile_gauche_l - aile_droite_l)),  # Jonction
        (mm_plan(aile_gauche_L + aile_droite_L), mm_plan(aile_gauche_l - aile_droite_l)),  # Coin bas droite
        (mm_plan(aile_gauche_L + aile_droite_L), mm_plan(aile_gauche_l)),  # Coin haut droite
        (0, mm_plan(aile_gauche_l)),  # Coin haut gauche
    ]
    
    # Tracer contour
    path_ext = c.beginPath()
    path_ext.moveTo(origin_x + points_ext[0][0], origin_y + points_ext[0][1])
    for px, py in points_ext[1:]:
        path_ext.lineTo(origin_x + px, origin_y + py)
    path_ext.close()
    c.drawPath(path_ext, stroke=1, fill=0)
    
    # ENTRÉE PRINCIPALE (porte double + escalier)
    entree_x = origin_x + mm_plan(aile_gauche_L / 2)
    entree_y = origin_y
    
    # Escalier (3 marches)
    c.setFillColor(colors.Color(0.7, 0.7, 0.7))
    c.setStrokeColor(colors.black)
    c.setLineWidth(1)
    
    escalier_L = mm_plan(3000)
    escalier_l = mm_plan(1500)
    
    for i in range(3):
        prof = mm_plan(400 * (i + 1))
        c.rect(entree_x - escalier_L/2, entree_y - prof, escalier_L, mm_plan(400), fill=1)
    
    # Porte double
    c.setStrokeColor(colors.Color(0.6, 0.3, 0))
    c.setLineWidth(3)
    porte_L = mm_plan(1800)
    c.line(entree_x - porte_L/2, entree_y, entree_x + porte_L/2, entree_y)
    
    # Arc de porte (ouverture)
    c.setDash(2, 2)
    c.arc(entree_x - porte_L/2, entree_y - mm_plan(100), 
          entree_x + porte_L/2, entree_y + porte_L - mm_plan(100), 0, 90)
    c.setDash()
    
    # CLOISONS INTÉRIEURES
    c.setStrokeColor(colors.black)
    c.setLineWidth(2)
    
    # === ZONE LOBBY/RÉCEPTION (entrée) ===
    lobby_prof = mm_plan(6000)
    
    # Cloison séparation lobby/restaurant (gauche)
    c.line(origin_x + mm_plan(5000), origin_y + lobby_prof,
           origin_x + mm_plan(5000), origin_y + mm_plan(aile_gauche_l))
    
    # Cloison séparation lobby/administration (droite)
    c.line(origin_x + mm_plan(aile_gauche_L - 5000), origin_y + lobby_prof,
           origin_x + mm_plan(aile_gauche_L - 5000), origin_y + mm_plan(aile_gauche_l))
    
    # Cloison fond lobby
    c.line(origin_x + mm_plan(5000), origin_y + lobby_prof,
           origin_x + mm_plan(aile_gauche_L - 5000), origin_y + lobby_prof)
    
    # Comptoir réception (petit rectangle)
    recep_x = entree_x - mm_plan(1500)
    recep_y = origin_y + mm_plan(4000)
    c.setFillColor(colors.Color(0.5, 0.5, 0.5))
    c.rect(recep_x, recep_y, mm_plan(3000), mm_plan(1200), fill=1)
    
    # === RESTAURANT (gauche) ===
    # Cloison séparation restaurant/cuisine
    cuisine_x = origin_x + mm_plan(5000)
    c.line(cuisine_x, origin_y + mm_plan(12000),
           origin_x, origin_y + mm_plan(12000))
    
    # Porte restaurant
    c.setStrokeColor(colors.Color(0.6, 0.3, 0))
    c.setLineWidth(2)
    porte_resto_x = origin_x + mm_plan(5000)
    porte_resto_y = origin_y + mm_plan(8000)
    c.line(porte_resto_x, porte_resto_y, porte_resto_x, porte_resto_y + mm_plan(900))
    
    # === CUISINE (derrière restaurant) ===
    c.setStrokeColor(colors.black)
    c.setLineWidth(2)
    
    # Cloison séparation cuisine/office
    c.line(origin_x + mm_plan(2500), origin_y + mm_plan(12000),
           origin_x + mm_plan(2500), origin_y + mm_plan(aile_gauche_l))
    
    # === ADMINISTRATION (droite du lobby) ===
    admin_x = origin_x + mm_plan(aile_gauche_L - 5000)
    
    # Bureau manager
    c.line(admin_x, origin_y + mm_plan(10000),
           origin_x + mm_plan(aile_gauche_L), origin_y + mm_plan(10000))
    
    # Porte bureau
    c.setStrokeColor(colors.Color(0.6, 0.3, 0))
    c.line(admin_x, origin_y + mm_plan(8500), admin_x, origin_y + mm_plan(9400))
    
    # === SANITAIRES PUBLICS ===
    c.setStrokeColor(colors.black)
    c.setLineWidth(2)
    
    # Séparation H/F
    sanit_y = origin_y + mm_plan(10000)
    c.line(admin_x + mm_plan(2500), sanit_y,
           admin_x + mm_plan(2500), origin_y + mm_plan(aile_gauche_l - aile_droite_l))
    
    # === SALLE PETIT-DÉJEUNER (côté piscine - aile droite) ===
    pdej_x = origin_x + mm_plan(aile_gauche_L)
    pdej_y = origin_y + mm_plan(aile_gauche_l - aile_droite_l)
    
    # Cloison séparation
    c.line(pdej_x + mm_plan(10000), pdej_y,
           pdej_x + mm_plan(10000), pdej_y + mm_plan(aile_droite_l))
    
    # === CIRCULATION VERTICALE (ascenseurs + escaliers) ===
    # Déjà existante sur le plan
    circu_x = origin_x + mm_plan(aile_gauche_L + aile_droite_L - 4000)
    circu_y = pdej_y + mm_plan(3000)
    
    # Rectangle ascenseurs
    c.setFillColor(colors.Color(0.8, 0.8, 0.8))
    c.rect(circu_x, circu_y, mm_plan(3000), mm_plan(5000), fill=1)
    
    # === LABELS DES PIÈCES ===
    c.setFont("Helvetica-Bold", 14)
    c.setFillColor(colors.black)
    
    # Lobby
    c.drawCentredString(entree_x, origin_y + mm_plan(3000), "LOBBY")
    
    # Réception
    c.setFont("Helvetica", 10)
    c.drawCentredString(entree_x, recep_y + mm_plan(600), "RÉCEPTION")
    
    c.setFont("Helvetica-Bold", 14)
    # Restaurant
    c.drawCentredString(origin_x + mm_plan(2500), origin_y + mm_plan(9000), "RESTAURANT")
    
    # Cuisine
    c.drawCentredString(origin_x + mm_plan(2500), origin_y + mm_plan(18000), "CUISINE")
    
    # Office
    c.setFont("Helvetica", 12)
    c.drawCentredString(origin_x + mm_plan(1200), origin_y + mm_plan(18000), "OFFICE")
    
    c.setFont("Helvetica-Bold", 14)
    # Administration
    c.drawCentredString(admin_x + mm_plan(2500), origin_y + mm_plan(8000), "ADMINISTRATION")
    
    # Bureau
    c.setFont("Helvetica", 12)
    c.drawCentredString(admin_x + mm_plan(2500), origin_y + mm_plan(12000), "BUREAU")
    c.drawString(admin_x + mm_plan(500), origin_y + mm_plan(14000), "MANAGER")
    
    c.setFont("Helvetica-Bold", 12)
    # Sanitaires
    c.drawString(admin_x + mm_plan(500), sanit_y + mm_plan(1500), "WC")
    c.drawString(admin_x + mm_plan(500), sanit_y + mm_plan(1000), "HOMMES")
    
    c.drawString(admin_x + mm_plan(3000), sanit_y + mm_plan(1500), "WC")
    c.drawString(admin_x + mm_plan(3000), sanit_y + mm_plan(1000), "FEMMES")
    
    c.setFont("Helvetica-Bold", 14)
    # Petit-déjeuner
    c.drawCentredString(pdej_x + mm_plan(5000), pdej_y + mm_plan(6000), 
                        "SALLE PETIT-DÉJEUNER")
    
    # Bar/Café
    c.drawCentredString(pdej_x + mm_plan(15000), pdej_y + mm_plan(6000), "BAR / CAFÉ")
    
    # Circulation
    c.setFont("Helvetica", 12)
    c.drawString(circu_x + mm_plan(500), circu_y + mm_plan(2500), "ASCENSEURS")
    c.drawString(circu_x + mm_plan(500), circu_y + mm_plan(2000), "ESCALIERS")
    
    # === ANNOTATIONS ===
    c.setFont("Helvetica-Bold", 16)
    c.setFillColor(colors.red)
    
    # Entrée
    c.drawString(entree_x - mm_plan(1000), entree_y - mm_plan(2500), "ENTRÉE PRINCIPALE")
    
    # Piscine
    c.setFillColor(colors.blue)
    c.drawString(pdej_x + mm_plan(5000), pdej_y - mm_plan(2000), "PISCINE (existante)")
    
    # === LÉGENDE ===
    leg_x = origin_x + mm_plan(aile_gauche_L + aile_droite_L) + 40*mm
    leg_y = origin_y + mm_plan(aile_gauche_l) - 40*mm
    
    c.setStrokeColor(colors.black)
    c.setLineWidth(1.5)
    c.rect(leg_x, leg_y - 180*mm, 150*mm, 170*mm)
    
    c.setFont("Helvetica-Bold", 16)
    c.setFillColor(colors.black)
    c.drawString(leg_x + 10*mm, leg_y - 15*mm, "LÉGENDE")
    
    c.setFont("Helvetica", 12)
    y_pos = leg_y - 30*mm
    
    # Murs extérieurs
    c.setLineWidth(4)
    c.line(leg_x + 5*mm, y_pos, leg_x + 20*mm, y_pos)
    c.drawString(leg_x + 25*mm, y_pos - 3*mm, "Murs extérieurs")
    
    y_pos -= 15*mm
    # Cloisons
    c.setLineWidth(2)
    c.line(leg_x + 5*mm, y_pos, leg_x + 20*mm, y_pos)
    c.drawString(leg_x + 25*mm, y_pos - 3*mm, "Cloisons")
    
    y_pos -= 15*mm
    # Portes
    c.setStrokeColor(colors.Color(0.6, 0.3, 0))
    c.setLineWidth(2)
    c.line(leg_x + 5*mm, y_pos, leg_x + 20*mm, y_pos)
    c.setStrokeColor(colors.black)
    c.drawString(leg_x + 25*mm, y_pos - 3*mm, "Portes")
    
    y_pos -= 20*mm
    c.setFont("Helvetica-Bold", 13)
    c.drawString(leg_x + 5*mm, y_pos, "SURFACES")
    
    y_pos -= 15*mm
    c.setFont("Helvetica", 11)
    surfaces = [
        "• Lobby: ~40m²",
        "• Restaurant: ~120m²",
        "• Cuisine: ~60m²",
        "• Administration: ~50m²",
        "• Sanitaires: ~25m²",
        "• Pt-déj.: ~100m²",
        "• Bar: ~80m²",
    ]
    
    for surf in surfaces:
        c.drawString(leg_x + 5*mm, y_pos, surf)
        y_pos -= 10*mm
    
    # === CARTOUCHE ===
    cart_x = origin_x
    cart_y = 20*mm
    cart_width = 600*mm
    cart_height = 50*mm
    
    c.setStrokeColor(colors.black)
    c.setLineWidth(2)
    c.rect(cart_x, cart_y, cart_width, cart_height)
    
    c.setLineWidth(1)
    c.line(cart_x, cart_y + 32*mm, cart_x + cart_width, cart_y + 32*mm)
    c.line(cart_x, cart_y + 16*mm, cart_x + cart_width, cart_y + 16*mm)
    c.line(cart_x + cart_width*0.5, cart_y, cart_x + cart_width*0.5, cart_y + 32*mm)
    c.line(cart_x + cart_width*0.75, cart_y, cart_x + cart_width*0.75, cart_y + 32*mm)
    
    c.setFont("Helvetica-Bold", 14)
    c.drawCentredString(cart_x + cart_width/2, cart_y + 35*mm,
                        "PLAN RDC HÔTEL - CLOISONNEMENT")
    
    c.setFont("Helvetica-Bold", 11)
    c.drawString(cart_x + 10*mm, cart_y + 22*mm, "PROJET:")
    c.setFont("Helvetica", 11)
    c.drawString(cart_x + 45*mm, cart_y + 22*mm, "Hôtel RDC + Mezzanine + 4 étages")
    
    c.setFont("Helvetica-Bold", 11)
    c.drawString(cart_x + 10*mm, cart_y + 8*mm, "ARCHITECTE:")
    c.setFont("Helvetica", 11)
    c.drawString(cart_x + 60*mm, cart_y + 8*mm, "MOUHAMED Ibn Aly GUINDO")
    
    c.setFont("Helvetica-Bold", 11)
    c.drawString(cart_x + cart_width*0.5 + 10*mm, cart_y + 22*mm, "DATE:")
    c.setFont("Helvetica", 11)
    c.drawString(cart_x + cart_width*0.5 + 40*mm, cart_y + 22*mm, "14 Mars 2026")
    
    c.setFont("Helvetica-Bold", 11)
    c.drawString(cart_x + cart_width*0.5 + 10*mm, cart_y + 8*mm, "ÉCHELLE:")
    c.setFont("Helvetica", 11)
    c.drawString(cart_x + cart_width*0.5 + 50*mm, cart_y + 8*mm, "1:50")
    
    c.setFont("Helvetica-Bold", 11)
    c.drawString(cart_x + cart_width*0.75 + 10*mm, cart_y + 22*mm, "N° PLAN:")
    c.setFont("Helvetica", 11)
    c.drawString(cart_x + cart_width*0.75 + 55*mm, cart_y + 22*mm, "HTL-RDC-001")
    
    c.setFont("Helvetica-Bold", 11)
    c.drawString(cart_x + cart_width*0.75 + 10*mm, cart_y + 8*mm, "INDICE:")
    c.setFont("Helvetica", 11)
    c.drawString(cart_x + cart_width*0.75 + 50*mm, cart_y + 8*mm, "A")
    
    c.setFont("Helvetica", 9)
    c.drawCentredString(cart_x + cart_width/2, cart_y + 3*mm,
                        "Phase: APD - Avant-Projet Détaillé | Format: A1")
    
    c.save()
    print(f"✅ Plan RDC avec cloisons généré: {output_file}")

if __name__ == "__main__":
    draw_rdc_plan("plan_rdc_hotel_cloisons.pdf")
