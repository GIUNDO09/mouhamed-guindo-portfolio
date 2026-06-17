#!/usr/bin/env python3
"""
Analyse des plans PDF pour extraction d'informations
"""
import os
import sys

# Liste des fichiers plans
plans_dir = "plans"
plans_files = [
    "PAGE_DE_GARDE_1.pdf",
    "PLAN_DE_MASSE_1.pdf",
    "PLAN_DE_MASSE_2.pdf",
    "PLAN_COUPE_1.pdf",
    "PLAN_COUPE_2.pdf",
    "FACADE.pdf",
    "ETAGE_1.pdf"
]

print("=== ANALYSE DES PLANS ===\n")

for plan_file in plans_files:
    filepath = os.path.join(plans_dir, plan_file)
    if os.path.exists(filepath):
        size = os.path.getsize(filepath)
        print(f"✓ {plan_file}")
        print(f"  Taille: {size/1024:.1f} KB")
    else:
        print(f"✗ {plan_file} - Non trouvé")
    print()

print("\n=== INFORMATIONS REQUISES ===")
print("Pour estimation complète, il faut:")
print("1. Plan RDC (Rez-de-chaussée)")
print("2. Plan R+1 (1er étage)")  
print("3. Plan R+2 (2ème étage)")
print("4. Dimensions principales (largeur x longueur)")
print("5. Hauteur sous plafond par étage")
print("6. Nom du client")
print()
print("Note: ETAGE_1.pdf pourrait être:")
print("  - Le RDC")
print("  - Le R+1")
print("  - Un étage type (si étages identiques)")
