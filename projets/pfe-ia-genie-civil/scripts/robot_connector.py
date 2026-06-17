"""
ROBOT STRUCTURAL ANALYSIS - CONNECTEUR API
============================================
Connexion automatique à Robot via COM API pour extraire les résultats
Créé pour PFE GUINDO - 28/03/2026
"""

import win32com.client
import pandas as pd
import numpy as np
from typing import Dict, List, Tuple
import json

class RobotConnector:
    """Classe pour se connecter à Robot Structural Analysis"""
    
    def __init__(self):
        """Initialiser la connexion Robot"""
        self.app = None
        self.project = None
        self.structure = None
        self.connected = False
        
    def connect(self):
        """Se connecter à Robot (instance active ou nouvelle)"""
        try:
            # Tenter de se connecter à une instance existante
            self.app = win32com.client.Dispatch("Robot.Application")
            self.app.Visible = 1  # Rendre visible
            
            # Accéder au projet actif
            self.project = self.app.Project
            self.structure = self.project.Structure
            
            self.connected = True
            print("✅ Connexion à Robot réussie")
            print(f"📁 Projet: {self.project.FileName}")
            return True
            
        except Exception as e:
            print(f"❌ Erreur connexion Robot: {e}")
            self.connected = False
            return False
    
    def get_project_info(self) -> Dict:
        """Récupérer les informations du projet"""
        if not self.connected:
            return None
        
        info = {
            "nom_projet": self.project.FileName,
            "nombre_noeuds": self.structure.Nodes.Count,
            "nombre_barres": self.structure.Bars.Count,
            "nombre_cas_charge": self.structure.Cases.Count,
            "unites": self.project.Preferences.Units.ToString()
        }
        
        return info
    
    def get_all_bars(self) -> List[int]:
        """Récupérer la liste de tous les numéros de barres"""
        if not self.connected:
            return []
        
        bars = []
        for i in range(1, self.structure.Bars.Count + 1):
            bar = self.structure.Bars.Get(i)
            if bar:
                bars.append(bar.Number)
        
        return bars
    
    def get_bar_info(self, bar_number: int) -> Dict:
        """Récupérer les informations d'une barre"""
        if not self.connected:
            return None
        
        try:
            bar = self.structure.Bars.Get(bar_number)
            
            info = {
                "numero": bar.Number,
                "noeud_debut": bar.StartNode,
                "noeud_fin": bar.EndNode,
                "longueur": bar.Length,
                "section": bar.GetLabel(1),  # Type de section
                "materiau": bar.GetLabel(2),  # Matériau
                "type": self._get_bar_type(bar)
            }
            
            return info
            
        except Exception as e:
            print(f"❌ Erreur lecture barre {bar_number}: {e}")
            return None
    
    def _get_bar_type(self, bar) -> str:
        """Déterminer le type d'élément (poteau/poutre)"""
        # Logique simplifiée basée sur l'orientation
        # À améliorer selon vos besoins
        
        node_start = self.structure.Nodes.Get(bar.StartNode)
        node_end = self.structure.Nodes.Get(bar.EndNode)
        
        dx = abs(node_end.X - node_start.X)
        dy = abs(node_end.Y - node_start.Y)
        dz = abs(node_end.Z - node_start.Z)
        
        # Si principalement vertical → Poteau
        if dz > max(dx, dy):
            return "POTEAU"
        else:
            return "POUTRE"
    
    def get_bar_forces(self, bar_number: int, case_number: int = 1) -> Dict:
        """
        Extraire les efforts dans une barre pour un cas de charge
        
        Returns:
            Dict avec N (effort normal), Vy, Vz (cisaillement), 
            Mx (torsion), My, Mz (moments fléchissants)
        """
        if not self.connected:
            return None
        
        try:
            # Accéder aux résultats
            results = self.structure.Results
            
            # Sélectionner le cas de charge
            results.Cases.SetCurrentCase(case_number)
            
            # Efforts aux extrémités de la barre
            forces_start = results.Bars.Forces.Value(bar_number, 0)  # Début
            forces_end = results.Bars.Forces.Value(bar_number, 1)    # Fin
            
            # Extraire les valeurs maximales
            efforts = {
                "barre": bar_number,
                "cas_charge": case_number,
                "N_max": max(abs(forces_start[0]), abs(forces_end[0])),
                "Vy_max": max(abs(forces_start[1]), abs(forces_end[1])),
                "Vz_max": max(abs(forces_start[2]), abs(forces_end[2])),
                "Mx_max": max(abs(forces_start[3]), abs(forces_end[3])),
                "My_max": max(abs(forces_start[4]), abs(forces_end[4])),
                "Mz_max": max(abs(forces_start[5]), abs(forces_end[5]))
            }
            
            return efforts
            
        except Exception as e:
            print(f"❌ Erreur lecture efforts barre {bar_number}: {e}")
            return None
    
    def get_all_bars_forces(self, case_number: int = 1) -> pd.DataFrame:
        """
        Extraire les efforts de toutes les barres
        
        Returns:
            DataFrame pandas avec tous les efforts
        """
        if not self.connected:
            return None
        
        print(f"📊 Extraction efforts pour cas {case_number}...")
        
        data = []
        bars = self.get_all_bars()
        
        for i, bar_num in enumerate(bars, 1):
            bar_info = self.get_bar_info(bar_num)
            efforts = self.get_bar_forces(bar_num, case_number)
            
            if bar_info and efforts:
                row = {**bar_info, **efforts}
                data.append(row)
                
            if i % 10 == 0:
                print(f"   Progression: {i}/{len(bars)} barres")
        
        df = pd.DataFrame(data)
        print(f"✅ {len(df)} barres extraites")
        
        return df
    
    def export_to_csv(self, df: pd.DataFrame, filename: str):
        """Exporter les résultats en CSV"""
        df.to_csv(filename, index=False, encoding='utf-8')
        print(f"💾 Résultats exportés: {filename}")
    
    def export_to_json(self, df: pd.DataFrame, filename: str):
        """Exporter les résultats en JSON"""
        df.to_json(filename, orient='records', indent=2)
        print(f"💾 Résultats exportés: {filename}")
    
    def disconnect(self):
        """Fermer la connexion"""
        self.app = None
        self.project = None
        self.structure = None
        self.connected = False
        print("👋 Déconnexion de Robot")


# ===== EXEMPLE D'UTILISATION =====
if __name__ == "__main__":
    print("="*60)
    print("EXTRACTION AUTOMATIQUE RÉSULTATS ROBOT")
    print("="*60)
    
    # Créer connecteur
    robot = RobotConnector()
    
    # Se connecter
    if robot.connect():
        
        # Afficher infos projet
        info = robot.get_project_info()
        print("\n📋 INFORMATIONS PROJET:")
        for key, value in info.items():
            print(f"   {key}: {value}")
        
        # Extraire tous les efforts
        print("\n🔄 Extraction des efforts...")
        df_efforts = robot.get_all_bars_forces(case_number=1)
        
        if df_efforts is not None and not df_efforts.empty:
            # Afficher aperçu
            print("\n📊 APERÇU DES RÉSULTATS:")
            print(df_efforts.head())
            
            # Statistiques
            print("\n📈 STATISTIQUES:")
            print(f"   Poteaux: {len(df_efforts[df_efforts['type'] == 'POTEAU'])}")
            print(f"   Poutres: {len(df_efforts[df_efforts['type'] == 'POUTRE'])}")
            print(f"   N max: {df_efforts['N_max'].max():.2f} kN")
            print(f"   M max: {df_efforts['Mz_max'].max():.2f} kN.m")
            
            # Exporter
            robot.export_to_csv(df_efforts, "resultats_robot.csv")
            robot.export_to_json(df_efforts, "resultats_robot.json")
        
        # Déconnexion
        robot.disconnect()
    
    else:
        print("❌ Impossible de se connecter à Robot")
        print("💡 Assurez-vous que Robot Structural Analysis est ouvert")
