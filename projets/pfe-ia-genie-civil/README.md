# PFE - Impact de l'IA dans le Génie Civil
## Automatisation et Optimisation du Ferraillage avec Robot Structural Analysis

**Étudiant:** MOUHAMED Ibn Aly GUINDO  
**Date de création:** 28 Mars 2026  
**Assistant:** Mohaly

---

## 🎯 Objectif du Projet

Développer une **Intelligence Artificielle** capable de :
1. S'intégrer à **Robot Structural Analysis**
2. Extraire automatiquement les efforts (N, M, V, T)
3. Calculer le **ferraillage optimal** (poteaux, poutres, fondations)
4. Optimiser selon **RPA99/2003** et **Eurocode 2**
5. Générer les plans de ferraillage dans **Revit/AutoCAD**

---

## 📁 Structure du Projet

```
pfe-ia-genie-civil/
├── scripts/
│   ├── robot_connector.py       # Connexion Robot API
│   ├── ferraillage_poteaux.py   # Calcul ferraillage poteaux
│   ├── ferraillage_poutres.py   # Calcul ferraillage poutres
│   ├── ferraillage_fondations.py # Calcul ferraillage fondations
│   ├── optimiseur_ia.py         # IA d'optimisation
│   └── export_revit.py          # Export vers Revit
├── ia-models/
│   ├── model_poteaux.pkl        # Modèle ML poteaux
│   ├── model_poutres.pkl        # Modèle ML poutres
│   └── training_data.csv        # Données d'entraînement
├── exemples/
│   └── batiment_r3.rtd          # Exemple Robot
└── documentation/
    ├── memoire_pfe.md           # Structure mémoire
    └── guide_utilisation.md     # Guide utilisateur
```

---

## 🛠️ Technologies Utilisées

### Logiciels
- **Robot Structural Analysis** (API COM)
- **Python 3.11+** (langage principal)
- **Revit 2025** (plans finaux)
- **AutoCAD** (export DWG)

### Bibliothèques Python
- `win32com.client` - Connexion Robot API
- `numpy` - Calculs numériques
- `pandas` - Manipulation données
- `scikit-learn` - Machine Learning
- `tensorflow/pytorch` - Deep Learning (optionnel)
- `matplotlib` - Visualisations

### Normes
- **RPA99/2003** (Algérie)
- **Eurocode 2** (Europe)
- **BAEL 91** (France, référence)

---

## 🚀 Workflow du Système

```
┌─────────────────┐
│  ROBOT S.A.     │  1. Modélisation structure
│  (Utilisateur)  │  2. Calculs efforts/moments
└────────┬────────┘
         │
         ▼
┌─────────────────┐
│  EXTRACTION     │  3. API Robot → Lire résultats
│  (Python COM)   │     - Efforts axiaux (N)
└────────┬────────┘     - Moments (Mx, My)
         │              - Cisaillement (Vx, Vy)
         ▼
┌─────────────────┐
│  CALCUL AUTO    │  4. Algorithmes ferraillage
│  (RPA/EC2)      │     - Aciers longitudinaux
└────────┬────────┘     - Aciers transversaux
         │              - Vérifications
         ▼
┌─────────────────┐
│  OPTIMISATION   │  5. IA trouve solution optimale
│  (Machine       │     - Minimise coût
│   Learning)     │     - Respecte normes
└────────┬────────┘     - Optimise sections
         │
         ▼
┌─────────────────┐
│  EXPORT PLANS   │  6. Génération automatique
│  (Revit/AutoCAD)│     - Plans de ferraillage
└─────────────────┘     - Nomenclatures
```

---

## 📊 Résultats Attendus

### Gains en Temps
- **Avant:** 2-3 jours pour ferrailler un R+3
- **Après:** 30 minutes (automatique)
- **Gain:** **95% de temps économisé**

### Optimisation Matériaux
- Réduction acier : **10-15%** (optimisation IA)
- Standardisation sections : moins de types différents
- Coût construction réduit

### Qualité
- ✅ Conformité normes garantie (RPA/EC2)
- ✅ Vérifications automatiques
- ✅ Zéro erreur de calcul
- ✅ Traçabilité complète

---

## 📖 Plan du Mémoire PFE

### Chapitre 1 : Introduction
1.1 Contexte et problématique  
1.2 Objectifs  
1.3 Méthodologie  

### Chapitre 2 : État de l'Art
2.1 IA dans le génie civil  
2.2 Logiciels de calcul structural (Robot, ETABS)  
2.3 Automatisation du ferraillage  
2.4 Normes de ferraillage (RPA, EC2)  

### Chapitre 3 : Conception du Système
3.1 Architecture générale  
3.2 API Robot Structural Analysis  
3.3 Algorithmes de ferraillage  
3.4 Modèles d'IA (ML)  

### Chapitre 4 : Développement
4.1 Script de connexion Robot  
4.2 Calcul ferraillage poteaux  
4.3 Calcul ferraillage poutres  
4.4 Calcul ferraillage fondations  
4.5 Optimisation par IA  

### Chapitre 5 : Cas Pratique
5.1 Présentation du projet (Bâtiment R+3)  
5.2 Modélisation Robot  
5.3 Application système automatique  
5.4 Comparaison manuelle vs IA  

### Chapitre 6 : Résultats et Analyse
6.1 Validation résultats  
6.2 Gains de temps  
6.3 Optimisation matériaux  
6.4 Limites du système  

### Chapitre 7 : Conclusion
7.1 Bilan  
7.2 Perspectives  
7.3 Recommandations  

---

## 🎓 Compétences Acquises

- ✅ **Programmation avancée** (Python, API COM)
- ✅ **Intelligence Artificielle** (ML, optimisation)
- ✅ **Calcul structures** (RPA, Eurocode)
- ✅ **Automatisation** (workflows BIM)
- ✅ **Intégration logiciels** (Robot, Revit)

---

## 📝 Prochaines Étapes

1. ✅ Structure projet créée
2. ⏳ Script connexion Robot
3. ⏳ Algorithme ferraillage poteaux
4. ⏳ Entraînement modèle IA
5. ⏳ Cas pratique complet
6. ⏳ Rédaction mémoire

---

**Début du projet:** 28/03/2026  
**Soutenance prévue:** À définir  
**Encadrant:** À définir
