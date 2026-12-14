import streamlit as st
import pandas as pd
from datetime import date
import io
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

st.set_page_config(page_title="Référentiel HACCP & BPH - Algérie (DZ)", layout="wide")

st.title("🇩🇿 Référentiel Réglementaire Complet HACCP & BPH (Algérie)")
st.markdown("Base juridique complète de la sécurité sanitaire des aliments en Algérie, grille d'audit interactive et export **Excel professionnel multi-onglets**.")

# --- 1. BASE DE DONNÉES COMPLÈTE DES LOIS ET DÉCRETS ALGÉRIENS ---
reglementation_dz = (
    {
        "Texte de Loi / Décret": "Arrêté interministériel du 7 mai 2025",
        "Journal Officiel / Date": "JO 2025 (Nouvelle réglementation)",
        "Thème Principal": "Hygiène et salubrité en restauration collective et commerciale",
        "Exigences Clés (BPH & HACCP)": "Locaux (sols, murs, plafonds lisses et étanches), éclairage protégé (caches-néons), évacuations anti-refoulement, vestiaires ventilés avec douches et casiers, lutte renforcée contre les nuisibles, respect strict de la chaîne du froid.",
        "Domaine": "BPH & Locaux"
    },
    {
        "Texte de Loi / Décret": "Décret exécutif n° 17-140 du 11 avril 2017",
        "Journal Officiel / Date": "JO n° 24 du 16/04/2017",
        "Thème Principal": "Conditions d'hygiène et de salubrité lors du processus de mise à la consommation",
        "Exigences Clés (BPH & HACCP)": "Texte pilier : obligation d'appliquer les BPH et le système HACCP. Principe de marche en avant, séparation secteur propre/souillé, hygiène du personnel (tenue, lavage des mains, visite médicale), qualité de l'eau potable et gestion des déchets.",
        "Domaine": "HACCP & BPH"
    },
    {
        "Texte de Loi / Décret": "Loi n° 09-03 du 25 février 2009 (modifiée et complétée)",
        "Journal Officiel / Date": "JO n° 15 du 08/03/2009",
        "Thème Principal": "Protection du consommateur et répression des fraudes",
        "Exigences Clés (BPH & HACCP)": "Loi cadre : obligation générale d'innocuité et de sécurité des denrées alimentaires, conformité aux normes, traçabilité, autocontrôle et sanctions en cas de mise sur le marché de produits impropres ou périmés.",
        "Domaine": "Cadre Général"
    },
    {
        "Texte de Loi / Décret": "Décret exécutif n° 13-378 du 9 novembre 2013",
        "Journal Officiel / Date": "JO n° 58 du 18/11/2013",
        "Thème Principal": "Conditions et modalités relatives à l'information du consommateur",
        "Exigences Clés (BPH & HACCP)": "Règles strictes d'étiquetage : dénomination de vente, liste des ingrédients, allergènes majeurs, quantité nette, DLC/DDM, numéro de lot, conditions de conservation et identification du fabricant/importateur.",
        "Domaine": "Traçabilité & Étiquetage"
    },
    {
        "Texte de Loi / Décret": "Arrêté interministériel du 24 janvier 2017",
        "Journal Officiel / Date": "JO n° 31 du 24/05/2017",
        "Thème Principal": "Températures et procédés de conservation des denrées alimentaires",
        "Exigences Clés (BPH & HACCP)": "Barème légal des températures : Viandes/volailles (0 à +4 C), Viandes hachées et poissons frais (0 à +2 C), Plats cuisinés froids (0 à +3 C), Surgelés (-18 C et moins), Liaison chaude (+63 C et plus), Refroidissement rapide (< 2h).",
        "Domaine": "Maîtrise du Froid & Chaud"
    },
    {
        "Texte de Loi / Décret": "Arrêté interministériel du 4 octobre 2016",
        "Journal Officiel / Date": "JO n° 39 du 02/07/2017",
        "Thème Principal": "Critères microbiologiques des denrées alimentaires",
        "Exigences Clés (BPH & HACCP)": "Fixe les limites microbiologiques réglementaires (Salmonella, Listeria monocytogenes, E. coli, Staphylocoques) pour les analyses alimentaires (salades, viandes, pâtisseries) et les contrôles d'hygiène des surfaces.",
        "Domaine": "Contrôle Microbiologique"
    },
    {
        "Texte de Loi / Décret": "Arrêté du 27 mai 1998 (et circulaires d'application)",
        "Journal Officiel / Date": "JO 1998",
        "Thème Principal": "Conservation des plats témoins en restauration collective",
        "Exigences Clés (BPH & HACCP)": "Prélèvement obligatoire d'échantillons représentatifs (100g minimum) de chaque plat servi (petit-déjeuner, déjeuner, dîner), identifiés et conservés au froid (0 à +3 C) pendant au moins 5 jours (120h) pour enquête sanitaire.",
        "Domaine": "Traçabilité & Sécurité"
    },
    {
        "Texte de Loi / Décret": "Décret exécutif n° 14-366 du 15 décembre 2014",
        "Journal Officiel / Date": "JO n° 74 du 25/12/2014",
        "Thème Principal": "Conditions et modalités applicables en matière de contaminants",
        "Exigences Clés (BPH & HACCP)": "Limites maximales tolérées pour les contaminants chimiques, métaux lourds, mycotoxines et résidus dans les denrées alimentaires destinées à la consommation humaine.",
        "Domaine": "Sécurité Chimique"
    },
    {
        "Texte de Loi / Décret": "Décret exécutif n° 12-214 du 15 mai 2012",
        "Journal Officiel / Date": "JO n° 30 du 16/05/2012",
        "Thème Principal": "Conditions et modalités d'utilisation des additifs alimentaires",
        "Exigences Clés (BPH & HACCP)": "Liste positive des additifs autorisés (colorants, conservateurs, antioxydants) dans les denrées alimentaires et doses maximales d'incorporation.",
        "Domaine": "Sécurité Chimique"
    },
    {
        "Texte de Loi / Décret": "Décret exécutif n° 16-299 du 23 novembre 2016",
        "Journal Officiel / Date": "JO n° 69 du 27/11/2016",
        "Thème Principal": "Matériaux et objets destinés à être mis en contact avec les denrées",
        "Exigences Clés (BPH & HACCP)": "Obligation d'utiliser exclusivement des emballages, bacs, plateaux (ex: alvéoles à œufs en plastique) et ustensiles inertes, aptes au contact alimentaire, lavables et non toxiques.",
        "Domaine": "Matériel & Emballage"
    },
    {
        "Texte de Loi / Décret": "Décret exécutif n° 05-09 du 8 janvier 2005 (Loi n° 88-07)",
        "Journal Officiel / Date": "JO n° 04 du 09/01/2005",
        "Thème Principal": "Commission Paritaire d'Hygiène et de Sécurité (CPHS)",
        "Exigences Clés (BPH & HACCP)": "Mise en place obligatoire dès 9 travailleurs. Prévention des risques professionnels, inspections mensuelles, sécurité des machines (trancheuses, hachoirs), sécurité incendie et port des EPI.",
        "Domaine": "Sécurité au Travail (CPHS)"
    }
)

# --- 2. CHECKLIST D'AUDIT INTERACTIF ---
checklist_audit = (
    {"Catégorie": "1. Locaux & Infrastructures", "Exigence": "Sols, murs et plafonds lisses, étanches, sans fissures ni moisissures", "Référence": "Arrêté du 07/05/2025"},
    {"Catégorie": "1. Locaux & Infrastructures", "Exigence": "Éclairage suffisant muni de caches-néons protecteurs dans les zones de production", "Référence": "Arrêté du 07/05/2025"},
    {"Catégorie": "1. Locaux & Infrastructures", "Exigence": "Siphons et avaloirs fonctionnels, grilles propres, absence d'eau stagnante", "Référence": "Décret exécutif 17-140"},
    {"Catégorie": "2. Marche en avant & Flux", "Exigence": "Respect de la marche en avant (pas de croisement propre/souillé) et accès restreint", "Référence": "Décret exécutif 17-140"},
    {"Catégorie": "2. Marche en avant & Flux", "Exigence": "Absence totale de cartons et d'alvéoles d'œufs en carton dans les chambres froides", "Référence": "Décret 16-299 & 17-140"},
    {"Catégorie": "3. Maîtrise des Températures", "Exigence": "Chambres froides positives (0 à +4 C) et négatives (-18 C et moins) conformes", "Référence": "Arrêté du 24/01/2017"},
    {"Catégorie": "3. Maîtrise des Températures", "Exigence": "Maintien en liaison chaude (+63 C et plus) et refroidissement rapide (< 2h)", "Référence": "Arrêté du 24/01/2017"},
    {"Catégorie": "4. Traçabilité & Réception", "Exigence": "Contrôle à réception (température, intégrité, estampille vétérinaire, DLC/DDM)", "Référence": "Décret exécutif 13-378"},
    {"Catégorie": "4. Traçabilité & Réception", "Exigence": "Étiquetage secondaire (DLC interne) sur tous les produits entamés et respect du FIFO", "Référence": "Décret exécutif 17-140"},
    {"Catégorie": "4. Traçabilité & Réception", "Exigence": "Prélèvement et conservation des plats témoins (petit-déjeuner, déjeuner, dîner)", "Référence": "Arrêté du 27/05/1998"},
    {"Catégorie": "5. Hygiène du Personnel", "Exigence": "Port de la tenue complète et propre (coiffe, chaussures de sécurité, sans bijoux)", "Référence": "Décret exécutif 17-140"},
    {"Catégorie": "5. Hygiène du Personnel", "Exigence": "Lave-mains équipés (commande non manuelle, savon bactéricide, essuie-mains)", "Référence": "Arrêté du 07/05/2025"},
    {"Catégorie": "5. Hygiène du Personnel", "Exigence": "Vestiaires du personnel propres, ventilés, douches fonctionnelles et casiers fermés", "Référence": "Arrêté du 07/05/2025"},
    {"Catégorie": "6. Nettoyage & Nuisibles", "Exigence": "Plan de nettoyage et de désinfection (PND) appliqué et produits chimiques isolés", "Référence": "Décret exécutif 17-140"},
    {"Catégorie": "6. Nettoyage & Nuisibles", "Exigence": "Plan de lutte contre les nuisibles actif et absence totale d'infestation", "Référence": "Arrêté du 07/05/2025"},
    {"Catégorie": "7. Analyses & Sécurité Travail", "Exigence": "Respect des critères microbiologiques (analyses aliments et surfaces) et règles CPHS", "Référence": "Arrêté 04/10/2016 & Décret 05-09"}
)

# --- 3. DONNÉES TEMPÉRATURES ---
temp_data_list = (
    {"Catégorie de denrée": "Viandes hachées et préparations de viandes", "Température réglementaire": "0 C à +2 C", "Référence": "Arrêté du 24/01/2017"},
    {"Catégorie de denrée": "Poissons frais, crustacés et mollusques", "Température réglementaire": "0 C à +2 C (sous glace fondante)", "Référence": "Arrêté du 24/01/2017"},
