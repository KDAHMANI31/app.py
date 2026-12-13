import streamlit as st
import pandas as pd
from datetime import date
import io

st.set_page_config(page_title="Référentiel HACCP & BPH - Réglementation Algérienne (DZ)", layout="wide")

st.title("🇩🇿 Référentiel Réglementaire HACCP & BPH (Algérie)")
st.markdown("Guide interactif des lois algériennes sur la sécurité sanitaire des aliments, les Bonnes Pratiques d'Hygiène (BPH) et le système HACCP.")

# --- BASE DE DONNÉES RÉGLEMENTAIRE ALGERIENNE (DZ) ---
reglementation_dz = (
    {
        "Texte de Loi": "Arrêté interministériel du 7 mai 2025",
        "Thème": "Hygiène et salubrité en restauration collective et commerciale",
        "Exigences Clés (BPH / HACCP)": "Locaux (sols/murs/plafonds lisses et étanches), éclairage protégé (caches-néons), évacuations anti-refoulement, vestiaires ventilés avec douches et casiers, lutte contre les nuisibles, respect strict de la chaîne du froid.",
        "Domaine": "BPH / Locaux"
    },
    {
        "Texte de Loi": "Décret exécutif n° 17-140 du 11 avril 2017",
        "Thème": "Conditions d'hygiène et de salubrité lors du processus de mise à la consommation",
        "Exigences Clés (BPH / HACCP)": "Obligation d'appliquer les BPH et le système HACCP. Marche en avant, séparation secteur propre/souillé, hygiène du personnel (tenue, lavage des mains, visite médicale), maîtrise de l'eau potable et gestion des déchets.",
        "Domaine": "HACCP & BPH"
    },
    {
        "Texte de Loi": "Loi n° 09-03 du 25 février 2009",
        "Thème": "Protection du consommateur et répression des fraudes",
        "Exigences Clés (BPH / HACCP)": "Obligation générale de sécurité et d'innocuité des denrées alimentaires, conformité aux normes, traçabilité et contrôle de la qualité à toutes les étapes.",
        "Domaine": "Cadre Général"
    },
    {
        "Texte de Loi": "Décret exécutif n° 13-378 du 9 novembre 2013",
        "Thème": "Conditions et modalités relatives à l'information du consommateur",
        "Exigences Clés (BPH / HACCP)": "Étiquetage obligatoire : dénomination, liste des ingrédients, allergènes, poids net, DLC/DDM, numéro de lot, conditions de conservation et coordonnées du fabricant/importateur.",
        "Domaine": "Traçabilité / Étiquetage"
    },
    {
        "Texte de Loi": "Arrêté interministériel du 24 janvier 2017",
        "Thème": "Températures et procédés de conservation des denrées alimentaires",
        "Exigences Clés (BPH / HACCP)": "Respect de la chaîne du froid et du chaud : Viandes/volailles (0°C à +4°C), Poissons frais (0°C à +2°C), Plats cuisinés froids (0°C à +3°C), Surgelés (-18°C), Liaison chaude (≥ +63°C).",
        "Domaine": "Maîtrise des Températures"
    },
    {
        "Texte de Loi": "Arrêté interministériel du 4 octobre 2016",
        "Thème": "Critères microbiologiques des denrées alimentaires",
        "Exigences Clés (BPH / HACCP)": "Seuils réglementaires pour les analyses bactériologiques (Salmonella, Listeria, E. coli, Staphylocoques) et prélèvements de surfaces.",
        "Domaine": "Contrôle Microbiologique"
    },
    {
        "Texte de Loi": "Arrêté du 27 mai 1998 (et textes d'application)",
        "Thème": "Plats témoins en restauration collective",
        "Exigences Clés (BPH / HACCP)": "Prélèvement obligatoire d'échantillons représentatifs (100g min.) de chaque plat servi, conservés au froid (0°C à +3°C) pendant au moins 5 jours (120h) à disposition des services de contrôle.",
        "Domaine": "Traçabilité / Sécurité"
    },
    {
        "Texte de Loi": "Décret exécutif n° 05-09 du 8 janvier 2005",
        "Thème": "Commission Paritaire d'Hygiène et de Sécurité (CPHS)",
        "Exigences Clés (BPH / HACCP)": "Obligatoire dès 9 travailleurs. Prévention des risques professionnels, inspections mensuelles des locaux, sécurité des équipements et port des EPI.",
        "Domaine": "Sécurité au Travail"
    }
)

# --- CHECKLIST D'AUDIT INTERACTIF BPH & HACCP ---
checklist_audit = (
    {"Catégorie": "1. Locaux & Infrastructures", "Exigence Réglementaire (DZ)": "Sols, murs et plafonds lisses, étanches, sans fissures ni moisissures (Arrêté 07/05/2025)", "Référence": "Arrêté 07/05/2025"},
    {"Catégorie": "1. Locaux & Infrastructures", "Exigence Réglementaire (DZ)": "Éclairage suffisant muni de caches-néons protecteurs dans les zones de production", "Référence": "Arrêté 07/05/2025"},
    {"Catégorie": "1. Locaux & Infrastructures", "Exigence Réglementaire (DZ)": "Siphons et avaloirs fonctionnels, grilles propres, absence d'eau stagnante", "Référence": "Décret 17-140"},
    {"Catégorie": "2. Marche en avant & Flux", "Exigence Réglementaire (DZ)": "Respect de la marche en avant (pas de croisement propre/souillé) et accès restreint aux zones de production", "Référence": "Décret 17-140"},
    {"Catégorie": "2. Marche en avant & Flux", "Exigence Réglementaire (DZ)": "Absence totale de cartons et d'alvéoles d'œufs en carton dans les chambres froides", "Référence": "BPH / Décret 17-140"},
    {"Catégorie": "3. Maîtrise des Températures", "Exigence Réglementaire (DZ)": "Chambres froides positives (0°C à +4°C) et négatives (≤ -18°C) conformes avec relevés quotidiens", "Référence": "Arrêté 24/01/2017"},
    {"Catégorie": "3. Maîtrise des Températures", "Exigence Réglementaire (DZ)": "Maintien en liaison chaude à ≥ +63°C et refroidissement rapide (< 2h de +63°C à +10°C)", "Référence": "Arrêté 24/01/2017"},
    {"Catégorie": "4. Traçabilité & Réception", "Exigence Réglementaire (DZ)": "Contrôle à réception (température, intégrité, estampille vétérinaire, DLC/DDM)", "Référence": "Décret 13-378"},
    {"Catégorie": "4. Traçabilité & Réception", "Exigence Réglementaire (DZ)": "Étiquetage secondaire (DLC interne) sur tous les produits entamés ou préparés et respect du FIFO", "Référence": "Décret 17-140"},
    {"Catégorie": "4. Traçabilité & Réception", "Exigence Réglementaire (DZ)": "Prélèvement et conservation des plats témoins (petit-déjeuner, déjeuner, dîner)", "Référence": "Arrêté Plats Témoins"},
    {"Catégorie": "5. Hygiène du Personnel", "Exigence Réglementaire (DZ)": "Port de la tenue complète et propre (coiffe, chaussures de sécurité, absence de bijoux/vernis)", "Référence": "Décret 17-140"},
    {"Catégorie": "5. Hygiène du Personnel", "Exigence Réglementaire (DZ)": "Lave-mains équipés (commande non manuelle, savon bactéricide, essuie-mains à usage unique)", "Référence": "Arrêté 07/05/2025"},
    {"Catégorie": "5. Hygiène du Personnel", "Exigence Réglementaire (DZ)": "Vestiaires du personnel propres, ventilés, douches fonctionnelles et casiers fermés", "Référence": "Arrêté 07/05/2025"},
    {"Catégorie": "6. Nettoyage & Nuisibles", "Exigence Réglementaire (DZ)": "Plan de nettoyage et de désinfection (PND) appliqué et produits chimiques stockés à l'écart", "Référence": "Décret 17-140"},
    {"Catégorie": "6. Nettoyage & Nuisibles", "Exigence Réglementaire (DZ)": "Plan de lutte contre les nuisibles (dératisation/désinsectisation) actif et absence d'infestation", "Référence": "Arrêté 07/05/2025"}
)

# --- ONGLETS DE L'APPLICATION ---
onglet1, onglet2, onglet3 = st.tabs(("📚 Textes de Loi Algériens (DZ)", "✅ Grille d'Audit BPH & HACCP", "🌡️ Barème des Températures (DZ)"))

with onglet1:
    st.subheader("Synthèse de la législation algérienne en vigueur")
    df_lois = pd.DataFrame(reglementation_dz)
    
    filtre_domaine = st.multiselect("Filtrer par domaine :", options=df_lois["Domaine"].unique(), default=df_lois["Domaine"].unique())
    df_lois_filtre = df_lois[df_lois["Domaine"].isin(filtre_domaine)]
    
    st.dataframe(df_lois_filtre, use_container_width=True, hide_index=True)

with onglet2:
    st.subheader("Grille de contrôle réglementaire (Auto-évaluation)")
    st.markdown("Cochez le statut de chaque exigence pour calculer votre taux de conformité et exporter le rapport.")
    
    resultats_audit = []
    for i, item in enumerate(checklist_audit):
        col1, col2, col3 = st.columns((3, 1, 2))
        with col1:
            st.markdown(f"**{item['Catégorie']}** — {item['Exigence Réglementaire (DZ)']} *({item['Référence']})*")
        with col2:
            statut = st.selectbox("Statut", ("Conforme", "Non Conforme", "Non Applicable"), key=f"statut_{i}", label_visibility="collapsed")
        with col3:
            obs = st.text_input("Observation", placeholder="Précision ou zone...", key=f"obs_{i}", label_visibility="collapsed")
        
        resultats_audit.append({
            "Catégorie": item["Catégorie"],
            "Exigence": item["Exigence Réglementaire (DZ)"],
            "Loi / Référence": item["Référence"],
            "Statut": statut,
            "Observation": obs
        })
        st.divider()

    df_audit = pd.DataFrame(resultats_audit)
    
    # Calcul du score de conformité
    nb_conformes = len(df_audit[df_audit["Statut"] == "Conforme"])
    nb_non_conformes = len(df_audit[df_audit["Statut"] == "Non Conforme"])
    total_evalue = nb_conformes + nb_non_conformes
    taux = round((nb_conformes / total_evalue) * 100, 1) if total_evalue > 0 else 100.0

    col_m1, col_m2, col_m3 = st.columns(3)
    col_m1.metric("Taux de Conformité", f"{taux} %")
    col_m2.metric("Points Conformes", nb_conformes)
    col_m3.metric("Non-Conformités", nb_non_conformes)

    # Export Excel
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df_audit.to_excel(writer, index=False, sheet_name="Audit_HACCP_DZ")
    
    st.download_button(
        label="📥 Télécharger le Bilan d'Audit Réglementaire (.xlsx)",
        data=output.getvalue(),
        file_name=f"Audit_HACCP_BPH_DZ_{date.today().strftime('%d_%m_%Y')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

with onglet3:
    st.subheader("Températures réglementaires de conservation (Arrêté du 24 janvier 2017)")
    with onglet3:
    st.subheader("Températures réglementaires de conservation (Arrêté du 24 janvier 2017)")
    temp_data = pd.DataFrame({
        "Catégorie de denrée": (
            "Viandes hachées et préparations de viandes",
            "Poissons frais, crustacés et mollusques",
            "Viandes fraîches (boucherie) et volailles",
            "Plats cuisinés élaborés à l'avance (PCEA) réfrigérés",
            "Produits laitiers frais, desserts lactés et pâtisseries à la crème",
            "Produits surgelés et glaces",
            "Plats maintenus en liaison chaude"
        ),
        "Température réglementaire": (
            "0 °C à +2 °C",
            "0 °C à +2 °C (sous glace fondante)",
            "0 °C à +4 °C",
            "0 °C à +3 °C",
            "0 °C à +4 °C",
            "≤ -18 °C",
            "≥ +63 °C"
        )
    })
    st.table(temp_data)
