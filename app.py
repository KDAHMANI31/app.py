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
    {"Catégorie de denrée": "Viandes fraîches (boucherie) et volailles", "Température réglementaire": "0 C à +4 C", "Référence": "Arrêté du 24/01/2017"},
    {"Catégorie de denrée": "Plats cuisinés élaborés à l'avance (PCEA) réfrigérés", "Température réglementaire": "0 C à +3 C", "Référence": "Arrêté du 24/01/2017"},
    {"Catégorie de denrée": "Produits laitiers frais, desserts lactés et pâtisseries à la crème", "Température réglementaire": "0 C à +4 C", "Référence": "Arrêté du 24/01/2017"},
    {"Catégorie de denrée": "Produits surgelés et glaces", "Température réglementaire": "Inférieure ou égale à -18 C", "Référence": "Arrêté du 24/01/2017"},
    {"Catégorie de denrée": "Plats maintenus en liaison chaude", "Température réglementaire": "Supérieure ou égale à +63 C", "Référence": "Arrêté du 24/01/2017"}
)

# --- 4. FONCTION DE GÉNÉRATION EXCEL MULTI-ONGLETS COLORÉ ---
def creer_excel_reglementaire_pro(df_audit_actuel, taux_conf):
    wb = Workbook()

    font_titre = Font(name="Calibri", size=14, bold=True, color="FFFFFF")
    fill_titre = PatternFill(start_color="1B365D", end_color="1B365D", fill_type="solid")
    font_header = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    fill_header = PatternFill(start_color="2C5282", end_color="2C5282", fill_type="solid")
    fill_pair = PatternFill(start_color="F7FAFC", end_color="F7FAFC", fill_type="solid")
    fill_impair = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")

    fill_vert = PatternFill(start_color="C6F6D5", end_color="C6F6D5", fill_type="solid")
    font_vert = Font(name="Calibri", size=11, bold=True, color="22543D")
    fill_rouge = PatternFill(start_color="FED7D7", end_color="FED7D7", fill_type="solid")
    font_rouge = Font(name="Calibri", size=11, bold=True, color="822727")
    fill_gris = PatternFill(start_color="EDF2F7", end_color="EDF2F7", fill_type="solid")
    font_gris = Font(name="Calibri", size=11, italic=True, color="4A5568")

    thin_border = Border(
        left=Side(style='thin', color='CBD5E0'),
        right=Side(style='thin', color='CBD5E0'),
        top=Side(style='thin', color='CBD5E0'),
        bottom=Side(style='thin', color='CBD5E0')
    )

    # ONGLET 1 : GRILLE D'AUDIT BPH & HACCP
    ws1 = wb.active
    ws1.title = "1. Audit BPH & HACCP"

    ws1.merge_cells("A1:E1")
    ws1["A1"] = f"GRILLE D'AUDIT RÉGLEMENTAIRE HACCP & BPH (DZ) - {date.today().strftime('%d/%m/%Y')} | CONFORMITÉ : {taux_conf} %"
    ws1["A1"].font = font_titre
    ws1["A1"].fill = fill_titre
    ws1["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws1.row_dimensions[1].height = 35

    entetes1 = ("Catégorie", "Exigence Réglementaire", "Référence Loi / Décret", "Statut", "Observation / Action")
    ws1.row_dimensions[3].height = 28
    for col_idx, titre in enumerate(entetes1, 1):
        c = ws1.cell(row=3, column=col_idx, value=titre)
        c.font = font_header
        c.fill = fill_header
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = thin_border

    largeurs1 = {"A": 28, "B": 48, "C": 25, "D": 18, "E": 35}
    for col_l, larg in largeurs1.items():
        ws1.column_dimensions[col_l].width = larg

    for r_idx, row in df_audit_actuel.iterrows():
        excel_row = r_idx + 4
        ws1.row_dimensions[excel_row].height = 35
        row_bg = fill_pair if excel_row % 2 == 0 else fill_impair

        vals = (row["Catégorie"], row["Exigence"], row["Référence"], row["Statut"], row["Observation"])
        for c_idx, val in enumerate(vals, 1):
            cell = ws1.cell(row=excel_row, column=c_idx, value=val)
            cell.border = thin_border
            cell.font = Font(name="Calibri", size=11)
            cell.fill = row_bg

            if c_idx in (3, 4):
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

            if c_idx == 4:
                if val == "Conforme":
                    cell.fill = fill_vert
                    cell.font = font_vert
                elif val == "Non Conforme":
                    cell.fill = fill_rouge
                    cell.font = font_rouge
                else:
                    cell.fill = fill_gris
                    cell.font = font_gris

    # ONGLET 2 : RECUEIL DES LOIS & DÉCRETS DZ
    ws2 = wb.create_sheet(title="2. Lois et Décrets DZ")

    ws2.merge_cells("A1:E1")
    ws2["A1"] = "RECUEIL COMPLET DE LA RÉGLEMENTATION ALGÉRIENNE (HYGIÈNE, BPH, HACCP & CPHS)"
    ws2["A1"].font = font_titre
    ws2["A1"].fill = fill_titre
    ws2["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws2.row_dimensions[1].height = 35

    entetes2 = ("Texte de Loi / Décret", "Publication / Date", "Domaine", "Thème Principal", "Exigences Clés (BPH & HACCP)")
    ws2.row_dimensions[3].height = 28
    for col_idx, titre in enumerate(entetes2, 1):
        c = ws2.cell(row=3, column=col_idx, value=titre)
        c.font = font_header
        c.fill = fill_header
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = thin_border

    largeurs2 = {"A": 34, "B": 22, "C": 22, "D": 35, "E": 65}
    for col_l, larg in largeurs2.items():
        ws2.column_dimensions[col_l].width = larg

    for idx, loi in enumerate(reglementation_dz, start=4):
        ws2.row_dimensions[idx].height = 55
        row_bg = fill_pair if idx % 2 == 0 else fill_impair
        vals = (loi["Texte de Loi / Décret"], loi["Journal Officiel / Date"], loi["Domaine"], loi["Thème Principal"], loi["Exigences Clés (BPH & HACCP)"])

        for c_idx, val in enumerate(vals, 1):
            cell = ws2.cell(row=idx, column=c_idx, value=val)
            cell.border = thin_border
            cell.fill = row_bg
            cell.font = Font(name="Calibri", size=11, bold=(c_idx == 1))
            if c_idx in (2, 3):
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    # ONGLET 3 : BARÈME DES TEMPÉRATURES
    ws3 = wb.create_sheet(title="3. Barème Températures")

    ws3.merge_cells("A1:C1")
    ws3["A1"] = "BARÈME LÉGAL DES TEMPÉRATURES DE CONSERVATION (ARRÊTÉ DU 24 JANVIER 2017)"
    ws3["A1"].font = font_titre
    ws3["A1"].fill = fill_titre
    ws3["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws3.row_dimensions[1].height = 35

    entetes3 = ("Catégorie de denrée alimentaire", "Température réglementaire", "Référence légale")
    ws3.row_dimensions[3].height = 28
    for col_idx, titre in enumerate(entetes3, 1):
        c = ws3.cell(row=3, column=col_idx, value=titre)
        c.font = font_header
        c.fill = fill_header
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = thin_border

    largeurs3 = {"A": 52, "B": 32, "C": 25}
    for col_l, larg in largeurs3.items():
        ws3.column_dimensions[col_l].width = larg

    for idx, t_item in enumerate(temp_data_list, start=4):
        ws3.row_dimensions[idx].height = 30
        row_bg = fill_pair if idx % 2 == 0 else fill_impair
        vals = (t_item["Catégorie de denrée"], t_item["Température réglementaire"], t_item["Référence"])

        for c_idx, val in enumerate(vals, 1):
            cell = ws3.cell(row=idx, column=c_idx, value=val)
            cell.border = thin_border
            cell.fill = row_bg
            cell.font = Font(name="Calibri", size=11, bold=(c_idx == 2))
            if c_idx in (2, 3):
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    output = io.BytesIO()
    wb.save(output)
    return output.getvalue()

# --- 5. INTERFACE UTILISATEUR STREAMLIT ---
onglet1, onglet2, onglet3 = st.tabs(("📚 Textes de Loi & Décrets (DZ)", "✅ Grille d'Audit & Export Excel", "🌡️ Barème Températures (DZ)"))

with onglet1:
    st.subheader("Recueil complet des lois et décrets algériens en vigueur")
    df_lois = pd.DataFrame(reglementation_dz)
    domaines_dispo = tuple(df_lois["Domaine"].unique())
    filtre_domaine = st.multiselect("Filtrer par domaine :", options=domaines_dispo, default=domaines_dispo)
    df_lois_filtre = df_lois[df_lois["Domaine"].isin(filtre_domaine)]
    st.dataframe(df_lois_filtre, use_container_width=True, hide_index=True)
with onglet2:
    st.subheader("Grille de contrôle réglementaire (Auto-évaluation)")
    st.markdown("Évaluez chaque exigence ci-dessous, puis téléchargez votre **classeur Excel complet et coloré (3 onglets)**.")

    resultats_audit = list()
    for i, item in enumerate(checklist_audit):
        col1, col2, col3 = st.columns((3, 1, 2))
        with col1:
            st.markdown(f"**{item['Catégorie']}** — {item['Exigence']} *({item['Référence']})*")
        with col2:
            statut = st.selectbox("Statut", ("Conforme", "Non Conforme", "Non Applicable"), key=f"statut_{i}", label_visibility="collapsed")
        with col3:
            obs = st.text_input("Observation", placeholder="Précision, zone ou action...", key=f"obs_{i}", label_visibility="collapsed")

        ligne_audit = {
            "Catégorie": item["Catégorie"],
            "Exigence": item["Exigence"],
            "Référence": item["Référence"],
            "Statut": statut,
            "Observation": obs
        }
        resultats_audit.append(ligne_audit)
        st.divider()

    df_audit = pd.DataFrame(resultats_audit)

    nb_conformes = len(df_audit[df_audit["Statut"] == "Conforme"])
    nb_non_conformes = len(df_audit[df_audit["Statut"] == "Non Conforme"])
    total_evalue = nb_conformes + nb_non_conformes
    taux = round((nb_conformes / total_evalue) * 100, 1) if total_evalue > 0 else 100.0

    col_m1, col_m2, col_m3 = st.columns(3)
    col_m1.metric("Taux de Conformité", f"{taux} %")
    col_m2.metric("Points Conformes", nb_conformes)
    col_m3.metric("Non-Conformités", nb_non_conformes)

    excel_pro_bytes = creer_excel_reglementaire_pro(df_audit, taux)

    st.download_button(
        label="📥 Télécharger le Classeur Excel Pro Coloré (Audit + Lois DZ + Températures)",
        data=excel_pro_bytes,
        file_name=f"Referentiel_Audit_HACCP_DZ_{date.today().strftime('%d_%m_%Y')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

with onglet3:
    st.subheader("Températures réglementaires de conservation (Arrêté du 24 janvier 2017)")
    st.table(pd.DataFrame(temp_data_list))

            "Catégorie": item["Catégorie"],
            "Exigence": item["Exigence"],
            "Référence": item["Référence"],
