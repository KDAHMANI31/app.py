import streamlit as st
import pandas as pd
from datetime import date
import io
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

st.set_page_config(page_title="Référentiel HACCP & BPH - Algérie (DZ)", layout="wide")
st.title("🇩🇿 Référentiel Réglementaire HACCP & BPH (Algérie)")
st.markdown("Base juridique complète de la sécurité sanitaire des aliments (DZ), grille d'audit interactive et export **Excel professionnel**.")

# 1. LOIS ET DÉCRETS ALGÉRIENS (DZ)
lois_dz = (
    ("Arrêté interministériel du 7 mai 2025", "JO 2025", "BPH & Locaux", "Hygiène en restauration : locaux lisses/étanches, caches-néons, évacuations anti-refoulement, vestiaires ventilés avec douches/casiers, lutte nuisibles, chaîne du froid."),
    ("Décret exécutif n° 17-140 du 11 avril 2017", "JO n° 24 (2017)", "HACCP & BPH", "Obligation des BPH et du système HACCP : marche en avant, séparation propre/souillé, hygiène du personnel, visite médicale, eau potable et gestion des déchets."),
    ("Loi n° 09-03 du 25 février 2009", "JO n° 15 (2009)", "Cadre Général", "Protection du consommateur et répression des fraudes : innocuité des denrées, conformité aux normes, traçabilité, autocontrôle et sanctions."),
    ("Décret exécutif n° 13-378 du 9 novembre 2013", "JO n° 58 (2013)", "Étiquetage & Lots", "Information du consommateur : dénomination, ingrédients, allergènes, poids net, DLC/DDM, numéro de lot, conditions de conservation et fabricant."),
    ("Arrêté interministériel du 24 janvier 2017", "JO n° 31 (2017)", "Températures", "Conservation : Viandes/volailles (0 à +4 C), Viandes hachées/poissons (0 à +2 C), Plats froids (0 à +3 C), Surgelés (-18 C), Liaison chaude (+63 C)."),
    ("Arrêté interministériel du 4 octobre 2016", "JO n° 39 (2017)", "Microbiologie", "Critères microbiologiques des denrées (Salmonella, Listeria, E. coli, Staphylocoques) pour analyses alimentaires et prélèvements de surfaces."),
    ("Arrêté du 27 mai 1998", "JO 1998", "Plats Témoins", "Prélèvement obligatoire d'échantillons (100g min.) de chaque plat servi, identifiés et conservés au froid (0 à +3 C) pendant 5 jours (120h)."),
    ("Décret exécutif n° 14-366 du 15 décembre 2014", "JO n° 74 (2014)", "Contaminants", "Limites maximales tolérées pour les contaminants chimiques, métaux lourds, mycotoxines et résidus dans les denrées alimentaires."),
    ("Décret exécutif n° 12-214 du 15 mai 2012", "JO n° 30 (2012)", "Additifs", "Liste positive des additifs alimentaires autorisés (colorants, conservateurs, antioxydants) et doses maximales d'incorporation."),
    ("Décret exécutif n° 16-299 du 23 novembre 2016", "JO n° 69 (2016)", "Matériaux Contact", "Obligation d'utiliser des bacs, plateaux (alvéoles œufs plastique) et ustensiles inertes, aptes au contact alimentaire, lavables et non toxiques."),
    ("Décret exécutif n° 05-09 du 8 janvier 2005", "JO n° 04 (2005)", "Sécurité (CPHS)", "Commission Paritaire d'Hygiène et de Sécurité (dès 9 travailleurs) : inspections mensuelles, sécurité machines, incendie et port des EPI.")
)

# 2. GRILLE D'AUDIT BPH & HACCP
audit_items = (
    ("1. Locaux & Infrastructures", "Sols, murs et plafonds lisses, étanches, sans fissures ni moisissures", "Arrêté 07/05/2025"),
    ("1. Locaux & Infrastructures", "Éclairage suffisant muni de caches-néons protecteurs en zones de production", "Arrêté 07/05/2025"),
    ("1. Locaux & Infrastructures", "Siphons et avaloirs fonctionnels, grilles propres, absence d'eau stagnante", "Décret 17-140"),
    ("2. Marche en avant & Flux", "Respect de la marche en avant (pas de croisement propre/souillé) et accès restreint", "Décret 17-140"),
    ("2. Marche en avant & Flux", "Absence totale de cartons et d'alvéoles d'œufs en carton en chambres froides", "Décrets 16-299 & 17-140"),
    ("3. Maîtrise Températures", "Chambres froides positives (0 à +4 C) et négatives (-18 C et moins) conformes", "Arrêté 24/01/2017"),
    ("3. Maîtrise Températures", "Maintien en liaison chaude (+63 C et plus) et refroidissement rapide (< 2h)", "Arrêté 24/01/2017"),
    ("4. Traçabilité & Réception", "Contrôle à réception (température, estampille vétérinaire, DLC/DDM)", "Décret 13-378"),
    ("4. Traçabilité & Réception", "Étiquetage secondaire (DLC interne) sur produits entamés et respect du FIFO", "Décret 17-140"),
    ("4. Traçabilité & Réception", "Prélèvement et conservation des plats témoins (petit-déjeuner, déjeuner, dîner)", "Arrêté 27/05/1998"),
    ("5. Hygiène du Personnel", "Port de la tenue complète et propre (coiffe, chaussures sécurité, sans bijoux)", "Décret 17-140"),
    ("5. Hygiène du Personnel", "Lave-mains équipés (commande non manuelle, savon bactéricide, essuie-mains)", "Arrêté 07/05/2025"),
    ("5. Hygiène du Personnel", "Vestiaires du personnel propres, ventilés, douches fonctionnelles et casiers fermés", "Arrêté 07/05/2025"),
    ("6. Nettoyage & Nuisibles", "Plan de nettoyage et désinfection appliqué et produits chimiques isolés", "Décret 17-140"),
    ("6. Nettoyage & Nuisibles", "Plan de lutte contre les nuisibles actif et absence totale d'infestation", "Arrêté 07/05/2025"),
    ("7. Analyses & CPHS", "Respect des critères microbiologiques (aliments/surfaces) et sécurité CPHS", "Arrêté 04/10/2016 & Décret 05-09")
)

# 3. BARÈME TEMPÉRATURES
temperatures_dz = (
    ("Viandes hachées et préparations de viandes", "0 C à +2 C", "Arrêté du 24/01/2017"),
    ("Poissons frais, crustacés et mollusques", "0 C à +2 C (sous glace fondante)", "Arrêté du 24/01/2017"),
    ("Viandes fraîches (boucherie) et volailles", "0 C à +4 C", "Arrêté du 24/01/2017"),
    ("Plats cuisinés élaborés à l'avance (PCEA) réfrigérés", "0 C à +3 C", "Arrêté du 24/01/2017"),
    ("Produits laitiers frais, desserts lactés et pâtisseries à la crème", "0 C à +4 C", "Arrêté du 24/01/2017"),
    ("Produits surgelés et glaces", "Inférieure ou égale à -18 C", "Arrêté du 24/01/2017"),
    ("Plats maintenus en liaison chaude", "Supérieure ou égale à +63 C", "Arrêté du 24/01/2017")
)

# 4. GÉNÉRATION EXCEL PROFESSIONNEL MULTI-ONGLETS
def generer_excel_pro(df_audit, taux):
    wb = Workbook()
    f_titre = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
    bg_titre = PatternFill(start_color="1B365D", end_color="1B365D", fill_type="solid")
    f_head = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    bg_head = PatternFill(start_color="2C5282", end_color="2C5282", fill_type="solid")
    bg_pair = PatternFill(start_color="F7FAFC", end_color="F7FAFC", fill_type="solid")
    bg_impair = PatternFill(start_color="FFFFFF", end_color="FFFFFF", fill_type="solid")
    bord = Border(left=Side(style='thin', color='CBD5E0'), right=Side(style='thin', color='CBD5E0'), top=Side(style='thin', color='CBD5E0'), bottom=Side(style='thin', color='CBD5E0'))

    # Onglet 1 : Audit
    ws1 = wb.active
    ws1.title = "1. Audit HACCP & BPH"
    ws1.merge_cells("A1:E1")
    ws1["A1"] = f"AUDIT RÉGLEMENTAIRE HACCP & BPH (DZ) - {date.today().strftime('%d/%m/%Y')} | CONFORMITÉ : {taux} %"
    ws1["A1"].font, ws1["A1"].fill, ws1["A1"].alignment = f_titre, bg_titre, Alignment(horizontal="center", vertical="center")
    ws1.row_dimensions[1].height = 35
    ws1.row_dimensions[3].height = 28

    for c_i, h in enumerate(("Catégorie", "Exigence Réglementaire", "Référence Loi", "Statut", "Observation"), 1):
        c = ws1.cell(row=3, column=c_i, value=h)
        c.font, c.fill, c.border, c.alignment = f_head, bg_head, bord, Alignment(horizontal="center", vertical="center", wrap_text=True)

    for col_l, w in (("A", 26), ("B", 50), ("C", 24), ("D", 18), ("E", 35)):
        ws1.column_dimensions[col_l].width = w

    for r_i, row in df_audit.iterrows():
        er = r_i + 4
        ws1.row_dimensions[er].height = 35
        bg = bg_pair if er % 2 == 0 else bg_impair
        for c_i, val in enumerate((row["Catégorie"], row["Exigence"], row["Référence"], row["Statut"], row["Observation"]), 1):
            c = ws1.cell(row=er, column=c_i, value=val)
            c.border, c.fill, c.font = bord, bg, Font(name="Calibri", size=11)
            c.alignment = Alignment(horizontal="center" if c_i in (3, 4) else "left", vertical="center", wrap_text=True)
            if c_i == 4:
                if val == "Conforme":
                    c.fill = PatternFill(start_color="C6F6D5", end_color="C6F6D5", fill_type="solid")
                    c.font = Font(name="Calibri", size=11, bold=True, color="22543D")
                elif val == "Non Conforme":
                    c.fill = PatternFill(start_color="FED7D7", end_color="FED7D7", fill_type="solid")
                    c.font = Font(name="Calibri", size=11, bold=True, color="822727")

    # Onglet 2 : Lois DZ
    ws2 = wb.create_sheet(title="2. Lois et Décrets DZ")
    ws2.merge_cells("A1:D1")
    ws2["A1"] = "RECUEIL COMPLET DES LOIS ET DÉCRETS ALGÉRIENS (HYGIÈNE, BPH, HACCP & CPHS)"
    ws2["A1"].font, ws2["A1"].fill, ws2["A1"].alignment = f_titre, bg_titre, Alignment(horizontal="center", vertical="center")
    ws2.row_dimensions[1].height = 35
    ws2.row_dimensions[3].height = 28

    for c_i, h in enumerate(("Texte de Loi / Décret", "Publication", "Domaine", "Exigences Clés Réglementaires"), 1):
        c = ws2.cell(row=3, column=c_i, value=h)
        c.font, c.fill, c.border, c.alignment = f_head, bg_head, bord, Alignment(horizontal="center", vertical="center", wrap_text=True)

    for col_l, w in (("A", 36), ("B", 18), ("C", 22), ("D", 75)):
        ws2.column_dimensions[col_l].width = w

    for idx, loi in enumerate(lois_dz, start=4):
        ws2.row_dimensions[idx].height = 48
        bg = bg_pair if idx % 2 == 0 else bg_impair
        for c_i, val in enumerate(loi, 1):
            c = ws2.cell(row=idx, column=c_i, value=val)
            c.border, c.fill = bord, bg
            c.font = Font(name="Calibri", size=11, bold=(c_i == 1))
            c.alignment = Alignment(horizontal="center" if c_i in (2, 3) else "left", vertical="center", wrap_text=True)
    # Onglet 3 : Températures
    ws3 = wb.create_sheet(title="3. Barème Températures")
    ws3.merge_cells("A1:C1")
    ws3["A1"] = "BARÈME LÉGAL DES TEMPÉRATURES DE CONSERVATION (ARRÊTÉ DU 24 JANVIER 2017)"
    ws3["A1"].font, ws3["A1"].fill, ws3["A1"].alignment = f_titre, bg_titre, Alignment(horizontal="center", vertical="center")
    ws3.row_dimensions[1].height = 35
    ws3.row_dimensions[3].height = 28

    for c_i, h in enumerate(("Catégorie de denrée", "Température réglementaire", "Référence légale"), 1):
        c = ws3.cell(row=3, column=c_i, value=h)
        c.font, c.fill, c.border, c.alignment = f_head, bg_head, bord, Alignment(horizontal="center", vertical="center", wrap_text=True)

    for col_l, w in (("A", 52), ("B", 32), ("C", 25)):
        ws3.column_dimensions[col_l].width = w

    for idx, t in enumerate(temperatures_dz, start=4):
        ws3.row_dimensions[idx].height = 30
        bg = bg_pair if idx % 2 == 0 else bg_impair
        for c_i, val in enumerate(t, 1):
            c = ws3.cell(row=idx, column=c_i, value=val)
            c.border, c.fill = bord, bg
            c.font = Font(name="Calibri", size=11, bold=(c_i == 2))
            c.alignment = Alignment(horizontal="center" if c_i in (2, 3) else "left", vertical="center", wrap_text=True)

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()

# 5. AFFICHAGE DES ONGLETS STREAMLIT
tab1, tab2, tab3 = st.tabs(("📚 Lois & Décrets (DZ)", "✅ Grille d'Audit & Export Excel", "🌡️ Barème Températures"))

with tab1:
    st.subheader("Synthèse officielle de la réglementation algérienne")
    df_lois = pd.DataFrame(lois_dz, columns=("Texte de Loi / Décret", "Publication", "Domaine", "Exigences Clés Réglementaires"))
    st.dataframe(df_lois, use_container_width=True, hide_index=True)

with tab2:
    st.subheader("Grille d'auto-évaluation réglementaire")
    lignes_audit = list()
    for i, (cat, ex, ref) in enumerate(audit_items):
        c1, c2, c3 = st.columns((3, 1, 2))
        c1.markdown(f"**{cat}** — {ex} *({ref})*")
        statut = c2.selectbox("Statut", ("Conforme", "Non Conforme", "Non Applicable"), key=f"s_{i}", label_visibility="collapsed")
        obs = c3.text_input("Observation", placeholder="Zone ou action...", key=f"o_{i}", label_visibility="collapsed")
        lignes_audit.append({"Catégorie": cat, "Exigence": ex, "Référence": ref, "Statut": statut, "Observation": obs})
        st.divider()

    df_res = pd.DataFrame(lignes_audit)
    ok = len(df_res[df_res["Statut"] == "Conforme"])
    ko = len(df_res[df_res["Statut"] == "Non Conforme"])
    taux = round((ok / (ok + ko)) * 100, 1) if (ok + ko) > 0 else 100.0

    m1, m2, m3 = st.columns(3)
    m1.metric("Taux de Conformité", f"{taux} %")
    m2.metric("Points Conformes", ok)
    m3.metric("Non-Conformités", ko)

    st.download_button(
        label="📥 Télécharger le Classeur Excel Pro Coloré (Audit + Lois DZ + Températures)",
        data=generer_excel_pro(df_res, taux),
        file_name=f"Audit_Reglementaire_HACCP_DZ_{date.today().strftime('%d_%m_%Y')}.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )

with tab3:
    st.subheader("Températures légales de conservation (Arrêté du 24 janvier 2017)")
    df_temp = pd.DataFrame(temperatures_dz, columns=("Catégorie de denrée", "Température réglementaire", "Référence légale"))
    st.table(df_temp)
