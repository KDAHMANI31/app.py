import streamlit as st
import pandas as pd
from datetime import date
import io
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

st.set_page_config(page_title="Référentiel HACCP & BPH - Algérie (DZ)", layout="wide")
st.title("🇩🇿 Référentiel Réglementaire HACCP & BPH (Algérie)")
st.markdown("Base juridique complète de la sécurité sanitaire des aliments (DZ), grille d'audit interactive et export **Excel professionnel**.")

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

temperatures_dz = (
    ("Viandes hachées et préparations de viandes", "0 C à +2 C", "Arrêté du 24/01/2017"),
    ("Poissons frais, crustacés et mollusques", "0 C à +2 C (sous glace fondante)", "Arrêté du 24/01/2017"),
    ("Viandes fraîches (boucherie) et volailles", "0 C à +4 C", "Arrêté du 24/01/2017"),
    ("Plats cuisinés élaborés à l'avance (PCEA) réfrigérés", "0 C à +3 C", "Arrêté du 24/01/2017"),
    ("Produits laitiers frais, desserts lactés et pâtisseries à la crème", "0 C à +4 C", "Arrêté du 24/01/2017"),
    ("Produits surgelés et glaces", "Inférieure ou égale à -18 C", "Arrêté du 24/01/2017"),
    ("Plats maintenus en liaison chaude", "Supérieure ou égale à +63 C", "Arrêté du 24/01/2017")
)
def style_onglet(ws, titre_banniere, entetes, largeurs, lignes_donnees, col_statut=None):
    nb_cols = len(entetes)
    derniere_col = chr(64 + nb_cols)
    ws.merge_cells(f"A1:{derniere_col}1")
    ws["A1"] = titre_banniere
    ws["A1"].font = Font(name="Calibri", size=13, bold=True, color="FFFFFF")
    ws["A1"].fill = PatternFill(start_color="1B365D", end_color="1B365D", fill_type="solid")
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 35
    ws.row_dimensions[3].height = 28

    bord = Border(left=Side(style="thin", color="CBD5E0"), right=Side(style="thin", color="CBD5E0"), top=Side(style="thin", color="CBD5E0"), bottom=Side(style="thin", color="CBD5E0"))
    for c_i, h in enumerate(entetes, 1):
        c = ws.cell(row=3, column=c_i, value=h)
        c.font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
        c.fill = PatternFill(start_color="2C5282", end_color="2C5282", fill_type="solid")
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = bord

    for idx_col, w in enumerate(largeurs, 1):
        ws.column_dimensions[chr(64 + idx_col)].width = w

    for r_i, ligne in enumerate(lignes_donnees, start=4):
        ws.row_dimensions[r_i].height = 42
        bg = PatternFill(start_color="F7FAFC" if r_i % 2 == 0 else "FFFFFF", end_color="F7FAFC" if r_i % 2 == 0 else "FFFFFF", fill_type="solid")
        for c_i, val in enumerate(ligne, 1):
            c = ws.cell(row=r_i, column=c_i, value=val)
            c.border = bord
            c.fill = bg
            c.font = Font(name="Calibri", size=11, bold=(c_i == 1))
            c.alignment = Alignment(horizontal="center" if c_i == col_statut else "left", vertical="center", wrap_text=True)
            if col_statut and c_i == col_statut:
                if val == "Conforme":
                    c.fill = PatternFill(start_color="C6F6D5", end_color="C6F6D5", fill_type="solid")
                    c.font = Font(name="Calibri", size=11, bold=True, color="22543D")
                elif val == "Non Conforme":
                    c.fill = PatternFill(start_color="FED7D7", end_color="FED7D7", fill_type="solid")
                    c.font = Font(name="Calibri", size=11, bold=True, color="822727")

def generer_excel_pro(df_audit, taux):
    wb = Workbook()
    ws1 = wb.active
    ws1.title = "1. Audit HACCP & BPH"
    style_onglet(ws1, f"AUDIT HACCP & BPH (DZ) - {date.today().strftime('%d/%m/%Y')} | CONFORMITÉ : {taux} %", ("Catégorie", "Exigence Réglementaire", "Référence Loi", "Statut", "Observation"), (26, 50, 24, 18, 35), df_audit.values.tolist(), col_statut=4)

    ws2 = wb.create_sheet(title="2. Lois et Décrets DZ")
    style_onglet(ws2, "RECUEIL COMPLET DES LOIS ET DÉCRETS ALGÉRIENS (HYGIÈNE, BPH, HACCP & CPHS)", ("Texte de Loi / Décret", "Publication", "Domaine", "Exigences Clés Réglementaires"), (36, 18, 22, 75), lois_dz)

    ws3 = wb.create_sheet(title="3. Barème Températures")
    style_onglet(ws3, "BARÈME LÉGAL DES TEMPÉRATURES DE CONSERVATION (ARRÊTÉ DU 24 JANVIER 2017)", ("Catégorie de denrée", "Température réglementaire", "Référence légale"), (52, 32, 25), temperatures_dz)

    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()

tab1, tab2, tab3 = st.tabs(("📚 Lois & Décrets (DZ)", "✅ Grille d'Audit & Export Excel", "🌡️ Barème Températures"))

with tab1:
    st.subheader("Synthèse officielle de la réglementation algérienne")
    st.dataframe(pd.DataFrame(lois_dz, columns=("Texte de Loi / Décret", "Publication", "Domaine", "Exigences Clés Réglementaires")), use_container_width=True, hide_index=True)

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
    st.table(pd.DataFrame(temperatures_dz, columns=("Catégorie de denrée", "Température réglementaire", "Référence légale")))
