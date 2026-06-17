import streamlit as st
import pandas as pd
from io import BytesIO
import matplotlib.pyplot as plt
import plotly.express as px
import math
import re

st.set_page_config(
    page_title="Alfacoating - Contrôle",
    page_icon="🏭",
    layout="wide"
)

st.markdown("""
<style>
.title-box {
    background: linear-gradient(90deg, #0f3d2e, #167a57);
    padding: 25px;
    border-radius: 20px;
    margin-bottom: 25px;
    color: white;
}
.kpi-card {
    background-color: #161b22;
    padding: 20px;
    border-radius: 18px;
    text-align: center;
    border: 1px solid #2d333b;
}
.big-font {
    font-size: 38px;
    font-weight: bold;
}
.small-font {
    font-size: 18px;
}
</style>
""", unsafe_allow_html=True)

st.markdown("""
<div class="title-box">
    <h1>🏭 Alfacoating - Outil de Contrôle</h1>
    <p>Contrôle des prévisions et contrôle des approvisionnements.</p>
</div>
""", unsafe_allow_html=True)

if "page" not in st.session_state:
    st.session_state.page = "previsions"

col_btn1, col_btn2 = st.columns(2)

with col_btn1:
    if st.button("📊 Contrôle Prévisions", use_container_width=True):
        st.session_state.page = "previsions"

with col_btn2:
    if st.button("📦 Contrôle Approvisionnement", use_container_width=True):
        st.session_state.page = "approvisionnement"


def nettoyer_nombre(val):
    if pd.isna(val):
        return 0

    val = str(val)
    val = val.replace(" ", "")
    val = val.replace(",", ".")

    try:
        return float(val)
    except:
        return 0


def exporter_excel(df_export):
    output = BytesIO()

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df_export.to_excel(
            writer,
            index=False,
            sheet_name="Résultat"
        )

    output.seek(0)
    return output


def extraire_code_article(texte):
    if pd.isna(texte):
        return None

    texte = str(texte).strip().upper()

    match = re.search(r"\[(.*?)\]", texte)

    if match:
        return match.group(1).strip().upper()

    return texte


# =========================================================
# PAGE 1 : CONTRÔLE PRÉVISIONS
# =========================================================

def page_controle_previsions():

    st.title("📊 Contrôle des Prévisions par Article")

    fichier1 = st.file_uploader(
        "Importer le fichier 1 : Règle de stock minimum",
        type=["xlsx", "xls"],
        key="prevision_fichier1"
    )

    fichier2 = st.file_uploader(
        "Importer le fichier 2 : Modèle d'article",
        type=["xlsx", "xls"],
        key="prevision_fichier2"
    )

    if fichier1 and fichier2:

        try:
            df1 = pd.read_excel(fichier1)
            df2 = pd.read_excel(fichier2)

            st.subheader("Aperçu des fichiers")

            col1, col2 = st.columns(2)

            with col1:
                st.write("Fichier 1")
                st.dataframe(df1.head(), use_container_width=True)

            with col2:
                st.write("Fichier 2")
                st.dataframe(df2.head(), use_container_width=True)

            colonnes_fichier1 = ["ID", "Prévisions", "Article"]
            colonnes_fichier2 = ["ID", "Quantité prévue", "Articles"]

            manquantes_f1 = [c for c in colonnes_fichier1 if c not in df1.columns]
            manquantes_f2 = [c for c in colonnes_fichier2 if c not in df2.columns]

            if len(manquantes_f1) > 0:
                st.error(f"❌ Colonnes manquantes dans fichier 1 : {manquantes_f1}")
                st.stop()

            if len(manquantes_f2) > 0:
                st.error(f"❌ Colonnes manquantes dans fichier 2 : {manquantes_f2}")
                st.stop()

            df1 = df1.rename(columns={
                "Prévisions": "prevision_fichier1",
                "Article": "article_fichier1"
            })

            df2 = df2.rename(columns={
                "Quantité prévue": "quantite_prevue_fichier2",
                "Articles": "article_fichier2"
            })

            df1["ID"] = df1["ID"].astype(str).str.strip()
            df2["ID"] = df2["ID"].astype(str).str.strip()

            df1["prevision_fichier1"] = df1["prevision_fichier1"].apply(nettoyer_nombre)
            df2["quantite_prevue_fichier2"] = df2["quantite_prevue_fichier2"].apply(nettoyer_nombre)

            df1["code_article"] = df1["article_fichier1"].apply(extraire_code_article)
            df2["code_article"] = df2["article_fichier2"].apply(extraire_code_article)

            resultat = pd.merge(
                df1[["ID", "code_article", "article_fichier1", "prevision_fichier1"]],
                df2[["ID", "code_article", "article_fichier2", "quantite_prevue_fichier2"]],
                on="code_article",
                how="inner",
                suffixes=("_fichier1", "_fichier2")
            )

            resultat["Statut"] = resultat.apply(
                lambda row: "OK"
                if row["prevision_fichier1"] == row["quantite_prevue_fichier2"]
                else "NOT OK",
                axis=1
            )

            resultat["Difference"] = (
                resultat["prevision_fichier1"]
                - resultat["quantite_prevue_fichier2"]
            )

            df_ok = resultat[resultat["Statut"] == "OK"]
            df_not_ok = resultat[resultat["Statut"] == "NOT OK"]

            st.subheader("📊 Résultat global")
            st.dataframe(resultat, use_container_width=True)

            c1, c2, c3 = st.columns(3)

            with c1:
                st.success(f"Nombre OK : {len(df_ok)}")

            with c2:
                st.error(f"Nombre NOT OK : {len(df_not_ok)}")

            with c3:
                st.info(f"Articles communs trouvés : {len(resultat)}")

            st.subheader("📥 Exporter les résultats")

            col1, col2, col3 = st.columns(3)

            with col1:
                st.download_button(
                    "Télécharger fichier OK",
                    data=exporter_excel(df_ok),
                    file_name="resultat_ok.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )

            with col2:
                st.download_button(
                    "Télécharger fichier NOT OK",
                    data=exporter_excel(df_not_ok),
                    file_name="resultat_not_ok.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )

            with col3:
                st.download_button(
                    "Télécharger fichier global",
                    data=exporter_excel(resultat),
                    file_name="resultat_global.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )

        except Exception as e:
            st.error(f"❌ Erreur : {e}")

    else:
        st.info("📌 Importez les deux fichiers Excel pour commencer le contrôle.")


# =========================================================
# PAGE 2 : CONTRÔLE APPROVISIONNEMENT
# =========================================================

STATUTS = [
    "Tous",
    "OK",
    "Surstock",
    "Surapprovisionnement",
    "Sous-approvisionnement"
]


def analyser_ligne(row):
    stock = row["En stock"]
    prevision = row["Prévisions"]
    qmin = row["Quantité minimum"]
    qmax = row["Quantité maximale"]
    multiple = row["Multiple Qté"]

    ecart = 0
    a_commander = 0

    if prevision > 0 and stock > prevision:
        statut = "Surstock"
        ecart = stock - prevision
        diagnostic = "Stock actuel supérieur à la prévision positive"

    elif prevision > qmax:
        depassement = prevision - qmax
        ecart = depassement

        if multiple > 0 and depassement <= multiple:
            statut = "OK"
            diagnostic = "Dépassement toléré car inférieur ou égal au Multiple Qté"
        else:
            statut = "Surapprovisionnement"
            diagnostic = "Prévision supérieure à la quantité maximale"

    elif prevision < qmin:
        manque = qmin - prevision
        ecart = manque

        if multiple > 0 and manque <= multiple:
            statut = "OK"
            diagnostic = "Manque toléré car inférieur ou égal au Multiple Qté"
        else:
            statut = "Sous-approvisionnement"
            diagnostic = "Prévision inférieure à la quantité minimum"

            if multiple > 0:
                a_commander = math.ceil(manque / multiple) * multiple
            else:
                a_commander = manque

    else:
        statut = "OK"
        ecart = 0
        diagnostic = "Prévision correcte entre minimum et maximum"

    return pd.Series([
        statut,
        ecart,
        diagnostic,
        a_commander
    ])


def cause_surapprovisionnement(row):
    if row["Statut"] != "Surapprovisionnement":
        return ""

    ecart = row["Écart"]
    stock = row["En stock"]

    if ecart <= stock:
        return f"Cause stock : {ecart:.0f} unités du stock existant"

    part_stock = stock
    part_appro = ecart - stock

    return (
        f"Cause mixte : {part_stock:.0f} unités du stock existant "
        f"+ {part_appro:.0f} unités de l'approvisionnement"
    )


def page_controle_approvisionnement():

    st.title("📦 Contrôle Approvisionnement")

    fichier = st.file_uploader(
        "📥 Importer le fichier Excel des règles de stock minimum",
        type=["xlsx", "xls"],
        key="approvisionnement_fichier"
    )

    if fichier is not None:

        try:
            df = pd.read_excel(fichier)

            st.success("✅ Fichier importé avec succès")

            colonnes_obligatoires = [
                "En stock",
                "Prévisions",
                "Quantité minimum",
                "Quantité maximale",
                "Multiple Qté"
            ]

            colonnes_manquantes = [
                c for c in colonnes_obligatoires if c not in df.columns
            ]

            if len(colonnes_manquantes) > 0:
                st.error(f"❌ Colonnes manquantes : {colonnes_manquantes}")
                st.stop()

            for col in colonnes_obligatoires:
                df[col] = df[col].apply(nettoyer_nombre)

            df[[
                "Statut",
                "Écart",
                "Diagnostic",
                "À commander calculé"
            ]] = df.apply(analyser_ligne, axis=1)

            df["Cause surapprovisionnement"] = df.apply(
                cause_surapprovisionnement,
                axis=1
            )

            total_articles = len(df)
            total_surstock = len(df[df["Statut"] == "Surstock"])
            total_sur = len(df[df["Statut"] == "Surapprovisionnement"])
            total_sous = len(df[df["Statut"] == "Sous-approvisionnement"])

            c1, c2, c3, c4 = st.columns(4)

            with c1:
                st.markdown(f"""
                <div class="kpi-card">
                    <div class="small-font">📦 Total articles</div>
                    <div class="big-font">{total_articles}</div>
                </div>
                """, unsafe_allow_html=True)

            with c2:
                st.markdown(f"""
                <div class="kpi-card">
                    <div class="small-font">🟣 Surstock</div>
                    <div class="big-font">{total_surstock}</div>
                </div>
                """, unsafe_allow_html=True)

            with c3:
                st.markdown(f"""
                <div class="kpi-card">
                    <div class="small-font">🔴 Surapprovisionnement</div>
                    <div class="big-font">{total_sur}</div>
                </div>
                """, unsafe_allow_html=True)

            with c4:
                st.markdown(f"""
                <div class="kpi-card">
                    <div class="small-font">🟠 Sous-approvisionnement</div>
                    <div class="big-font">{total_sous}</div>
                </div>
                """, unsafe_allow_html=True)

            st.divider()

            df_graph = df.copy()

            colonnes_possibles = [
                "Article",
                "Référence",
                "Nom",
                "Produit"
            ]

            colonne_nom = None

            for col in colonnes_possibles:
                if col in df_graph.columns:
                    colonne_nom = col
                    break

            if colonne_nom is None:
                df_graph["Article"] = df_graph.index.astype(str)
                df["Article"] = df.index.astype(str)
                colonne_nom = "Article"

            st.markdown("### 📈 Prévision par rapport aux limites")

            colA, colB = st.columns(2)

            with colA:
                nb_articles = st.slider(
                    "Nombre d'articles à afficher",
                    min_value=5,
                    max_value=min(100, len(df_graph)),
                    value=20
                )

            with colB:
                filtre_statut = st.selectbox(
                    "Filtrer par statut",
                    STATUTS
                )

            if filtre_statut != "Tous":
                df_graph = df_graph[df_graph["Statut"] == filtre_statut]

            liste_articles = df_graph[colonne_nom].astype(str).unique()

            articles_selectionnes = st.multiselect(
                "🔎 Choisir les articles à visualiser",
                options=sorted(liste_articles)
            )

            if len(articles_selectionnes) > 0:
                df_graph = df_graph[
                    df_graph[colonne_nom].isin(articles_selectionnes)
                ]

            df_graph = df_graph.sort_values(
                "Écart",
                ascending=False
            ).head(nb_articles)

            chart_data = df_graph.set_index(colonne_nom)[[
                "Prévisions",
                "Quantité minimum",
                "Quantité maximale"
            ]]

            st.line_chart(chart_data, use_container_width=True)

            st.divider()
            st.subheader("📊 Visualisations supplémentaires")

            st.markdown("### 📈 Tableau KPI dynamique")

            k1, k2, k3, k4 = st.columns(4)

            with k1:
                st.metric("Stock total", f"{int(df['En stock'].sum()):,}")

            with k2:
                st.metric("Prévision totale", f"{int(df['Prévisions'].sum()):,}")

            with k3:
                st.metric("Minimum total", f"{int(df['Quantité minimum'].sum()):,}")

            with k4:
                st.metric("Maximum total", f"{int(df['Quantité maximale'].sum()):,}")

            st.divider()

            st.markdown("### 🧠 Matrice de corrélation réelle")

            colonnes_correlation = [
                "En stock",
                "Prévisions",
                "Quantité minimum",
                "Quantité maximale",
                "Multiple Qté",
                "Écart",
                "À commander calculé"
            ]

            df_corr = df[colonnes_correlation].copy()
            matrice_corr = df_corr.corr()

            fig_corr = px.imshow(
                matrice_corr,
                text_auto=".2f",
                color_continuous_scale="RdBu_r",
                zmin=-1,
                zmax=1,
                aspect="auto"
            )

            fig_corr.update_layout(
                height=700,
                paper_bgcolor="#0e1117",
                plot_bgcolor="#0e1117",
                font_color="white",
                title="Matrice de corrélation entre les variables"
            )

            st.plotly_chart(fig_corr, use_container_width=True)

            st.divider()

            st.markdown("### 🥧 Répartition des statuts")

            statut_counts = df["Statut"].value_counts()

            fig, ax = plt.subplots()
            ax.pie(
                statut_counts.values,
                labels=statut_counts.index,
                autopct="%1.1f%%",
                startangle=90
            )
            ax.axis("equal")

            st.pyplot(fig)

            st.markdown("### 🔥 Heatmap des problèmes")

            heatmap_data = df[[
                colonne_nom,
                "En stock",
                "Prévisions",
                "Quantité minimum",
                "Quantité maximale",
                "Multiple Qté",
                "Écart",
                "À commander calculé",
                "Cause surapprovisionnement",
                "Statut"
            ]].copy()

            styled_heatmap = heatmap_data.style.background_gradient(
                cmap="Reds",
                subset=["Écart", "À commander calculé"]
            )

            st.dataframe(
                styled_heatmap,
                use_container_width=True,
                height=500
            )

            filtre = st.selectbox(
                "🔎 Filtrer les résultats",
                STATUTS,
                key="filtre_resultat"
            )

            if filtre == "Tous":
                df_affiche = df.copy()
            else:
                df_affiche = df[df["Statut"] == filtre]

            def colorer_statut(val):
                if val == "Surstock":
                    return "background-color:#8b5cf6;color:white;font-weight:bold"
                elif val == "Surapprovisionnement":
                    return "background-color:#ff4b4b;color:white;font-weight:bold"
                elif val == "Sous-approvisionnement":
                    return "background-color:#ffa500;color:black;font-weight:bold"
                elif val == "OK":
                    return "background-color:#28a745;color:white;font-weight:bold"
                return ""

            st.subheader("📊 Résultat de l’analyse")

            styled_df = df_affiche.style.map(
                colorer_statut,
                subset=["Statut"]
            )

            st.dataframe(
                styled_df,
                use_container_width=True,
                height=650
            )

            st.divider()

            st.subheader("🔴 Diagnostic détaillé")

            df_problemes = df[df["Statut"].isin([
                "Surstock",
                "Surapprovisionnement",
                "Sous-approvisionnement"
            ])]

            if len(df_problemes) == 0:
                st.success("✅ Aucun problème détecté")
            else:
                st.dataframe(
                    df_problemes,
                    use_container_width=True,
                    height=400
                )

            st.divider()

            st.subheader("📥 Télécharger les fichiers Excel")

            df_ok = df[df["Statut"] == "OK"]
            df_surstock = df[df["Statut"] == "Surstock"]
            df_sur = df[df["Statut"] == "Surapprovisionnement"]
            df_sous = df[df["Statut"] == "Sous-approvisionnement"]

            col1, col2, col3, col4, col5 = st.columns(5)

            with col1:
                st.download_button(
                    label="📊 Télécharger tout",
                    data=exporter_excel(df),
                    file_name="analyse_complete_alfacoating.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )

            with col2:
                st.download_button(
                    label="✅ Télécharger OK",
                    data=exporter_excel(df_ok),
                    file_name="articles_ok.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )

            with col3:
                st.download_button(
                    label="🟣 Télécharger Surstock",
                    data=exporter_excel(df_surstock),
                    file_name="surstock.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )

            with col4:
                st.download_button(
                    label="🔴 Télécharger Surapprovisionnement",
                    data=exporter_excel(df_sur),
                    file_name="surapprovisionnement.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )

            with col5:
                st.download_button(
                    label="🟠 Télécharger Sous-approvisionnement",
                    data=exporter_excel(df_sous),
                    file_name="sous_approvisionnement.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )

        except Exception as e:
            st.error(f"❌ Erreur : {e}")

    else:
        st.info("📌 Importez un fichier Excel pour commencer l’analyse.")


if st.session_state.page == "previsions":
    page_controle_previsions()

elif st.session_state.page == "approvisionnement":
    page_controle_approvisionnement()