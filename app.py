import streamlit as st
import pandas as pd
import io

# Configuration de la page
st.set_page_config(page_title="Audit Transactions MTS", layout="wide")
st.title("Tableau de Bord d'Audit & Conformité - Agence MTS_OCTOBRE")

# 1. Chargement et Nettoyage des données
@st.cache_data
def load_data(file_name):
    df = pd.read_excel(file_name)
    
    # Conversion des dates
    df['TRANSACTION_TIME'] = pd.to_datetime(df['TRANSACTION_TIME'])
    df['DATE'] = df['TRANSACTION_TIME'].dt.date
    
    # Correction des montants (Division par 100 en arrière-plan)
    if 'PAID_IN_AMOUNT' in df.columns:
        df['PAID_IN_AMOUNT'] = df['PAID_IN_AMOUNT'] / 100.0
    if 'WITHDRAW_AMOUNT' in df.columns:
        df['WITHDRAW_AMOUNT'] = df['WITHDRAW_AMOUNT'] / 100.0
        
    return df

# Charger le fichier Excel principal
try:
    df_clean = load_data("data_10.xlsx")
except Exception as e:
    st.error("❌ Erreur : Le fichier Excel 'data_10.xlsx' est introuvable. Placez-le dans le même dossier.")
    st.stop()

# Liste globale de tous les points de vente uniques
liste_points_uniques = sorted(df_clean['IDENTITY_MNEMONIC'].unique().tolist())

# Initialisation des variables de navigation globale
if 'selected_point' not in st.session_state:
    st.session_state.selected_point = "Tous"
if 'navigation_page' not in st.session_state:
    st.session_state.navigation_page = "🏬 Points MTS "

# Fonction utilitaire pour exporter un DataFrame spécifique en fichier Excel téléchargeable
def to_excel(df_to_download):
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        df_to_download.to_excel(writer, index=False, sheet_name='Données_Filtrées')
    return output.getvalue()

# BARRE LATÉRALE : Menu de Navigation principal (Contrôle le changement d'onglet physique)
st.sidebar.header(" Navigation & Filtres")

# Sélection de la page via la sidebar pour garantir la synchronisation suite à un clic de bouton
options_menu = [
    "🏬 Points MTS ",
    "ℹ️ data_initial", 
    "⏱️ Opérations Successives", 
    "👥 Clients par Point", 
    "💰 Seuils Cash-In", 
    "📅 Flux Journaliers"
]

# Déterminer l'index actuel dans le menu
current_index = options_menu.index(st.session_state.navigation_page) if st.session_state.navigation_page in options_menu else 0

page_active = st.sidebar.radio(
    "Accéder à l'analyse :", 
    options_menu, 
    index=current_index,
    key="navigation_radio"
)
st.session_state.navigation_page = page_active

# Bouton général de réinitialisation des filtres dans la sidebar
if st.sidebar.button("🔄 Réinitialiser tous les filtres"):
    st.session_state.selected_point = "Tous"
    st.session_state.navigation_page = "🏬 Points MTS "
    st.rerun()


# -----------------------------------------------------
# PAGE 1 : POINTS MTS (TCD INTERACTIF)
# -----------------------------------------------------
if st.session_state.navigation_page == "🏬 Points MTS ":
    st.subheader("Analyse des Volumes par Point de Vente ")
    st.info("💡 Cliquez sur le bouton de recherche d'un point pour charger ses données et basculer instantanément sur son listing d'opérations.")
    
    tcd_points = df_clean['IDENTITY_MNEMONIC'].value_counts().reset_index()
    tcd_points.columns = ['Point de Vente', 'Nombre Total Transactions']
    
    # Affichage sous forme de lignes claires avec bouton d'envoi immédiat
    for idx, r in tcd_points.iterrows():
        col1, col2, col3 = st.columns([4, 2, 2])
        col1.write(r['Point de Vente'])
        col2.write(f"**{r['Nombre Total Transactions']}** opérations")
        
        # Action du bouton : Enregistre le point choisi, change de page cible et force le rechargement
        if col3.button(f"🔍 Voir les transactions", key=f"btn_go_{idx}"):
            st.session_state.selected_point = r['Point de Vente']
            st.session_state.navigation_page = "ℹ️ data_initial"
            st.rerun()

# -----------------------------------------------------
# PAGE 2 : DATA INITIAL (AVEC TÉLÉCHARGEMENT EXCEL CIBLÉ)
# -----------------------------------------------------
elif st.session_state.navigation_page == "ℹ️ data_initial":
    st.subheader("Base de Données Globale des Transactions")
    
    # Selectbox de filtrage fixé au début de l'onglet
    point_filtre = st.selectbox("Sélectionner un point de vente à afficher :", ["Tous"] + liste_points_uniques,
                                index=0 if st.session_state.selected_point == "Tous" else liste_points_uniques.index(st.session_state.selected_point) + 1)
    st.session_state.selected_point = point_filtre

    # Application stricte du filtre
    df_affichee = df_clean.copy()
    if st.session_state.selected_point != "Tous":
        df_affichee = df_affichee[df_affichee['IDENTITY_MNEMONIC'] == st.session_state.selected_point]
        st.success(f"🎯 Filtre Actif : Affichage exclusif des transactions du point **{st.session_state.selected_point}**")
    else:
        st.info("Affichage de l'ensemble des données (Aucun filtre appliqué).")
        
    # Bloc de téléchargement Excel dynamique
    excel_data = to_excel(df_affichee)
    nom_fichier = f"transactions_{st.session_state.selected_point.split('-')[0].strip() if st.session_state.selected_point != 'Tous' else 'globales'}.xlsx"
    
    st.download_button(
        label=f"📥 Télécharger ces {len(df_affichee)} transactions sous format Excel (.xlsx)",
        data=excel_data,
        file_name=nom_fichier,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        key="download_btn_data"
    )
    
    st.dataframe(df_affichee, use_container_width=True, hide_index=True)

# -----------------------------------------------------
# PAGE 3 : OPERATIONS SUCCESSIVES
# -----------------------------------------------------
elif st.session_state.navigation_page == "⏱️ Opérations Successives":
    st.subheader("Détection du fractionnement d'opérations (< 30 minutes)")
    
    point_seletionne_local = st.selectbox("Sélectionnez le point de vente à auditer :", liste_points_uniques,
                                          index=0 if st.session_state.selected_point == "Tous" else liste_points_uniques.index(st.session_state.selected_point))
    st.session_state.selected_point = point_seletionne_local
    
    # Algorithme temporel appliqué sur le point choisi
    df_pt_succ = df_clean[df_clean['IDENTITY_MNEMONIC'] == st.session_state.selected_point].sort_values(by=['OTHER_PARTY', 'TRANSACTION_TIME'])
    successive_list = []
    
    for i in range(len(df_pt_succ) - 1):
        row1 = df_pt_succ.iloc[i]
        row2 = df_pt_succ.iloc[i+1]
        
        if (row1['OTHER_PARTY'] == row2['OTHER_PARTY']) and (pd.notnull(row1['OTHER_PARTY'])):
            diff = (row2['TRANSACTION_TIME'] - row1['TRANSACTION_TIME']).total_seconds() / 60.0
            if 0 <= diff <= 30:
                successive_list.append({
                    "Client (Other Party)": row1['OTHER_PARTY'],
                    "Index Trx 1": row1['TRANS_INDEX'],
                    "Index Trx 2": row2['TRANS_INDEX'],
                    "Heure Trx 1": row1['TRANSACTION_TIME'],
                    "Heure Trx 2": row2['TRANSACTION_TIME'],
                    "Intervalle (Minutes)": round(diff, 2)
                })
                
    df_successive = pd.DataFrame(successive_list)
    
    if not df_successive.empty:
        st.warning(f"⚠️ {len(df_successive)} alerte(s) de transactions successives détectée(s) pour ce point.")
        st.dataframe(df_successive, hide_index=True, use_container_width=True)
    else:
        st.success("✅ Aucune anomalie de fractionnement de moins de 30 min détectée sur ce point.")

# -----------------------------------------------------
# PAGE 4 : CLIENTS PAR POINT
# -----------------------------------------------------
elif st.session_state.navigation_page == "👥 Clients par Point":
    st.subheader("Analyse de la Clientèle")
    
    point_seletionne_local = st.selectbox("Sélectionnez le point de vente à analyser :", liste_points_uniques,
                                          index=0 if st.session_state.selected_point == "Tous" else liste_points_uniques.index(st.session_state.selected_point))
    st.session_state.selected_point = point_seletionne_local
    
    df_filtered_client = df_clean[df_clean['IDENTITY_MNEMONIC'] == st.session_state.selected_point]
    df_clients_res = df_filtered_client.groupby('OTHER_PARTY').size().reset_index(name='Nombre Total Transactions')
    df_clients_res = df_clients_res.sort_values(by='Nombre Total Transactions', ascending=False)
    
    st.dataframe(df_clients_res, hide_index=True, use_container_width=True)

# -----------------------------------------------------
# PAGE 5 : SEUILS CASH-IN
# -----------------------------------------------------
elif st.session_state.navigation_page == "💰 Seuils Cash-In":
    st.subheader("Vérification des Dépôts inférieurs à 200 MRU")
    
    point_seletionne_local = st.selectbox("Sélectionnez le point de vente à vérifier :", liste_points_uniques,
                                          index=0 if st.session_state.selected_point == "Tous" else liste_points_uniques.index(st.session_state.selected_point))
    st.session_state.selected_point = point_seletionne_local
    
    df_filtered_seuil = df_clean[df_clean['IDENTITY_MNEMONIC'] == st.session_state.selected_point].copy()
    df_filtered_seuil['IS_CASHIN'] = df_filtered_seuil['PAID_IN_AMOUNT'] > 0
    df_filtered_seuil['CASHIN_SOUS_SEUIL'] = (df_filtered_seuil['IS_CASHIN']) & (df_filtered_seuil['PAID_IN_AMOUNT'] < 200)
    
    total_cashin = df_filtered_seuil['IS_CASHIN'].sum()
    sous_seuil = df_filtered_seuil['CASHIN_SOUS_SEUIL'].sum()
    
    col_ind1, col_ind2 = st.columns(2)
    col_ind1.metric("Total Dépôts (Cash-In)", int(total_cashin))
    col_ind2.metric("Dépôts sous le Seuil (< 200 MRU)", int(sous_seuil))
    
    df_sous_seuil_visu = df_filtered_seuil[df_filtered_seuil['CASHIN_SOUS_SEUIL']]
    st.markdown("**Liste détaillée des transactions inférieures au seuil (200 MRU) :**")
    st.dataframe(df_sous_seuil_visu, hide_index=True, use_container_width=True)

# -----------------------------------------------------
# PAGE 6 : FLUX JOURNALIERS
# -----------------------------------------------------
elif st.session_state.navigation_page == "📅 Flux Journaliers":
    st.subheader("Suivi des Flux Quotidiens Financiers")
    
    point_seletionne_local = st.selectbox("Sélectionnez le point de vente :", liste_points_uniques,
                                          index=0 if st.session_state.selected_point == "Tous" else liste_points_uniques.index(st.session_state.selected_point))
    st.session_state.selected_point = point_seletionne_local
    
    df_filtered_flux = df_clean[df_clean['IDENTITY_MNEMONIC'] == st.session_state.selected_point]
    flux_j_res = df_filtered_flux.groupby('DATE').agg(
        Total_Cash_In_Corrigé=('PAID_IN_AMOUNT', 'sum'),
        Total_Cash_Out_Corrigé=('WITHDRAW_AMOUNT', 'sum')
    ).reset_index()
    
    st.dataframe(flux_j_res, hide_index=True, use_container_width=True)