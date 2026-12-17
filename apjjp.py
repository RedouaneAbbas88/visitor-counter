import base64
import hashlib
import io
import unicodedata
from datetime import date, timedelta

import msal
import pandas as pd
import plotly.express as px
import requests
import streamlit as st

st.set_page_config(page_title="Sales Intelligence", page_icon="📊", layout="wide")

# ---------------- CONFIGURATION ----------------
def norm(value):
    value = str(value or "").strip().lower()
    value = unicodedata.normalize("NFKD", value).encode("ascii", "ignore").decode()
    return " ".join(value.replace("_", " ").replace("-", " ").split())

def find_col(df, aliases):
    lookup = {norm(c): c for c in df.columns}
    for alias in aliases:
        if norm(alias) in lookup:
            return lookup[norm(alias)]
    return None

@st.cache_data(ttl=300, show_spinner="Actualisation depuis SharePoint...")
def load_workbook():
    cfg = st.secrets["sharepoint"]
    tenant_id = cfg["tenant_id"]
    client_id = cfg["client_id"]
    client_secret = cfg["client_secret"]
    share_url = cfg["share_url"]

    authority = f"https://login.microsoftonline.com/{tenant_id}"
    client = msal.ConfidentialClientApplication(
        client_id, authority=authority,
        client_credential=client_secret
    )
    token_result = client.acquire_token_for_client(
        scopes=["https://graph.microsoft.com/.default"]
    )
    if "access_token" not in token_result:
        raise RuntimeError(token_result.get("error_description", "Authentification Microsoft impossible."))

    # Resolve the shared workbook URL to a Microsoft Graph driveItem.
    encoded = base64.urlsafe_b64encode(share_url.encode("utf-8")).decode("ascii").rstrip("=")
    headers = {"Authorization": f"Bearer {token_result['access_token']}"}
    item_url = f"https://graph.microsoft.com/v1.0/shares/u!{encoded}/driveItem"
    item = requests.get(item_url, headers=headers, timeout=30)
    item.raise_for_status()
    content_url = item.json().get("@microsoft.graph.downloadUrl")
    if not content_url:
        drive_id = item.json()["parentReference"]["driveId"]
        item_id = item.json()["id"]
        content_url = f"https://graph.microsoft.com/v1.0/drives/{drive_id}/items/{item_id}/content"
    file_response = requests.get(content_url, headers=headers, timeout=60)
    file_response.raise_for_status()

    xls = pd.ExcelFile(io.BytesIO(file_response.content))
    required = cfg.get("sales_sheet", "Feuil1")
    users_name = cfg.get("users_sheet", "UTILISATEUR")
    sales_sheet = required if required in xls.sheet_names else xls.sheet_names[0]
    sales = pd.read_excel(xls, sheet_name=sales_sheet)
    users = pd.read_excel(xls, sheet_name=users_name) if users_name in xls.sheet_names else pd.DataFrame()
    return sales, users, xls.sheet_names

def prepare_sales(df):
    df = df.copy()
    aliases = {
        "date": ["Date"], "delivery": ["Date de livraison"],
        "order": ["ID"], "status": ["Statut"], "delegate": ["Délégué"],
        "supervisor": ["Superviseur"], "company": ["Société"],
        "customer": ["Nom du client", "Client"], "family": ["Famille d'article"],
        "product": ["Déscription", "Description"], "code": ["Code Article"],
        "qty": ["Quantité"], "price": ["Prix Articles"], "amount": ["Montant"],
        "center": ["Centre de géstion", "Centre de gestion"]
    }
    cols = {k: find_col(df, v) for k, v in aliases.items()}
    for key in ["date", "qty", "price", "amount"]:
        if cols[key] is None:
            raise ValueError(f"Colonne obligatoire absente : {aliases[key][0]}")
    df["_date"] = pd.to_datetime(df[cols["date"]], errors="coerce", dayfirst=True)
    df["_qty"] = pd.to_numeric(df[cols["qty"]], errors="coerce").fillna(0)
    df["_price"] = pd.to_numeric(df[cols["price"]], errors="coerce").fillna(0)
    df["_amount"] = pd.to_numeric(df[cols["amount"]], errors="coerce").fillna(0)
    df["_status"] = df[cols["status"]].astype(str).str.strip().str.lower() if cols["status"] else ""
    df["_valid"] = df["_status"].isin(["valider", "validé", "validee", "validée", "validated"])
    df["_order"] = df[cols["order"]].astype(str) if cols["order"] else df.index.astype(str)
    return df, cols

def user_value(row, aliases):
    col = find_col(pd.DataFrame(columns=row.index), aliases)
    return str(row[col]).strip() if col and pd.notna(row[col]) else ""

def login(users):
    st.title("📊 Sales Intelligence")
    st.caption("Portail de performance commerciale")
    if users.empty:
        st.error("La feuille UTILISATEUR est introuvable ou vide. Vérifie le nom de la feuille et ses données.")
        st.stop()
    username = st.text_input("Email ou nom d'utilisateur")
    password = st.text_input("Mot de passe", type="password")
    if st.button("Se connecter", type="primary", use_container_width=True):
        ucol = find_col(users, ["Email", "Nom_Utilisateur", "Utilisateur", "Login"])
        pcol = find_col(users, ["Mot_de_passe", "Password", "Mot de passe"])
        if not ucol or not pcol:
            st.error("La feuille UTILISATEUR doit contenir Email/Nom_Utilisateur et Mot_de_passe.")
            st.stop()
        matched = users[users[ucol].astype(str).str.strip().str.casefold() == username.strip().casefold()]
        if matched.empty:
            st.error("Identifiants incorrects.")
            st.stop()
        row = matched.iloc[0]
        status_col = find_col(users, ["Statut", "Status"])
        if status_col and norm(row[status_col]) not in ["actif", "active", ""]:
            st.error("Compte inactif.")
            st.stop()
        stored = str(row[pcol]).strip()
        # Supports plain text for migration and SHA-256 hex hashes.
        valid = (password == stored) or (hashlib.sha256(password.encode()).hexdigest() == stored.lower())
        if not valid:
            st.error("Identifiants incorrects.")
            st.stop()
        st.session_state["sales_user"] = {
            "login": username.strip(),
            "name": user_value(row, ["Nom_Complet", "Nom", "Utilisateur"]) or username.strip(),
            "role": user_value(row, ["Role", "Profil", "Fonction"]) or "Utilisateur",
            "supervisor": user_value(row, ["Superviseur", "Nom_Superviseur"]),
            "delegate": user_value(row, ["Délégué", "Delegue", "Nom_Délégué", "Nom_Delegue"]),
            "company": user_value(row, ["Société", "Societe", "Entreprise"]),
        }
        st.rerun()

def main():
    try:
        sales_raw, users, sheet_names = load_workbook()
    except Exception as exc:
        st.error("Connexion SharePoint impossible.")
        st.exception(exc)
        st.info("Vérifie les secrets, le lien SharePoint et les autorisations Microsoft Graph.")
        st.stop()

    if "sales_user" not in st.session_state:
        login(users)
        st.stop()

    user = st.session_state["sales_user"]
    df, c = prepare_sales(sales_raw)

    # Enforce row-level access before any KPI or chart is calculated.
    role = norm(user["role"])
    is_admin = any(x in role for x in ["admin", "direction", "directeur", "dg"])
    if not is_admin:
        if any(x in role for x in ["superviseur", "manager"]):
            if not user["supervisor"]:
                st.error("Aucun superviseur n'est associé à ce compte dans UTILISATEUR.")
                st.stop()
            if c["supervisor"]:
                df = df[df[c["supervisor"]].astype(str).str.casefold() == user["supervisor"].casefold()]
            else:
                st.error("La colonne Superviseur manque dans Feuil1.")
                st.stop()
        else:
            if not user["delegate"]:
                st.error("Aucun délégué n'est associé à ce compte dans UTILISATEUR.")
                st.stop()
            if c["delegate"]:
                df = df[df[c["delegate"]].astype(str).str.casefold() == user["delegate"].casefold()]
            else:
                st.error("La colonne Délégué manque dans Feuil1.")
                st.stop()

    st.sidebar.title("📊 Sales Intelligence")
    st.sidebar.write(f"Connecté : **{user['name']}**")
    st.sidebar.caption(f"Profil : {user['role']}")
    if st.sidebar.button("Déconnexion"):
        del st.session_state["sales_user"]
        st.rerun()
    st.sidebar.divider()
    st.sidebar.caption("Source : SharePoint • Cache 5 minutes")

    st.title("Tableau de bord commercial")
    st.caption("Analyse des ventes validées et suivi des commandes")
    valid_df = df[df["_valid"]].copy()
    if valid_df.empty:
        st.warning("Aucune vente validée dans le périmètre de cet utilisateur.")
        st.dataframe(df, use_container_width=True)
        st.stop()

    # Filters
    dmin = valid_df["_date"].min()
    dmax = valid_df["_date"].max()
    if pd.isna(dmin) or pd.isna(dmax):
        st.error("Les dates de vente ne sont pas exploitables.")
        st.stop()
    f1, f2, f3 = st.columns(3)
    with f1:
        start = st.date_input("Du", value=dmin.date())
    with f2:
        end = st.date_input("Au", value=dmax.date())
    with f3:
        company_col = c["company"]
        companies = sorted(valid_df[company_col].dropna().astype(str).unique()) if company_col else []
        selected_company = st.selectbox("Société", ["Toutes"] + companies)
    if start > end:
        st.error("La date de début doit précéder la date de fin.")
        st.stop()
    data = valid_df[(valid_df["_date"].dt.date >= start) & (valid_df["_date"].dt.date <= end)]
    if selected_company != "Toutes" and company_col:
        data = data[data[company_col].astype(str) == selected_company]

    orders = data["_order"].nunique()
    ca = data["_amount"].sum()
    qty = data["_qty"].sum()
    customers = data[c["customer"]].nunique() if c["customer"] else 0
    avg_order = ca / orders if orders else 0
    m1,m2,m3,m4,m5 = st.columns(5)
    m1.metric("CA validé", f"{ca:,.0f} DA".replace(",", " "))
    m2.metric("Quantité vendue", f"{qty:,.0f}".replace(",", " "))
    m3.metric("Commandes", f"{orders:,}".replace(",", " "))
    m4.metric("Clients actifs", f"{customers:,}".replace(",", " "))
    m5.metric("Panier moyen", f"{avg_order:,.0f} DA".replace(",", " "))

    tab1, tab2, tab3, tab4, tab5 = st.tabs(["Vue générale", "Produits", "Commerciaux", "Clients", "Détail des ventes"])
    with tab1:
        daily = data.groupby(data["_date"].dt.date, as_index=False)["_amount"].sum()
        daily.columns = ["Date", "CA"]
        st.subheader("Évolution du chiffre d'affaires")
        st.plotly_chart(px.line(daily, x="Date", y="CA", markers=True), use_container_width=True)
        a,b = st.columns(2)
        with a:
            if c["family"]:
                fam = data.groupby(c["family"], as_index=False)["_amount"].sum().sort_values("_amount", ascending=False)
                st.subheader("CA par famille")
                st.plotly_chart(px.bar(fam, x="_amount", y=c["family"], orientation="h"), use_container_width=True)
        with b:
            if c["company"]:
                comp = data.groupby(c["company"], as_index=False)["_amount"].sum().sort_values("_amount", ascending=False)
                st.subheader("CA par société")
                st.plotly_chart(px.pie(comp, names=c["company"], values="_amount", hole=.45), use_container_width=True)
    with tab2:
        if c["product"]:
            products = data.groupby(c["product"], as_index=False).agg(CA=("_amount","sum"), Quantité=("_qty","sum")).sort_values("CA", ascending=False)
            st.subheader("Top 10 produits par CA")
            st.plotly_chart(px.bar(products.head(10), x="CA", y=c["product"], orientation="h"), use_container_width=True)
            st.dataframe(products, use_container_width=True, hide_index=True)
    with tab3:
        for label, key in [("Délégué","delegate"),("Superviseur","supervisor")]:
            col = c[key]
            if col:
                perf = data.groupby(col, as_index=False).agg(CA=("_amount","sum"), Quantité=("_qty","sum"), Commandes=("_order","nunique")).sort_values("CA",ascending=False)
                st.subheader(f"Performance par {label.lower()}")
                st.dataframe(perf, use_container_width=True, hide_index=True)
                st.plotly_chart(px.bar(perf, x=col, y="CA"), use_container_width=True)
    with tab4:
        if c["customer"]:
            cust = data.groupby(c["customer"], as_index=False).agg(CA=("_amount","sum"), Quantité=("_qty","sum"), Commandes=("_order","nunique")).sort_values("CA",ascending=False)
            st.subheader("Classement clients")
            st.dataframe(cust, use_container_width=True, hide_index=True)
    with tab5:
        show = data.copy()
        st.dataframe(show, use_container_width=True, hide_index=True)
        st.download_button("Exporter les ventes filtrées (CSV)", show.to_csv(index=False).encode("utf-8-sig"), "ventes_filtrees.csv", "text/csv")

if __name__ == "__main__":
    main()
