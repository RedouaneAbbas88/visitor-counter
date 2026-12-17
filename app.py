"""
Sales Intelligence
Google Sheets read-only source:
  Spreadsheet: Creche_Manager_Structure_Google_Sheets
  Sheets: BDD, UTILISATEUR

The application only reads these two tabs. It does not create, update,
delete, or modify any worksheet in the workbook.
"""

import hashlib
import hmac
import re
import unicodedata
from datetime import date

import gspread
import pandas as pd
import plotly.express as px
import streamlit as st
from google.oauth2.service_account import Credentials


# ============================================================
# CONFIGURATION
# ============================================================

SPREADSHEET_ID = "1f7ye3usNCyOdytI0wsJLXAZXh6k8HlQRJB8agMuuGYI"
SALES_TAB = "BDD"
USERS_TAB = "UTILISATEUR"

GOOGLE_SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets.readonly",
    "https://www.googleapis.com/auth/drive.readonly",
]

VALID_STATUSES = {
    "valider", "valide", "validee", "validated",
    "confirme", "confirmed", "approuve", "approved",
}

st.set_page_config(
    page_title="Sales Intelligence",
    page_icon="📊",
    layout="wide",
    initial_sidebar_state="expanded",
)

st.markdown(
    """
    <style>
      .block-container {padding-top: 1.4rem; padding-bottom: 2rem;}
      [data-testid="stMetric"] {
        background: rgba(128,128,128,.07);
        border: 1px solid rgba(128,128,128,.16);
        padding: 13px 15px;
        border-radius: 12px;
      }
    </style>
    """,
    unsafe_allow_html=True,
)


# ============================================================
# NORMALISATION / COLUMN HELPERS
# ============================================================

def normalize(value) -> str:
    """Normalise casse, accents, espaces et valeurs vides."""
    if value is None:
        return ""
    value = str(value).strip().lower()
    value = unicodedata.normalize("NFKD", value)
    value = "".join(ch for ch in value if not unicodedata.combining(ch))
    value = value.replace("’", "'")
    return re.sub(r"\s+", " ", value)


def find_column(df: pd.DataFrame, aliases):
    """Retourne le nom réel d'une colonne à partir d'une liste d'alias."""
    lookup = {normalize(column): column for column in df.columns}
    for alias in aliases:
        actual = lookup.get(normalize(alias))
        if actual is not None:
            return actual
    return None


def get_series(df: pd.DataFrame, aliases, default="") -> pd.Series:
    column = find_column(df, aliases)
    if column is None:
        return pd.Series(default, index=df.index, dtype="object")
    return df[column].fillna("")


def parse_number(series: pd.Series) -> pd.Series:
    """Convertit les nombres au format 1 234,56 ou 1234.56."""
    values = series.fillna("").astype(str).str.strip()
    values = values.str.replace("\u00a0", "", regex=False)
    values = values.str.replace(" ", "", regex=False)
    values = values.str.replace(r"(?i)(DA|DZD)", "", regex=True)
    values = values.str.replace(",", ".", regex=False)
    return pd.to_numeric(values, errors="coerce").fillna(0)


def parse_date_series(series: pd.Series) -> pd.Series:
    return pd.to_datetime(series, errors="coerce", dayfirst=True)


# ============================================================
# GOOGLE SHEETS ACCESS - READ ONLY
# ============================================================

@st.cache_resource
def get_google_client():
    """Authentifie le compte de service défini dans Streamlit Secrets."""
    if "gcp_service_account" not in st.secrets:
        raise RuntimeError(
            "Configuration Google absente : ajoute [gcp_service_account] "
            "dans .streamlit/secrets.toml ou dans les Streamlit Secrets."
        )

    credentials = Credentials.from_service_account_info(
        dict(st.secrets["gcp_service_account"]),
        scopes=GOOGLE_SCOPES,
    )
    return gspread.authorize(credentials)


@st.cache_resource
def get_workbook():
    return get_google_client().open_by_key(SPREADSHEET_ID)


@st.cache_data(ttl=180, show_spinner=False)
def read_google_sheet(tab_name: str) -> pd.DataFrame:
    """
    Lit une feuille Google Sheets et retourne un DataFrame.
    Cette fonction ne fait aucun append/update/delete.
    """
    if tab_name not in {SALES_TAB, USERS_TAB}:
        raise ValueError("Cette application est autorisée à lire uniquement BDD et UTILISATEUR.")

    worksheet = get_workbook().worksheet(tab_name)
    values = worksheet.get_all_values()

    if not values:
        return pd.DataFrame()

    headers = [str(value).strip() for value in values[0]]
    if not any(headers):
        return pd.DataFrame()

    width = len(headers)
    rows = []
    for row in values[1:]:
        padded = list(row[:width]) + [""] * max(0, width - len(row))
        if any(str(value).strip() for value in padded):
            rows.append(padded)

    # Rend les en-têtes uniques afin d'éviter les collisions pandas.
    unique_headers = []
    seen = {}
    for header in headers:
        name = header or "Colonne"
        seen[name] = seen.get(name, 0) + 1
        unique_headers.append(name if seen[name] == 1 else f"{name}_{seen[name]}")

    return pd.DataFrame(rows, columns=unique_headers)


# ============================================================
# SALES DATA PROCESSING
# ============================================================

SALES_COLUMNS = {
    "date": ["Date", "Date commande", "Date de commande", "Date vente"],
    "delivery_date": ["Date de livraison", "Date livraison"],
    "order_id": ["ID", "ID commande", "N commande", "No commande", "Numero commande"],
    "status": ["Statut", "Status", "Etat"],
    "delegate": ["Delegue", "Commercial", "Nom delegue", "Nom du delegue"],
    "supervisor": ["Superviseur", "Supervisor", "Chef de zone"],
    "company": ["Societe", "Distributeur", "Raison sociale", "Entreprise"],
    "customer": ["Client", "Nom du client", "Point de vente", "POS", "Nom POS"],
    "family": ["Famille d'article", "Famille article", "Famille", "Famille produit"],
    "description": ["Description", "Designation", "Produit", "Libelle article"],
    "item_code": ["Code Article", "Code produit", "Reference", "SKU"],
    "quantity": ["Quantite", "QTY", "Quantity"],
    "unit_price": ["Prix Articles", "Prix article", "Prix unitaire", "PU", "Unit Price"],
    "amount": ["Montant", "Chiffre d'affaires", "CA", "Total", "Total HT", "Montant total"],
    "management_center": ["Centre de gestion", "Wilaya", "Region"],
}


def prepare_sales(raw: pd.DataFrame) -> pd.DataFrame:
    """Uniformise les champs commerciaux et calcule les colonnes numériques."""
    if raw.empty:
        return pd.DataFrame()

    df = raw.copy()
    for field, aliases in SALES_COLUMNS.items():
        df[field] = get_series(df, aliases)

    df["date_parsed"] = parse_date_series(df["date"])
    df["quantity_num"] = parse_number(df["quantity"])
    df["unit_price_num"] = parse_number(df["unit_price"])
    df["amount_num"] = parse_number(df["amount"])

    # Calcul du montant uniquement lorsque le champ montant est vide ou nul.
    missing_amount = df["amount_num"].eq(0)
    df.loc[missing_amount, "amount_num"] = (
        df.loc[missing_amount, "quantity_num"]
        * df.loc[missing_amount, "unit_price_num"]
    )

    df["status_norm"] = df["status"].map(normalize)
    status_column_exists = find_column(raw, SALES_COLUMNS["status"]) is not None

    # Si aucune colonne Statut n'existe, les lignes sont conservées.
    # Si elle existe, seules les valeurs de VALID_STATUSES sont considérées valides.
    df["is_valid"] = (
        df["status_norm"].isin(VALID_STATUSES)
        if status_column_exists
        else True
    )
    return df


# ============================================================
# USER MANAGEMENT / AUTHENTICATION
# ============================================================

USER_ALIASES = {
    "login": ["Nom_Utilisateur", "Utilisateur", "Username", "Login", "Email", "E-mail"],
    "password": ["Mot_de_passe", "Password", "Mot de passe", "Mot_de_passe_hash"],
    "role": ["Role", "Profil", "Fonction", "Type utilisateur"],
    "supervisor": ["Superviseur", "Supervisor", "Nom_Superviseur"],
    "delegate": ["Delegue", "Commercial", "Nom_Complet", "Nom"],
    "company": ["Societe", "Distributeur", "Entreprise"],
    "status": ["Statut", "Status", "Actif"],
}


def load_users() -> pd.DataFrame:
    users = read_google_sheet(USERS_TAB)
    if users.empty:
        return users

    login_col = find_column(users, USER_ALIASES["login"])
    password_col = find_column(users, USER_ALIASES["password"])

    if not login_col or not password_col:
        raise ValueError(
            "La feuille UTILISATEUR doit contenir une colonne identifiant "
            "(Nom_Utilisateur ou Email) et une colonne mot de passe "
            "(Mot_de_passe ou Password)."
        )

    users = users.copy()
    users["_login"] = users[login_col].astype(str).str.strip()
    users["_password"] = users[password_col].astype(str).str.strip()
    users["_role"] = get_series(users, USER_ALIASES["role"], "Délégué").astype(str).str.strip()
    users["_supervisor"] = get_series(users, USER_ALIASES["supervisor"]).astype(str).str.strip()
    users["_delegate"] = get_series(users, USER_ALIASES["delegate"]).astype(str).str.strip()
    users["_company"] = get_series(users, USER_ALIASES["company"]).astype(str).str.strip()
    users["_status"] = get_series(users, USER_ALIASES["status"], "Actif").astype(str).str.strip()
    return users


def is_active_user(status) -> bool:
    return normalize(status) in {"", "actif", "active", "oui", "yes", "1", "true"}


def verify_password(entered_password: str, stored_password: str) -> bool:
    """
    Compatibilité avec les anciens mots de passe en clair et les SHA-256.
    Pour un déploiement réel, privilégier un hash Argon2/bcrypt ou SSO.
    """
    stored = str(stored_password or "").strip()
    if not stored:
        return False

    # SHA-256 legacy (64 caractères hexadécimaux).
    if re.fullmatch(r"[a-fA-F0-9]{64}", stored):
        candidate = hashlib.sha256(entered_password.encode("utf-8")).hexdigest()
        return hmac.compare_digest(candidate.lower(), stored.lower())

    # Compatibilité avec la feuille actuelle si les mots de passe y sont en clair.
    return hmac.compare_digest(entered_password, stored)


def classify_role(role: str) -> str:
    role_name = normalize(role)
    if any(word in role_name for word in ("direction", "admin", "directeur", "dg")):
        return "direction"
    if any(word in role_name for word in ("superviseur", "supervisor", "chef de zone")):
        return "supervisor"
    return "delegate"


def authenticate_user(username: str, password: str):
    """Retourne un profil utilisateur si l'identification est valide."""
    users = load_users()
    if users.empty:
        return None, "La feuille UTILISATEUR est vide."

    matched = users[
        users["_login"].str.casefold() == username.strip().casefold()
    ]
    matched = matched[matched["_status"].map(is_active_user)]

    if matched.empty:
        return None, "Identifiant incorrect ou compte inactif."

    # Si des doublons existent, le premier compte actif correspondant est utilisé.
    row = matched.iloc[0]
    if not verify_password(password, row["_password"]):
        return None, "Identifiant ou mot de passe incorrect."

    role = row["_role"] or "Délégué"
    user = {
        "login": row["_login"],
        "role": role,
        "role_type": classify_role(role),
        "supervisor": row["_supervisor"],
        "delegate": row["_delegate"],
        "company": row["_company"],
    }
    return user, None


def login_screen():
    st.title("Sales Intelligence")
    st.caption("Reporting commercial • Accès personnalisé selon votre profil")

    with st.form("sales_login"):
        username = st.text_input("Identifiant / Email")
        password = st.text_input("Mot de passe", type="password")
        submitted = st.form_submit_button(
            "Se connecter", type="primary", use_container_width=True
        )

    if not submitted:
        return

    if not username.strip() or not password:
        st.warning("Veuillez saisir votre identifiant et votre mot de passe.")
        return

    try:
        user, error = authenticate_user(username, password)
        if error:
            st.error(error)
            return
        st.session_state["sales_user"] = user
        st.rerun()
    except Exception as exc:
        st.error("Authentification impossible depuis Google Sheets.")
        st.caption(str(exc))


# ============================================================
# ROW-LEVEL ACCESS CONTROL
# ============================================================

def apply_user_permissions(sales: pd.DataFrame, user: dict) -> pd.DataFrame:
    """
    Filtre les données avant tout calcul KPI ou affichage.
    Direction : toutes les données autorisées.
    Superviseur : uniquement ses délégués.
    Délégué : uniquement ses propres ventes.
    """
    if sales.empty:
        return sales.copy()

    scoped = sales.copy()
    role_type = user.get("role_type")

    if role_type == "direction":
        pass

    elif role_type == "supervisor":
        supervisor = str(user.get("supervisor", "")).strip()
        if not supervisor:
            return scoped.iloc[0:0].copy()

        scoped = scoped[
            scoped["supervisor"].astype(str).str.strip().str.casefold()
            == supervisor.casefold()
        ]

    else:
        delegate = str(user.get("delegate", "")).strip() or str(user.get("login", "")).strip()
        if not delegate:
            return scoped.iloc[0:0].copy()

        scoped = scoped[
            scoped["delegate"].astype(str).str.strip().str.casefold()
            == delegate.casefold()
        ]

    company = str(user.get("company", "")).strip()
    if company:
        scoped = scoped[
            scoped["company"].astype(str).str.strip().str.casefold()
            == company.casefold()
        ]

    return scoped.copy()


# ============================================================
# FILTERS / KPIs / REPORTING
# ============================================================

def format_da(value) -> str:
    return f"{value:,.0f} DA".replace(",", " ")


def apply_dashboard_filters(data: pd.DataFrame) -> pd.DataFrame:
    filtered = data[data["is_valid"]].copy()
    if filtered.empty:
        return filtered

    st.sidebar.subheader("Filtres du reporting")

    dates = filtered["date_parsed"].dropna()
    if not dates.empty:
        min_date = dates.min().date()
        max_date = dates.max().date()
        selected_range = st.sidebar.date_input(
            "Période",
            value=(min_date, max_date),
            min_value=min_date,
            max_value=max_date,
        )
        if isinstance(selected_range, (tuple, list)) and len(selected_range) == 2:
            start_date, end_date = selected_range
            filtered = filtered[
                filtered["date_parsed"].dt.date.between(start_date, end_date)
            ]

    def multiselect_filter(column, label):
        nonlocal filtered
        options = sorted(
            value for value in filtered[column].dropna().astype(str).unique()
            if value.strip()
        )
        if options:
            chosen = st.sidebar.multiselect(label, options, default=options)
            filtered = filtered[filtered[column].astype(str).isin(chosen)]

    if st.session_state["sales_user"]["role_type"] == "direction":
        multiselect_filter("company", "Distributeur / Société")
        multiselect_filter("supervisor", "Superviseur")

    multiselect_filter("family", "Famille de produits")
    return filtered


def render_dashboard(data: pd.DataFrame):
    user = st.session_state["sales_user"]
    st.title("📊 Sales Intelligence")
    st.caption(f"Connecté : {user['login']}  |  Profil : {user['role']}")

    filtered = apply_dashboard_filters(data)
    if filtered.empty:
        st.info("Aucune vente validée ne correspond aux filtres sélectionnés.")
        return

    revenue = filtered["amount_num"].sum()
    quantity = filtered["quantity_num"].sum()
    order_count = filtered["order_id"].replace("", pd.NA).nunique()
    customer_count = filtered["customer"].replace("", pd.NA).nunique()
    average_order = revenue / order_count if order_count else 0

    k1, k2, k3, k4, k5 = st.columns(5)
    k1.metric("Chiffre d'affaires", format_da(revenue))
    k2.metric("Quantité vendue", f"{quantity:,.0f}".replace(",", " "))
    k3.metric("Commandes", f"{order_count:,}".replace(",", " "))
    k4.metric("Points de vente", f"{customer_count:,}".replace(",", " "))
    k5.metric("Panier moyen", format_da(average_order))

    tab_overview, tab_products, tab_team, tab_customers, tab_detail = st.tabs(
        ["Vue générale", "Produits", "Équipe commerciale", "Clients / POS", "Détail des ventes"]
    )

    with tab_overview:
        col1, col2 = st.columns(2)

        with col1:
            st.subheader("Évolution du chiffre d'affaires")
            temporal = filtered.dropna(subset=["date_parsed"]).copy()
            if not temporal.empty:
                temporal["Mois"] = temporal["date_parsed"].dt.to_period("M").astype(str)
                monthly = temporal.groupby("Mois", as_index=False)["amount_num"].sum()
                fig = px.line(
                    monthly, x="Mois", y="amount_num", markers=True,
                    labels={"Mois": "Mois", "amount_num": "CA (DA)"},
                )
                st.plotly_chart(fig, use_container_width=True)
            else:
                st.info("Les dates de vente ne sont pas reconnues.")

        with col2:
            st.subheader("Répartition par famille")
            family = (
                filtered[filtered["family"].astype(str).str.strip() != ""]
                .groupby("family", as_index=False)["amount_num"].sum()
                .sort_values("amount_num", ascending=False)
            )
            if not family.empty:
                fig = px.pie(family, names="family", values="amount_num", hole=0.45)
                st.plotly_chart(fig, use_container_width=True)
            else:
                st.info("Aucune famille renseignée.")

        st.subheader("Top distributeurs / sociétés")
        companies = (
            filtered[filtered["company"].astype(str).str.strip() != ""]
            .groupby("company", as_index=False)["amount_num"].sum()
            .sort_values("amount_num", ascending=False).head(10)
        )
        if not companies.empty:
            fig = px.bar(
                companies, x="company", y="amount_num",
                labels={"company": "Société", "amount_num": "CA (DA)"},
            )
            st.plotly_chart(fig, use_container_width=True)

    with tab_products:
        products = (
            filtered.groupby(["item_code", "description", "family"], dropna=False)
            .agg(Quantite=("quantity_num", "sum"), CA=("amount_num", "sum"))
            .reset_index().sort_values("CA", ascending=False)
        )
        st.subheader("Performance par produit")
        st.dataframe(products, use_container_width=True, hide_index=True)
        if not products.empty:
            chart_data = products.head(15).copy()
            chart_data["Produit"] = chart_data["description"].replace("", "Sans désignation")
            fig = px.bar(chart_data, x="Produit", y="CA", labels={"CA": "CA (DA)"})
            st.plotly_chart(fig, use_container_width=True)

    with tab_team:
        team = (
            filtered.groupby(["supervisor", "delegate"], dropna=False)
            .agg(
                Quantite=("quantity_num", "sum"),
                CA=("amount_num", "sum"),
                Commandes=("order_id", "nunique"),
            )
            .reset_index().sort_values("CA", ascending=False)
        )
        st.subheader("Performance de l'équipe commerciale")
        st.dataframe(team, use_container_width=True, hide_index=True)
        if not team.empty:
            fig = px.bar(
                team, x="delegate", y="CA", color="supervisor",
                labels={"delegate": "Délégué", "CA": "CA (DA)", "supervisor": "Superviseur"},
            )
            st.plotly_chart(fig, use_container_width=True)

    with tab_customers:
        customers = (
            filtered.groupby(["customer", "company"], dropna=False)
            .agg(
                Quantite=("quantity_num", "sum"),
                CA=("amount_num", "sum"),
                Commandes=("order_id", "nunique"),
            )
            .reset_index().sort_values("CA", ascending=False)
        )
        st.subheader("Performance des clients / points de vente")
        st.dataframe(customers, use_container_width=True, hide_index=True)

    with tab_detail:
        st.subheader("Détail des ventes")
        columns = [
            ("date", "Date"), ("order_id", "ID commande"), ("status", "Statut"),
            ("company", "Société"), ("supervisor", "Superviseur"),
            ("delegate", "Délégué"), ("customer", "Client / POS"),
            ("family", "Famille"), ("item_code", "Code article"),
            ("description", "Description"), ("quantity_num", "Quantité"),
            ("unit_price_num", "Prix unitaire"), ("amount_num", "Montant"),
        ]
        selected = {key: label for key, label in columns if key in filtered.columns}
        detail = filtered[list(selected)].rename(columns=selected)
        st.dataframe(detail, use_container_width=True, hide_index=True)
        st.download_button(
            "Télécharger les données filtrées (CSV)",
            data=detail.to_csv(index=False).encode("utf-8-sig"),
            file_name="sales_intelligence_export.csv",
            mime="text/csv",
        )


# ============================================================
# MAIN
# ============================================================

def main():
    if "sales_user" not in st.session_state:
        login_screen()
        st.stop()

    user = st.session_state["sales_user"]

    with st.sidebar:
        st.title("Sales Intelligence")
        st.caption(f"{user['login']} • {user['role']}")

        if st.button("Actualiser les données", use_container_width=True):
            read_google_sheet.clear()
            load_users.clear()
            st.rerun()

        if st.button("Se déconnecter", use_container_width=True):
            st.session_state.pop("sales_user", None)
            st.rerun()

    try:
        with st.spinner("Lecture de Google Sheets..."):
            raw_sales = read_google_sheet(SALES_TAB)
            if raw_sales.empty:
                st.warning("La feuille BDD est vide ou ne contient pas d'en-têtes.")
                return

            sales = prepare_sales(raw_sales)
            permitted_sales = apply_user_permissions(sales, user)

        if permitted_sales.empty:
            st.title("📊 Sales Intelligence")
            st.warning(
                "Aucune vente n'est associée à votre profil. "
                "Vérifiez que les noms du délégué et du superviseur dans "
                "UTILISATEUR correspondent exactement aux valeurs de BDD."
            )
            return

        render_dashboard(permitted_sales)

    except gspread.WorksheetNotFound as exc:
        st.error(
            "Feuille Google Sheets introuvable. Vérifiez que les onglets "
            "BDD et UTILISATEUR existent exactement avec ces noms."
        )
        st.caption(str(exc))
    except gspread.exceptions.SpreadsheetNotFound:
        st.error(
            "Le classeur Google Sheets est introuvable ou le compte de service "
            "n'a pas accès au fichier."
        )
    except Exception as exc:
        st.error("Une erreur est survenue dans Sales Intelligence.")
        st.exception(exc)


if __name__ == "__main__":
    main()
