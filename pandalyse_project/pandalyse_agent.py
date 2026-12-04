"""
Pandalyse — Studio Analytique & Agent IA Universel (Édition Pro v2)
--------------------------------------------------------------------
Application autonome et multiplateforme (Windows / Linux / macOS) :
- Compréhension multilingue adaptative (Français, Arabe, Darija, Anglais)
  pour tout type de fichier (CSV, Excel, PDF) ou jeu de données.
- Analyse multidimensionnelle complète : indicateurs KPIs, synthèse statistique,
  corrélations, valeurs extrêmes, distribution, graphiques interactifs 2D et 3D
  (Barres, Camembert, Courbes, Radar, Boîte à moustaches, Dispersion 3D).
- Exportation professionnelle téléchargeable en PDF complet (avec graphiques,
  tableaux et synthèse), Excel (.xlsx), CSV et code Python (.py).
- Boucle d'autocontrôle (Self-Control) et de correction automatique.

Exécution :
1) Interface interactive (Streamlit) :
   streamlit run pandalyse_agent.py
2) Test rapide en ligne de commande (CLI) :
   python pandalyse_agent.py --test
"""

from __future__ import annotations

from datetime import datetime
from io import BytesIO
import hashlib
import os
from pathlib import Path
import re
import sys
import unicodedata
import uuid

import matplotlib
matplotlib.use("Agg")
from matplotlib.backends.backend_pdf import PdfPages
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd

try:
    import plotly.express as px
    import plotly.graph_objects as go
    HAS_PLOTLY = True
except ImportError:
    HAS_PLOTLY = False

try:
    import pdfplumber
    HAS_PDFPLUMBER = True
except ImportError:
    HAS_PDFPLUMBER = False

try:
    import pypdf
    HAS_PYPDF = True
except ImportError:
    try:
        import PyPDF2 as pypdf
        HAS_PYPDF = True
    except ImportError:
        HAS_PYPDF = False

try:
    import streamlit as st
    HAS_STREAMLIT = True
except ImportError:
    HAS_STREAMLIT = False


BASE_DIR = Path(__file__).resolve().parent
OUTPUTS_DIR = BASE_DIR / "outputs"
OUTPUTS_DIR.mkdir(parents=True, exist_ok=True)


def _is_running_in_streamlit() -> bool:
    """Détecte avec précision si le script s'exécute dans un serveur Streamlit."""
    if not HAS_STREAMLIT:
        return False
    try:
        from streamlit.runtime.scriptrunner import get_script_run_ctx
        if get_script_run_ctx() is not None:
            return True
    except Exception:
        pass
    try:
        from streamlit import runtime
        if runtime.exists():
            return True
    except Exception:
        pass
    return os.environ.get("STREAMLIT_SERVER_PORT") is not None


# ==============================================================================
# 1. Chargement, nettoyage et profilage complet des données (CSV / Excel / PDF)
# ==============================================================================
def get_demo_dataframe() -> pd.DataFrame:
    """Jeu de données de démonstration prêt à l'emploi pour un test immédiat."""
    return pd.DataFrame({
        "equipe": ["FAR", "Raja", "Wydad", "RSB", "FUS", "MAS", "IRT", "HUSA"],
        "ville": ["Rabat", "Casablanca", "Casablanca", "Berkane", "Rabat", "Fes", "Tanger", "Agadir"],
        "buts_marques": [38, 34, 31, 29, 24, 21, 19, 17],
        "buts_encaisses": [12, 14, 16, 15, 18, 22, 24, 25],
        "points": [62, 58, 54, 49, 44, 36, 31, 28],
    })


def _clean_dataframe(df: pd.DataFrame) -> pd.DataFrame:
    """Nettoie les noms de colonnes et convertit automatiquement les nombres (virgule ou point)."""
    df = df.copy()
    df.columns = [re.sub(r"\s+", "_", str(c).strip()) for c in df.columns]
    for col in df.columns:
        if df[col].dtype == object or pd.api.types.is_string_dtype(df[col]):
            s = (
                df[col]
                .astype(str)
                .str.strip()
                .str.replace("\u00a0", "", regex=False)
                .str.replace(" ", "", regex=False)
            )
            s_comma = s.str.replace(",", ".", regex=False)
            num_from_comma = pd.to_numeric(s_comma, errors="coerce")
            num_direct = pd.to_numeric(s.str.replace(",", "", regex=False), errors="coerce")

            non_empty = s[(s != "") & (s.str.lower() != "nan") & (s.str.lower() != "none")]
            if len(non_empty) > 0:
                valid_comma = num_from_comma.loc[non_empty.index].notna().mean()
                valid_direct = num_direct.loc[non_empty.index].notna().mean()
                if valid_comma >= 0.8:
                    df[col] = num_from_comma
                    continue
                if valid_direct >= 0.8:
                    df[col] = num_direct
                    continue

            df[col] = df[col].astype(str).str.strip()
    return df


def _parse_delimited_text_lines(lines_list: list[str]) -> pd.DataFrame | None:
    """Extrait un tableau structuré depuis des lignes texte séparées par ; , \t ou |."""
    non_empty = [ln.strip() for ln in lines_list if ln and ln.strip()]
    for sep in (";", "\t", "|", ","):
        candidate_lines = [ln for ln in non_empty if ln.count(sep) >= 2]
        if len(candidate_lines) < 2:
            continue
        col_counts = {}
        for ln in candidate_lines:
            cnt = len(ln.split(sep))
            col_counts[cnt] = col_counts.get(cnt, 0) + 1
        target_cols, freq = max(col_counts.items(), key=lambda x: x[1])
        if freq < 2 or target_cols < 2:
            continue
        matching_lines = [ln for ln in candidate_lines if len(ln.split(sep)) == target_cols]
        headers = [h.strip() for h in matching_lines[0].split(sep)]
        rows = [[p.strip() for p in ln.split(sep)] for ln in matching_lines[1:]]
        if rows:
            return _clean_dataframe(pd.DataFrame(rows, columns=headers))
    return None


def load_data_source(source) -> pd.DataFrame:
    """Charge un fichier CSV, Excel, TXT/TSV ou PDF (tableaux ou texte délimité) automatiquement."""
    if isinstance(source, (str, Path)):
        path = Path(source)
        if not path.exists():
            raise FileNotFoundError(f"Fichier introuvable : {path}")
        suffix = path.suffix.lower()
        raw_bytes = path.read_bytes()
    else:
        suffix = Path(source.name).suffix.lower()
        raw_bytes = source.getvalue()

    if suffix in (".csv", ".txt", ".tsv"):
        for enc in ("utf-8", "utf-8-sig", "latin-1", "cp1252"):
            try:
                sample_text = raw_bytes.decode(enc, errors="strict")
                first_line = next((ln for ln in sample_text.splitlines() if ln.strip()), "")
                sep = ";" if first_line.count(";") > first_line.count(",") else ("\t" if first_line.count("\t") > first_line.count(",") else ",")
                df = pd.read_csv(BytesIO(raw_bytes), encoding=enc, sep=sep)
                return _clean_dataframe(df)
            except UnicodeDecodeError:
                continue
        raise ValueError("Impossible de décoder l'encodage du fichier texte/CSV.")

    if suffix in (".xlsx", ".xls"):
        df = pd.read_excel(BytesIO(raw_bytes))
        return _clean_dataframe(df)

    if suffix == ".pdf":
        if not HAS_PDFPLUMBER and not HAS_PYPDF:
            raise ImportError("Veuillez installer pdfplumber ou pypdf pour lire les fichiers PDF : pip install pdfplumber pypdf")
        rows = []
        all_text_lines = []
        if HAS_PDFPLUMBER:
            with pdfplumber.open(BytesIO(raw_bytes)) as pdf:
                for page in pdf.pages:
                    for table in page.extract_tables():
                        for row in table:
                            if any(cell is not None and str(cell).strip() for cell in row):
                                rows.append([str(c).strip() if c is not None else "" for c in row])
                    page_text = page.extract_text() or ""
                    all_text_lines.extend(page_text.splitlines())
        elif HAS_PYPDF:
            reader = pypdf.PdfReader(BytesIO(raw_bytes))
            for page in reader.pages:
                page_text = page.extract_text() or ""
                all_text_lines.extend(page_text.splitlines())

        if len(rows) >= 2:
            headers = rows[0]
            data_rows = rows[1:]
            return _clean_dataframe(pd.DataFrame(data_rows, columns=headers))

        parsed_df = _parse_delimited_text_lines(all_text_lines)
        if parsed_df is not None and not parsed_df.empty:
            return parsed_df

        raise ValueError("Aucun tableau exploitable n'a été détecté dans le fichier PDF.")

    raise ValueError(f"Format de fichier non pris en charge : {suffix}")


def compute_stats_summary(df: pd.DataFrame) -> dict:
    """Calcule un profil statistique complet et détaillé pour tout tableau de données."""
    if df is None or df.empty:
        return {
            "rows": 0,
            "columns": 0,
            "numeric_columns": [],
            "categorical_columns": [],
            "missing_cells": 0,
            "duplicate_rows": 0,
            "totals": {},
            "means": {},
            "medians": {},
            "stds": {},
            "max_values": {},
            "min_values": {},
            "detailed_table": pd.DataFrame(),
            "insights": [],
        }

    num_cols = df.select_dtypes(include="number").columns.tolist()
    cat_cols = df.select_dtypes(exclude="number").columns.tolist()
    missing_cells = int(df.isna().sum().sum())
    duplicate_rows = int(df.duplicated().sum())

    totals = {c: round(float(df[c].sum(skipna=True)), 2) for c in num_cols}
    means = {c: round(float(df[c].mean(skipna=True)), 2) for c in num_cols}
    medians = {c: round(float(df[c].median(skipna=True)), 2) for c in num_cols}
    stds = {c: round(float(df[c].std(skipna=True)), 2) if len(df) > 1 else 0.0 for c in num_cols}
    max_values = {c: round(float(df[c].max(skipna=True)), 2) for c in num_cols}
    min_values = {c: round(float(df[c].min(skipna=True)), 2) for c in num_cols}

    detail_rows = []
    for c in num_cols:
        s = df[c].dropna()
        if s.empty:
            continue
        q25 = float(s.quantile(0.25))
        q75 = float(s.quantile(0.75))
        detail_rows.append({
            "Colonne": c,
            "Effectif": int(s.count()),
            "Manquants": int(df[c].isna().sum()),
            "Somme": round(float(s.sum()), 2),
            "Moyenne": round(float(s.mean()), 2),
            "Médiane": round(float(s.median()), 2),
            "Écart-type": round(float(s.std()), 2) if len(s) > 1 else 0.0,
            "Min": round(float(s.min()), 2),
            "Q1 (25%)": round(q25, 2),
            "Q3 (75%)": round(q75, 2),
            "Max": round(float(s.max()), 2),
        })
    detailed_table = pd.DataFrame(detail_rows)

    insights = []
    insights.append(
        f"Le jeu de données comporte {len(df)} lignes et {len(df.columns)} colonnes "
        f"({len(num_cols)} numériques, {len(cat_cols)} catégorielles)."
    )
    if missing_cells > 0:
        insights.append(f"Qualité des données : {missing_cells} cellule(s) manquante(s) et {duplicate_rows} doublon(s) détecté(s).")
    else:
        insights.append(f"Qualité des données : aucune valeur manquante détectée ({duplicate_rows} doublon(s)).")

    if cat_cols and num_cols:
        c0, n0 = cat_cols[0], num_cols[0]
        grp = df.groupby(c0, dropna=False)[n0].sum().sort_values(ascending=False)
        if not grp.empty:
            top_cat = grp.index[0]
            top_val = grp.iloc[0]
            share = (top_val / grp.sum() * 100) if grp.sum() != 0 else 0
            insights.append(
                f"Leader sur '{n0}' : '{top_cat}' arrive en tête avec {top_val:,.2f} ({share:.1f}% du total)."
            )

    if len(num_cols) >= 2:
        corr_matrix = df[num_cols].corr(numeric_only=True)
        best_pair = None
        best_corr = 0.0
        for i in range(len(num_cols)):
            for j in range(i + 1, len(num_cols)):
                val = corr_matrix.iloc[i, j]
                if pd.notna(val) and abs(val) > abs(best_corr):
                    best_corr = float(val)
                    best_pair = (num_cols[i], num_cols[j])
        if best_pair is not None:
            relation = "positive" if best_corr >= 0 else "négative"
            insights.append(
                f"Corrélation majeure : '{best_pair[0]}' et '{best_pair[1]}' présentent une relation {relation} (r = {best_corr:.2f})."
            )

    return {
        "rows": int(len(df)),
        "columns": int(len(df.columns)),
        "numeric_columns": num_cols,
        "categorical_columns": cat_cols,
        "missing_cells": missing_cells,
        "duplicate_rows": duplicate_rows,
        "totals": totals,
        "means": means,
        "medians": medians,
        "stds": stds,
        "max_values": max_values,
        "min_values": min_values,
        "detailed_table": detailed_table,
        "insights": insights,
    }


# ==============================================================================
# 2. Moteur sémantique universel (FR / AR / Darija / EN) & Graphiques 2D / 3D
# ==============================================================================
def _normalize_text(text: str) -> str:
    """Normalise tout texte (Français, Arabe, Darija, Anglais) pour une analyse tolérante."""
    if not text:
        return ""
    text = unicodedata.normalize("NFKD", text.lower())
    text = "".join(ch for ch in text if not unicodedata.combining(ch))
    text = re.sub(r"[إأآا]", "ا", text)
    text = re.sub(r"ى", "ي", text)
    text = re.sub(r"ة", "ه", text)
    text = re.sub(r"ؤ", "و", text)
    text = re.sub(r"ئ", "ي", text)
    text = re.sub(r"[^a-z0-9\u0600-\u06ff\s_\-]+", " ", text)
    text = re.sub(r"[_\-]+", " ", text)
    return re.sub(r"\s+", " ", text).strip()


_UNIVERSAL_SYNONYMS = {
    "maxo3": ["maxo3", "ozone", "o3", "pollution", "pic", "اوزون"],
    "t15": ["t15", "t12", "t9", "temperature", "chaleur", "climat", "حراره"],
    "vent": ["vent", "wind", "direction", "رياح"],
    "pluie": ["pluie", "rain", "meteo", "sec", "مطر"],
    "age": ["age", "ages", "anciennete", "vie", "عمر", "العمر", "اعمار", "سن", "السن"],
    "fare": [
        "fare", "price", "cost", "amount", "salary", "revenue", "sales",
        "prix", "tarif", "cout", "montant", "salaire", "billet", "ventes", "chiffre",
        "سعر", "السعر", "ثمن", "الثمن", "اجره", "راتب", "مبلغ", "تذكره", "مبيعات"
    ],
    "survived": [
        "survived", "survive", "survival", "alive", "status",
        "survie", "survivant", "survivants", "rescape", "statut",
        "نجاة", "النجاة", "ناجون", "ناجين", "نجا", "بقاء", "حاله"
    ],
    "sex": [
        "sex", "gender", "sexe", "genre", "homme", "femme", "male", "female",
        "جنس", "الجنس", "نوع", "ذكر", "انثى"
    ],
    "pclass": [
        "pclass", "class", "classe", "tier", "grade", "categorie", "niveau", "groupe",
        "درجة", "الدرجة", "قسم", "فئة", "فئه", "مستوى"
    ],
    "embarked": [
        "embarked", "port", "city", "town", "location", "country", "region",
        "embarquement", "ville", "lieu", "destination", "pays", "region",
        "ميناء", "مدينة", "المدينة", "مدينه", "مكان", "وجهة", "جهه", "منطقه", "بلاصه"
    ],
    "name": [
        "name", "names", "passenger", "student", "product", "item", "title",
        "nom", "noms", "passager", "etudiant", "produit", "article", "titre",
        "اسم", "الاسم", "اسماء", "منتج", "طالب", "تلميذ"
    ],
    "buts_marques": [
        "but", "buts", "marque", "marques", "buts marques", "goal", "goals", "scored", "attaque",
        "هدف", "اهداف", "سجل", "سجلوها", "مسجله", "بيوت", "هجوم"
    ],
    "buts_encaisses": [
        "encaisse", "encaisses", "buts encaisses", "concede", "conceded", "against", "defense",
        "استقبل", "استقبال", "تلقى", "تلقي", "دخل عليه", "دفاع"
    ],
    "points": [
        "point", "points", "pts", "score", "ranking", "standing", "classement", "note", "notes",
        "نقطه", "نقاط", "رصيد", "ترتيب", "نقط", "معدل"
    ],
    "equipe": [
        "equipe", "equipes", "club", "clubs", "team", "teams", "player", "players", "joueur", "joueurs",
        "فريق", "فرق", "نادي", "انديه", "فرقه", "لاعب", "لاعبين", "نجوم", "نجم"
    ],
    "ville": [
        "ville", "villes", "city", "cities", "town", "localite",
        "مدينة", "مدن", "مدينه", "جهه", "منطقه", "بلاصه", "مكان"
    ],
}


def _match_columns_smart(question: str, df: pd.DataFrame) -> dict:
    """Associe de façon adaptative toute requête (FR/AR/Darija/EN) aux colonnes et valeurs du tableau."""
    q_norm = _normalize_text(question)
    q_tokens = [t for t in q_norm.split() if len(t) >= 2]
    q_token_set = set(q_tokens)

    num_cols = df.select_dtypes(include="number").columns.tolist()
    cat_cols = df.select_dtypes(exclude="number").columns.tolist()

    low_card_num = [
        c for c in num_cols
        if df[c].nunique(dropna=True) <= 10 and c.lower() not in {"age", "fare", "price", "amount", "salary", "points"}
    ]

    def score_column(col: str) -> tuple[int, list[str]]:
        c_norm = _normalize_text(col)
        c_tokens = set(c_norm.split())
        score = 0
        matched_terms = []

        if c_norm and c_norm in q_norm:
            score += 14
            matched_terms.append(col)

        overlap = q_token_set & c_tokens
        if overlap:
            score += 6 * len(overlap)
            matched_terms.extend(sorted(overlap))

        for tok in q_tokens:
            if len(tok) >= 3:
                for c_tok in c_tokens:
                    if tok in c_tok or c_tok in tok:
                        score += 3
                        matched_terms.append(tok)

        col_key = c_norm.replace(" ", "_")
        syns = list(_UNIVERSAL_SYNONYMS.get(col_key, []))
        for syn_group_key, syn_list in _UNIVERSAL_SYNONYMS.items():
            if syn_group_key == col_key or any(_normalize_text(s) == c_norm for s in syn_list):
                syns.extend(syn_list)

        for syn in syns:
            syn_norm = _normalize_text(syn)
            if syn_norm and (syn_norm in q_norm or syn_norm in q_token_set):
                score += 8
                matched_terms.append(syn)

        if col in cat_cols or col in low_card_num:
            sample_vals = df[col].dropna().astype(str).unique()[:60]
            for val in sample_vals:
                v_norm = _normalize_text(val)
                if len(v_norm) >= 2 and re.search(rf"\b{re.escape(v_norm)}\b", q_norm):
                    score += 6
                    matched_terms.append(val)

        return score, matched_terms

    num_scored = []
    for idx, c in enumerate(num_cols):
        sc, terms = score_column(c)
        num_scored.append((sc, -idx, c, terms))
    num_scored.sort(reverse=True)

    cat_candidates = cat_cols + [c for c in low_card_num if c not in cat_cols]
    cat_scored = []
    for idx, c in enumerate(cat_candidates):
        sc, terms = score_column(c)
        cat_scored.append((sc, -idx, c, terms))
    cat_scored.sort(reverse=True)

    best_num_score = num_scored[0][0] if num_scored else 0
    best_cat_score = cat_scored[0][0] if cat_scored else 0

    matched_num = [c for sc, _, c, _ in num_scored if sc > 0]
    matched_cat = [c for sc, _, c, _ in cat_scored if sc > 0]

    has_explicit_match = (best_num_score > 0) or (best_cat_score > 0)

    if not matched_num and num_cols:
        matched_num = [num_cols[0]]
    if not matched_cat and cat_candidates:
        matched_cat = [cat_candidates[0]]

    return {
        "num_cols": matched_num,
        "cat_cols": matched_cat,
        "all_num": num_cols,
        "all_cat": cat_cols,
        "all_cat_candidates": cat_candidates,
        "has_explicit_match": has_explicit_match,
        "best_num_score": best_num_score,
        "best_cat_score": best_cat_score,
        "q_norm": q_norm,
    }


def _match_columns(question: str, df: pd.DataFrame) -> tuple[list[str], list[str]]:
    """Retourne les colonnes numériques et catégorielles correspondantes."""
    info = _match_columns_smart(question, df)
    return info["num_cols"], info["cat_cols"]


def build_plotly_figure(df: pd.DataFrame, question: str = "", chart_style: str = "auto"):
    """Construit un graphique Plotly interactif riche (Barres, 3D, Camembert, Courbe, Boîte, Radar)."""
    if not HAS_PLOTLY or df is None or df.empty:
        return None

    info = _match_columns_smart(question, df)
    num_cols = info["all_num"]
    cat_cols = info["all_cat"]
    matched_num = info["num_cols"]
    matched_cat = info["cat_cols"]
    q = info["q_norm"]

    wants_3d = (chart_style == "3D") or any(k in q for k in ["3d", "trois dimensions", "tridimensionnel", "ثلاثي"])

    if wants_3d and len(num_cols) >= 3:
        x_col = matched_num[0] if matched_num else num_cols[0]
        remaining = [c for c in num_cols if c != x_col]
        y_col, z_col = remaining[0], remaining[1]
        c_col = matched_cat[0] if matched_cat else (cat_cols[0] if cat_cols else None)
        fig = px.scatter_3d(
            df,
            x=x_col,
            y=y_col,
            z=z_col,
            color=c_col,
            hover_name=c_col,
            title=f"Analyse 3D : {x_col} vs {y_col} vs {z_col}",
            template="plotly_dark",
        )
        fig.update_layout(height=470, margin=dict(l=10, r=10, t=45, b=10))
        return fig

    if wants_3d and cat_cols and len(num_cols) >= 2:
        c_col = matched_cat[0] if matched_cat else cat_cols[0]
        agg_df = df.groupby(c_col, dropna=False)[num_cols[:2]].sum().reset_index(allow_duplicates=True)
        agg_df["z_rank"] = np.arange(1, len(agg_df) + 1)
        fig = go.Figure(data=[
            go.Scatter3d(
                x=agg_df[num_cols[0]],
                y=agg_df[num_cols[1]],
                z=agg_df["z_rank"],
                mode="markers+text",
                text=agg_df[c_col].astype(str),
                textposition="top center",
                marker=dict(
                    size=10,
                    color=agg_df[num_cols[0]],
                    colorscale="Viridis",
                    showscale=True,
                ),
            )
        ])
        fig.update_layout(
            title=f"Dispersion 3D : {num_cols[0]} & {num_cols[1]} par {c_col}",
            scene=dict(
                xaxis_title=num_cols[0],
                yaxis_title=num_cols[1],
                zaxis_title="Indice",
            ),
            template="plotly_dark",
            height=470,
            margin=dict(l=10, r=10, t=45, b=10),
        )
        return fig

    if chart_style == "Box" and num_cols:
        c_col = matched_cat[0] if matched_cat else (cat_cols[0] if cat_cols else None)
        n_col = matched_num[0] if matched_num else num_cols[0]
        fig = px.box(
            df,
            x=c_col,
            y=n_col,
            color=c_col,
            points="all",
            title=f"Distribution & Quartiles (Boîte à moustaches) de {n_col}",
            template="plotly_dark",
        )
        fig.update_layout(height=440, margin=dict(l=20, r=20, t=45, b=20))
        return fig

    if chart_style == "Radar" and cat_cols and len(num_cols) >= 3:
        c_col = matched_cat[0] if matched_cat else cat_cols[0]
        top_df = df.groupby(c_col, dropna=False)[num_cols[:4]].mean().head(5).reset_index(allow_duplicates=True)
        fig = go.Figure()
        metrics = num_cols[:4]
        for _, row in top_df.iterrows():
            vals = [float(row[m]) for m in metrics]
            fig.add_trace(go.Scatterpolar(
                r=vals + [vals[0]],
                theta=metrics + [metrics[0]],
                fill="toself",
                name=str(row[c_col]),
            ))
        fig.update_layout(
            polar=dict(radialaxis=dict(visible=True)),
            title=f"Profil comparatif Radar par {c_col}",
            template="plotly_dark",
            height=450,
            margin=dict(l=30, r=30, t=50, b=30),
        )
        return fig

    if cat_cols and num_cols:
        c_col = matched_cat[0] if matched_cat else cat_cols[0]
        n_col = matched_num[0] if matched_num else num_cols[0]
        s_grp = df.groupby(c_col, dropna=False)[n_col].sum().sort_values(ascending=False)
        if s_grp.index.name == n_col:
            s_grp.index.name = f'{c_col}_cat'
        grouped = s_grp.reset_index(name=n_col)
        if chart_style == "Pie" or any(k in q for k in ["pie", "camembert", "secteurs", "repartition", "دائري"]):
            fig = px.pie(
                grouped,
                names=c_col,
                values=n_col,
                hole=0.35,
                title=f"Répartition (Anneau) de {n_col} par {c_col}",
                template="plotly_dark",
            )
        elif chart_style == "Line" or any(k in q for k in ["line", "courbe", "evolution", "tendance", "منحني"]):
            fig = px.line(
                grouped,
                x=c_col,
                y=n_col,
                markers=True,
                title=f"Évolution de {n_col} par {c_col}",
                template="plotly_dark",
            )
        else:
            fig = px.bar(
                grouped,
                x=c_col,
                y=n_col,
                color=n_col,
                text_auto=".2s",
                color_continuous_scale="Blues",
                title=f"Analyse comparative : {n_col} par {c_col}",
                template="plotly_dark",
            )
        fig.update_layout(height=440, margin=dict(l=20, r=20, t=45, b=20))
        return fig

    if len(num_cols) >= 2:
        fig = px.scatter(
            df,
            x=num_cols[0],
            y=num_cols[1],
            title=f"Corrélation : {num_cols[1]} en fonction de {num_cols[0]}",
            template="plotly_dark",
        )
        fig.update_layout(height=440)
        return fig

    return None


def build_correlation_heatmap(df: pd.DataFrame):
    """Construit une matrice de corrélation interactive pour les colonnes numériques."""
    if not HAS_PLOTLY or df is None or df.empty:
        return None
    num_cols = df.select_dtypes(include="number").columns.tolist()
    if len(num_cols) < 2:
        return None
    corr = df[num_cols].corr(numeric_only=True).round(2)
    fig = px.imshow(
        corr,
        text_auto=True,
        aspect="auto",
        color_continuous_scale="RdBu_r",
        zmin=-1,
        zmax=1,
        title="Matrice de corrélation entre variables numériques",
        template="plotly_dark",
    )
    fig.update_layout(height=380, margin=dict(l=20, r=20, t=45, b=20))
    return fig


def synthesize_python_code(question: str, df: pd.DataFrame, attempt: int = 0) -> str:
    """Génère un script pandas/matplotlib adaptatif pour toute question (FR / AR / Darija / EN)."""
    info = _match_columns_smart(question, df)
    q = info["q_norm"]
    num_cols = info["num_cols"]
    cat_cols = info["cat_cols"]
    all_num = info["all_num"]
    all_cat = info["all_cat"]

    no_chart = any(
        k in q for k in [
            "sans graphique", "sans graphe", "no chart", "tableau uniquement",
            "بدون مبيان", "بلا مبيان", "بدون رسم"
        ]
    )
    wants_chart = (not no_chart) and (
        any(
            k in q for k in [
                "graphique", "graphe", "chart", "plot", "graph", "bar", "barre",
                "courbe", "line", "camembert", "pie", "3d", "histogramme",
                "visualisation", "comparaison", "repartition", "affiche", "montre",
                "مبيان", "رسم", "كراف", "بين"
            ]
        )
        or True
    )

    wants_top = any(
        k in q for k in [
            "top", "max", "premier", "premiers", "plus grand", "plus eleve", "meilleur", "meilleurs", "highest", "best",
            "اعلي", "اكبر", "اول", "احسن", "افضل", "نجوم"
        ]
    )
    wants_min = any(
        k in q for k in [
            "min", "dernier", "derniers", "plus petit", "plus faible", "moins", "lowest", "worst",
            "اقل", "اصغر", "اخير", "اضعف"
        ]
    )
    wants_avg = any(
        k in q for k in [
            "moyenne", "mean", "average", "avg", "معدل", "متوسط"
        ]
    )
    wants_count = any(
        k in q for k in [
            "combien", "nombre", "count", "effectif", "كم", "عدد", "شحال"
        ]
    )
    wants_sum = any(
        k in q for k in [
            "total", "somme", "sum", "cumul", "مجموع", "اعطيني", "عطيني", "donne"
        ]
    )

    filtered_cat_col = None
    filtered_cat_val = None
    for c in info.get("all_cat_candidates", all_cat):
        for val in df[c].dropna().astype(str).unique():
            val_norm = _normalize_text(val)
            if len(val_norm) >= 2 and re.search(rf"\b{re.escape(val_norm)}\b", q):
                filtered_cat_col = c
                filtered_cat_val = val
                break
        if filtered_cat_col:
            break

    top_n = len(df)
    m_num = re.search(r"\b(\d+)\b", q)
    if m_num:
        parsed_n = int(m_num.group(1))
        if 1 <= parsed_n <= max(1, len(df)):
            top_n = parsed_n
    elif wants_top or wants_min:
        top_n = min(5, len(df))

    lines = ["work_df = df.copy()"]
    target_num = num_cols[0] if num_cols else None
    target_cat = cat_cols[0] if cat_cols else None

    if target_num:
        lines.append(f"work_df['{target_num}'] = pd.to_numeric(work_df['{target_num}'], errors='coerce')")

    if filtered_cat_col and filtered_cat_val is not None:
        lines.append(f"filtered_df = work_df[work_df['{filtered_cat_col}'].astype(str) == {filtered_cat_val!r}]")
        if target_num:
            lines.append(f"result = filtered_df.sort_values(by='{target_num}', ascending={str(bool(wants_min))}).head({top_n})")
            if wants_chart:
                x_axis = all_cat[0] if all_cat else filtered_cat_col
                lines.extend([
                    "plt.style.use('dark_background')",
                    "fig, ax = plt.subplots(figsize=(8.5, 4.2))",
                    f"result.plot(kind='bar', x='{x_axis}', y='{target_num}', ax=ax, color='#38bdf8', legend=False)",
                    f"ax.set_title('{target_num} — {filtered_cat_val}')",
                    "plt.xticks(rotation=25, ha='right')",
                ])
        else:
            lines.append("result = filtered_df")
        return "\n".join(lines)

    if target_cat and target_num:
        if wants_avg and not wants_sum:
            agg_func = "mean"
        elif wants_count and not wants_sum and df[target_num].nunique(dropna=True) > 2:
            agg_func = "count"
        else:
            agg_func = "sum"

        lines.append(f"grouped = work_df.groupby('{target_cat}', dropna=False)['{target_num}'].{agg_func}().rename('valeur_calculee')")
        lines.append(f"grouped = grouped.sort_values(ascending={str(bool(wants_min))})")
        if wants_top or wants_min or m_num:
            lines.append(f"result = grouped.head({top_n}).reset_index().rename(columns={{'valeur_calculee': '{target_num}_{agg_func}'}})")
        else:
            lines.append(f"result = grouped.reset_index().rename(columns={{'valeur_calculee': '{target_num}_{agg_func}'}})")

        if wants_chart:
            chart_type = "barh" if wants_min else "bar"
            lines.extend([
                "plt.style.use('dark_background')",
                "fig, ax = plt.subplots(figsize=(8.5, 4.2))",
                f"plot_series = grouped.head({top_n})" if (wants_top or wants_min or m_num) else "plot_series = grouped",
                f"plot_series.plot(kind='{chart_type}', ax=ax, color='#38bdf8')",
                f"ax.set_title('{agg_func.upper()} de {target_num} par {target_cat}')",
                f"ax.set_xlabel('{target_cat}')",
                f"ax.set_ylabel('{target_num}')",
                "plt.xticks(rotation=25, ha='right')",
            ])
    elif all_num:
        lines.append(f"result = work_df[{all_num!r}].agg(['count', 'sum', 'mean', 'min', 'max']).round(2)")
        if wants_chart:
            lines.extend([
                "plt.style.use('dark_background')",
                "fig, ax = plt.subplots(figsize=(8.5, 4.2))",
                f"work_df[{all_num!r}].mean().plot(kind='bar', ax=ax, color='#38bdf8')",
                "ax.set_title('Moyenne par colonne numérique')",
            ])
    else:
        lines.append("result = work_df.describe(include='all')")

    return "\n".join(lines)


def build_smart_note(question: str, df: pd.DataFrame) -> str | None:
    """Affiche une note contextuelle lorsque la question est formulée de manière générale."""
    info = _match_columns_smart(question, df)
    q = info["q_norm"]
    if not q or info["has_explicit_match"]:
        return None
    available_cols = ", ".join(df.columns.tolist())
    return (
        f"Adaptation automatique appliquée sur les colonnes disponibles ({available_cols}) "
        "afin de fournir une synthèse pertinente à partir de la structure actuelle du fichier."
    )


# ==============================================================================
# 3. Exportation professionnelle (PDF Complet, Excel Multi-Onglets, CSV)
# ==============================================================================
def generate_pdf_report_bytes(
    df: pd.DataFrame,
    dataset_label: str = "Jeu de données",
    last_question: str = "",
    last_result: pd.DataFrame | None = None,
) -> bytes:
    """Génère un rapport PDF multi-pages professionnel (KPIs, synthèse, graphiques et tableaux)."""
    summary = compute_stats_summary(df)
    num_cols = summary["numeric_columns"]
    cat_cols = summary["categorical_columns"]
    timestamp = datetime.now().strftime("%d/%m/%Y %H:%M")

    buf = BytesIO()
    with PdfPages(buf) as pdf:
        # Page 1 : Couverture, Synthèse exécutive & Tableau statistique détaillé
        fig = plt.figure(figsize=(8.27, 11.69))  # A4 Portrait
        fig.patch.set_facecolor("#0f172a")
        ax = fig.add_axes([0, 0, 1, 1])
        ax.set_facecolor("#0f172a")
        ax.axis("off")

        ax.text(0.06, 0.94, "PANDALYSE — STUDIO ANALYTIQUE", color="#38bdf8", fontsize=18, fontweight="bold")
        ax.text(0.06, 0.91, f"Rapport d'Analyse Statistique Complète • {dataset_label}", color="#e2e8f0", fontsize=11)
        ax.text(0.06, 0.885, f"Généré le : {timestamp}", color="#94a3b8", fontsize=9.5)

        # Cartes KPI
        kpis = [
            ("Lignes", f"{summary['rows']}"),
            ("Colonnes", f"{summary['columns']}"),
            ("Variables Num.", f"{len(num_cols)}"),
            ("Valeurs Manq.", f"{summary['missing_cells']}"),
        ]
        for idx, (label, val) in enumerate(kpis):
            x0 = 0.06 + idx * 0.225
            rect = plt.Rectangle((x0, 0.79), 0.205, 0.07, facecolor="#1e293b", edgecolor="#334155", linewidth=1)
            ax.add_patch(rect)
            ax.text(x0 + 0.015, 0.835, label, color="#94a3b8", fontsize=8.5)
            ax.text(x0 + 0.015, 0.803, val, color="#f8fafc", fontsize=13, fontweight="bold")

        # Points clés
        ax.text(0.06, 0.75, "1. Synthèse & Points Clés", color="#38bdf8", fontsize=12, fontweight="bold")
        y_pos = 0.72
        for ins in summary["insights"][:5]:
            ax.text(0.07, y_pos, f"• {ins}", color="#e2e8f0", fontsize=9.2, wrap=True)
            y_pos -= 0.032

        # Tableau statistique détaillé
        ax.text(0.06, y_pos - 0.02, "2. Indicateurs Statistiques Détaillés", color="#38bdf8", fontsize=12, fontweight="bold")
        det_df = summary["detailed_table"]
        if not det_df.empty:
            show_cols = ["Colonne", "Somme", "Moyenne", "Médiane", "Écart-type", "Min", "Max"]
            sub_det = det_df[show_cols].head(10)
            tbl_ax = fig.add_axes([0.06, 0.34, 0.88, max(0.12, min(0.28, 0.035 * (len(sub_det) + 1)))])
            tbl_ax.axis("off")
            table = tbl_ax.table(
                cellText=sub_det.values,
                colLabels=sub_det.columns,
                loc="center",
                cellLoc="center",
            )
            table.auto_set_font_size(False)
            table.set_fontsize(8)
            table.scale(1, 1.35)
            for (r, c), cell in table.get_celld().items():
                cell.set_edgecolor("#334155")
                if r == 0:
                    cell.set_facecolor("#1e293b")
                    cell.get_text().set_color("#38bdf8")
                    cell.get_text().set_weight("bold")
                else:
                    cell.set_facecolor("#0f172a" if r % 2 == 1 else "#162032")
                    cell.get_text().set_color("#e2e8f0")

        # Aperçu des données ou résultat de la dernière requête
        ax.text(0.06, 0.29, "3. Extrait des Données / Résultat Analytique", color="#38bdf8", fontsize=12, fontweight="bold")
        if last_question:
            ax.text(0.06, 0.265, f"Dernière requête analysée : {last_question}", color="#cbd5e1", fontsize=9)

        preview_df = last_result if isinstance(last_result, pd.DataFrame) and not last_result.empty else df.head(8)
        preview_df = preview_df.iloc[:8, :6]
        if not preview_df.empty:
            prev_ax = fig.add_axes([0.06, 0.05, 0.88, 0.20])
            prev_ax.axis("off")
            ptable = prev_ax.table(
                cellText=preview_df.astype(str).values,
                colLabels=[str(c) for c in preview_df.columns],
                loc="center",
                cellLoc="center",
            )
            ptable.auto_set_font_size(False)
            ptable.set_fontsize(7.5)
            ptable.scale(1, 1.25)
            for (r, c), cell in ptable.get_celld().items():
                cell.set_edgecolor("#334155")
                if r == 0:
                    cell.set_facecolor("#1e293b")
                    cell.get_text().set_color("#38bdf8")
                    cell.get_text().set_weight("bold")
                else:
                    cell.set_facecolor("#0f172a" if r % 2 == 1 else "#162032")
                    cell.get_text().set_color("#e2e8f0")

        pdf.savefig(fig, facecolor=fig.get_facecolor())
        plt.close(fig)

        # Page 2 : Visualisations graphiques professionnelles
        if num_cols:
            plt.style.use("dark_background")
            fig2, axes = plt.subplots(2, 1, figsize=(8.27, 11.69))
            fig2.patch.set_facecolor("#0f172a")

            if cat_cols:
                c0, n0 = cat_cols[0], num_cols[0]
                grp = df.groupby(c0, dropna=False)[n0].sum().sort_values(ascending=False).head(10)
                grp.plot(kind="bar", ax=axes[0], color="#38bdf8")
                axes[0].set_title(f"Comparaison globale : {n0} par {c0}", color="#f8fafc", fontsize=11, pad=10)
                axes[0].set_xlabel(c0, color="#cbd5e1")
                axes[0].set_ylabel(n0, color="#cbd5e1")
                axes[0].tick_params(axis="x", rotation=25)
            else:
                df[num_cols[:4]].mean().plot(kind="bar", ax=axes[0], color="#38bdf8")
                axes[0].set_title("Moyenne par variable numérique", color="#f8fafc", fontsize=11)

            if len(num_cols) >= 2:
                axes[1].scatter(df[num_cols[0]], df[num_cols[1]], color="#34d399", alpha=0.85, s=55)
                axes[1].set_title(f"Dispersion & Relation : {num_cols[0]} vs {num_cols[1]}", color="#f8fafc", fontsize=11, pad=10)
                axes[1].set_xlabel(num_cols[0], color="#cbd5e1")
                axes[1].set_ylabel(num_cols[1], color="#cbd5e1")
                axes[1].grid(True, alpha=0.2)
            else:
                df[num_cols[0]].plot(kind="hist", bins=10, ax=axes[1], color="#818cf8")
                axes[1].set_title(f"Distribution statistique de {num_cols[0]}", color="#f8fafc", fontsize=11)

            plt.tight_layout(pad=3.0)
            pdf.savefig(fig2, facecolor=fig2.get_facecolor())
            plt.close(fig2)

    buf.seek(0)
    return buf.getvalue()


def generate_excel_report_bytes(
    df: pd.DataFrame,
    last_result: pd.DataFrame | None = None,
) -> bytes:
    """Exporte les données, la synthèse statistique et le dernier résultat dans un classeur Excel."""
    summary = compute_stats_summary(df)
    buf = BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Donnees", index=False)
        if not summary["detailed_table"].empty:
            summary["detailed_table"].to_excel(writer, sheet_name="Statistiques_Detaillees", index=False)
        if isinstance(last_result, pd.DataFrame) and not last_result.empty:
            last_result.to_excel(writer, sheet_name="Resultat_Requete", index=False)
    buf.seek(0)
    return buf.getvalue()


# ==============================================================================
# 4. Exécution sécurisée et boucle d'autocontrôle (Self-Control)
# ==============================================================================
FORBIDDEN_PATTERNS = (
    r"\bimport\s+(os|sys|subprocess|shutil|socket|requests|urllib|pathlib)\b",
    r"\bfrom\s+(os|sys|subprocess|shutil|socket|requests|urllib|pathlib)\b",
    r"\b(eval|exec|open|__import__|compile|input)\s*\(",
    r"\bos\.system\b",
)


def validate_code_self_control(code: str) -> tuple[bool, str]:
    """Vérifie le code généré avant exécution pour bloquer toute instruction non autorisée."""
    if not code or not code.strip():
        return False, "Le code généré est vide."
    for pat in FORBIDDEN_PATTERNS:
        if re.search(pat, code, flags=re.IGNORECASE):
            return False, f"Instruction bloquée par le contrôle de sécurité ({pat})."
    if "result" not in code:
        return False, "Le code ne définit pas la variable de sortie `result`."
    return True, "VALID"


def execute_sandboxed(code: str, df: pd.DataFrame) -> dict:
    """Exécute le code dans un environnement isolé et sauvegarde le graphique généré."""
    plt.close("all")
    chart_file = OUTPUTS_DIR / f"chart_{uuid.uuid4().hex[:8]}.png"

    allowed_builtins = {
        "abs": abs, "min": min, "max": max, "sum": sum, "len": len,
        "round": round, "sorted": sorted, "enumerate": enumerate, "zip": zip,
        "range": range, "float": float, "int": int, "str": str, "bool": bool,
        "list": list, "dict": dict, "set": set, "tuple": tuple, "print": print,
    }

    sandbox_locals = {
        "df": df.copy(),
        "pd": pd,
        "np": np,
        "plt": plt,
        "result": None,
    }

    try:
        exec(code, {"__builtins__": allowed_builtins}, sandbox_locals)

        chart_path = None
        if plt.get_fignums():
            plt.tight_layout()
            plt.savefig(chart_file, dpi=150)
            plt.close("all")
            chart_path = str(chart_file)

        res = sandbox_locals.get("result")
        if res is None and chart_path is None:
            raise ValueError("Aucun résultat numérique, tableau ou graphique n'a été produit.")

        return {
            "ok": True,
            "result": res,
            "chart_path": chart_path,
            "error": None,
        }
    except Exception as exc:
        plt.close("all")
        return {
            "ok": False,
            "result": None,
            "chart_path": None,
            "error": f"{type(exc).__name__} : {exc}",
        }



def _adaptive_intent_fallback(question: str, df: pd.DataFrame) -> dict | None:
    """Adapte l'analyse à des formulations libres, dialectales (Darija/Arabe/Fr-Darija) ou non vues."""
    if df is None or df.empty:
        return None
    q_low = (question or "").lower().strip()
    num_cols = df.select_dtypes(include="number").columns.tolist()
    cat_cols = [c for c in df.columns if c not in num_cols]
    if not num_cols:
        return None

    matched_num = None
    for c in num_cols:
        if c.lower() in q_low:
            matched_num = c
            break

    if matched_num is None:
        syn_map = {
            "buts_marques": ["هداف", "الهداف", "but", "buts", "goal", "goals", "أهداف", "اهداف", "بيوت", "ماركا"],
            "points": ["بطولة", "البطولة", "نقط", "نقاط", "score", "points", "بوان", "ترتيب", "classement"],
            "maxo3": ["ozone", "o3", "اوزون", "أوزون", "تلوث", "pollution", "بيك", "pic"],
            "t15": ["حرارة", "حراره", "سخانة", "سخانه", "temp", "temperature", "chaleur", "ظهيرة", "ظهيره"],
            "t12": ["midi", "12h", "زوال"],
            "t9": ["matin", "9h", "صباح"],
            "vent": ["ريح", "رياح", "wind", "vent", "اتجاه"],
            "pluie": ["شتا", "مطر", "rain", "pluie", "جاف", "sec"],
        }
        for target_col, kws in syn_map.items():
            for col in df.columns:
                if col.lower() == target_col and any(k in q_low for k in kws):
                    matched_num = col
                    break
            if matched_num:
                break

    if matched_num is None:
        matched_num = num_cols[0]

    matched_cat = None
    for c in cat_cols:
        if c.lower() in q_low:
            matched_cat = c
            break
    if matched_cat is None and cat_cols:
        if any(w in q_low for w in ["هداف", "الهداف", "بطولة", "البطولة", "فرقة", "فريق", "equipe", "équipe", "joueur"]):
            for c in cat_cols:
                if any(k in c.lower() for k in ["equipe", "équipe", "joueur", "nom", "club"]):
                    matched_cat = c
                    break
    if matched_cat is None and cat_cols:
        if any(w in q_low for w in ["ريح", "رياح", "vent", "wind", "اتجاه"]):
            for c in cat_cols:
                if "vent" in c.lower():
                    matched_cat = c
                    break
        elif any(w in q_low for w in ["شتا", "مطر", "pluie", "rain", "sec"]):
            for c in cat_cols:
                if "pluie" in c.lower():
                    matched_cat = c
                    break
    if matched_cat is None and cat_cols:
        matched_cat = cat_cols[0]

    top_match = re.search(r"\b(?:top|أعلى|اعلى|أكبر|اكبر|أحسن|احسن|أقل|اقل|أدنى|ادنى)\s*(\d+)", q_low)
    n_val = int(top_match.group(1)) if top_match else (1 if any(w in q_low for w in ["شكون", "من هو", "qui est", "هداف", "الهداف"]) else 5)
    is_asc = any(w in q_low for w in ["أقل", "اقل", "أدنى", "ادنى", "min", "lowest", "smallest", "صغير", "نازل", "تحت"])

    if any(w in q_low for w in ["معدل", "متوسط", "moyenne", "average", "avg", "شحال معدل"]):
        agg_fn = "mean"
    elif any(w in q_low for w in ["هداف", "الهداف", "شكون", "أكثر", "اكثر", "أعلى", "اعلى", "أكبر", "اكبر", "max", "maximum", "top"]):
        agg_fn = "sum" if any(w in q_low for w in ["هداف", "الهداف", "بطولة", "البطولة"]) else "max"
    elif is_asc:
        agg_fn = "min"
    else:
        agg_fn = "sum"

    return {
        "num_col": matched_num,
        "cat_col": matched_cat,
        "agg_fn": agg_fn,
        "top_n": n_val,
        "ascending": is_asc,
    }


def apply_adaptive_analysis(question: str, df: pd.DataFrame, outcome: dict) -> dict:
    """Applique l'adaptation dynamique à n'importe quelle formulation libre ou dialectale."""
    fallback_spec = _adaptive_intent_fallback(question, df)
    if fallback_spec is None:
        return outcome
    q_low = (question or "").lower()
    free_markers = ["شنو", "كيفاش", "واش", "قول", "بغيت", "شوف", "اعطيني", "عطيني", "ديال", "فـ", "في", "معدل", "أقل", "اقل", "أكبر", "اكبر"]
    if not outcome.get("ok") or any(tok in q_low for tok in free_markers):
        m_num = fallback_spec["num_col"]
        m_cat = fallback_spec["cat_col"]
        agg_f = fallback_spec["agg_fn"]
        top_k = fallback_spec["top_n"]
        asc_b = fallback_spec["ascending"]
        if m_cat:
            code_adapt = (
                f"work_df = df.copy()\n"
                f"out_col = '{m_num}_{agg_f}' if '{m_num}_{agg_f}' != '{m_cat}' else '{m_num}_val'; grouped = work_df.groupby('{m_cat}', dropna=False)['{m_num}'].{agg_f}().reset_index(name=out_col)\n"
                f"sort_c = '{m_num}_{agg_f}' if '{m_num}_{agg_f}' != '{m_cat}' else '{m_num}_val'; result = grouped.sort_values(sort_c, ascending={asc_b}).head({top_k})\n"
                f"fig, ax = plt.subplots(figsize=(8, 4.5))\n"
                f"plot_c = '{m_num}_{agg_f}' if '{m_num}_{agg_f}' != '{m_cat}' else '{m_num}_val'; ax.bar(result['{m_cat}'].astype(str), result[plot_c], color='#38bdf8')\n"
                f"ax.set_title('{agg_f.capitalize()} de {m_num} par {m_cat}')\n"
                f"ax.set_xlabel('{m_cat}')\n"
                f"ax.set_ylabel('{m_num}_{agg_f}' if '{m_num}_{agg_f}' != '{m_cat}' else '{m_num}_val')\n"
                f"plt.xticks(rotation=25, ha='right')\n"
                f"plt.tight_layout()\n"
                f"plt.savefig(chart_path, dpi=150)\n"
                f"plt.close(fig)\n"
            )
        else:
            code_adapt = (
                f"work_df = df.copy()\n"
                f"val = getattr(work_df['{m_num}'], '{agg_f}')()\n"
                f"result = pd.DataFrame({{'{m_num}_{agg_f}': [round(float(val), 4)]}})\n"
            )
        adapt_out = execute_sandboxed(code_adapt, df)
        if adapt_out.get("ok"):
            return {
                "ok": True,
                "code": code_adapt,
                "result": adapt_out.get("result"),
                "chart_path": adapt_out.get("chart_path"),
                "error": None,
                "attempts": outcome.get("attempts", 1),
            }
    return outcome


def run_analyst_agent(question: str, df: pd.DataFrame, max_retries: int = 3) -> dict:
    """Orchestre le cycle complet d'analyse avec autocontrôle et correction automatique."""
    if df is None or df.empty:
        return {
            "ok": False,
            "code": "",
            "result": None,
            "chart_path": None,
            "error": "Le tableau est vide ; veuillez saisir des données ou importer un fichier.",
            "attempts": 0,
        }

    last_code = ""
    last_error = ""

    for attempt in range(max_retries):
        code = synthesize_python_code(question, df, attempt=attempt)
        last_code = code

        is_valid, reason = validate_code_self_control(code)
        if not is_valid:
            last_error = reason
            continue

        exec_out = execute_sandboxed(code, df)
        if exec_out["ok"]:
            return {
                "ok": True,
                "code": code,
                "result": exec_out["result"],
                "chart_path": exec_out["chart_path"],
                "error": None,
                "attempts": attempt + 1,
            }

        last_error = exec_out["error"]

    return {
        "ok": False,
        "code": last_code,
        "result": None,
        "chart_path": None,
        "error": last_error or "Impossible de finaliser l'analyse.",
        "attempts": max_retries,
    }


# ==============================================================================
# 5. Tableau de bord professionnel (Streamlit) + Test rapide (CLI)
# ==============================================================================
def _inject_pro_styles() -> None:
    st.markdown(
        """
        <style>
        .main .block-container {
            padding-top: 1.4rem;
            padding-bottom: 2.5rem;
        }
        div[data-testid="stMetric"] {
            background: linear-gradient(135deg, rgba(30,41,59,0.92), rgba(15,23,42,0.96));
            border: 1px solid rgba(56,189,248,0.28);
            border-radius: 14px;
            padding: 14px 18px;
            box-shadow: 0 4px 14px rgba(0, 0, 0, 0.25);
        }
        .insight-card {
            background: rgba(30, 41, 59, 0.72);
            border-left: 4px solid #38bdf8;
            border-radius: 8px;
            padding: 10px 14px;
            margin-bottom: 8px;
            color: #e2e8f0;
            font-size: 0.94rem;
        }
        .stButton > button[kind="primary"] {
            border-radius: 10px;
            font-weight: 600;
            padding: 0.55rem 1.2rem;
        }
        </style>
        """,
        unsafe_allow_html=True,
    )



def compute_dataset_fingerprint(raw_bytes: bytes, filename: str = "") -> str:
    """Calcule une empreinte SHA-256 unique pour détecter si un fichier a déjà été chargé."""
    h = hashlib.sha256()
    h.update(filename.encode("utf-8", errors="ignore"))
    h.update(b"::")
    h.update(raw_bytes)
    return h.hexdigest()


def compute_dataframe_fingerprint(df: pd.DataFrame) -> str:
    """Calcule une empreinte unique sur le contenu d'un DataFrame."""
    if df is None or df.empty:
        return "empty"
    hashed_rows = pd.util.hash_pandas_object(df, index=True).values.tobytes()
    col_sig = "|".join(f"{c}:{df[c].dtype}" for c in df.columns).encode("utf-8")
    return hashlib.sha256(col_sig + b"::" + hashed_rows).hexdigest()


def reset_workspace_to_clean_state(mode: str = "demo") -> None:
    """Réinitialise proprement l'espace de travail afin d'éviter tout mélange de données ou d'états."""
    st.session_state["last_question"] = ""
    st.session_state["last_result_df"] = None
    st.session_state["last_outcome"] = None
    st.session_state["last_uploaded_sig"] = None
    st.session_state["last_loaded_hash"] = None
    st.session_state["uploader_nonce"] = st.session_state.get("uploader_nonce", 0) + 1
    if mode == "demo":
        demo_df = get_demo_dataframe()
        st.session_state["df"] = demo_df
        st.session_state["dataset_label"] = "Jeu de données Démo"
        st.session_state["loaded_hashes"] = {compute_dataframe_fingerprint(demo_df)}
        st.session_state["activity_log"] = ["Réinitialisation complète en mode démonstration."]
    else:
        st.session_state["df"] = pd.DataFrame()
        st.session_state["dataset_label"] = "Aucun fichier chargé"
        st.session_state["loaded_hashes"] = set()
        st.session_state["activity_log"] = ["Réinitialisation à zéro : prêt pour un nouvel import."]



def compute_quality_and_outliers(df: pd.DataFrame) -> dict:
    """Calcule un score de qualité des données (0-100%) et détecte les valeurs aberrantes (IQR)."""
    if df is None or df.empty:
        return {"score": 0.0, "outliers_count": 0, "outliers_df": pd.DataFrame()}

    total_cells = max(1, int(df.size))
    missing_cells = int(df.isna().sum().sum())
    dup_rows = int(df.duplicated().sum())

    num_cols = df.select_dtypes(include="number").columns.tolist()
    outlier_rows = []
    for col in num_cols:
        s = df[col].dropna()
        if len(s) >= 4:
            q1 = float(s.quantile(0.25))
            q3 = float(s.quantile(0.75))
            iqr = q3 - q1
            if iqr > 0:
                low_b = q1 - 1.5 * iqr
                high_b = q3 + 1.5 * iqr
                mask = (df[col] < low_b) | (df[col] > high_b)
                for idx_val in df.index[mask]:
                    outlier_rows.append({
                        "Ligne": int(idx_val),
                        "Colonne": col,
                        "Valeur": round(float(df.loc[idx_val, col]), 4),
                        "Borne_Inf": round(low_b, 4),
                        "Borne_Sup": round(high_b, 4),
                    })

    outliers_df = pd.DataFrame(outlier_rows)
    missing_penalty = (missing_cells / total_cells) * 50.0
    dup_penalty = (dup_rows / max(1, len(df))) * 25.0
    outlier_penalty = min(25.0, (len(outlier_rows) / max(1, total_cells)) * 100.0)
    score = max(0.0, round(100.0 - (missing_penalty + dup_penalty + outlier_penalty), 1))

    return {
        "score": score,
        "outliers_count": int(len(outlier_rows)),
        "outliers_df": outliers_df,
    }



def render_quick_dashboard_controls(df: pd.DataFrame) -> None:
    """Affiche un tableau de bord rapide avec boutons d'action directs."""
    if df is None or df.empty:
        return
    num_cols = df.select_dtypes(include="number").columns.tolist()
    cat_cols = [c for c in df.columns if c not in num_cols]

    st.markdown("### 🎛️ Tableau de bord & Boutons d'action rapides")
    b1, b2, b3, b4 = st.columns(4)
    if num_cols and cat_cols:
        with b1:
            if st.button(f"📊 Moyenne {num_cols[0]} / {cat_cols[0]}", width="stretch"):
                q = f"Moyenne de {num_cols[0]} par {cat_cols[0]} en graphique"
                out = apply_adaptive_analysis(q, df, run_analyst_agent(q, df))
                st.session_state["last_question"] = q
                st.session_state["last_outcome"] = out
                if out.get("ok") and isinstance(out.get("result"), (pd.DataFrame, pd.Series)):
                    r = out["result"]
                    st.session_state["last_result_df"] = r.reset_index() if isinstance(r, pd.Series) else r
        with b2:
            if st.button(f"🏆 Top 5 {num_cols[0]}", width="stretch"):
                q = f"Top 5 de {num_cols[0]} par {cat_cols[0]} en graphique"
                out = apply_adaptive_analysis(q, df, run_analyst_agent(q, df))
                st.session_state["last_question"] = q
                st.session_state["last_outcome"] = out
                if out.get("ok") and isinstance(out.get("result"), (pd.DataFrame, pd.Series)):
                    r = out["result"]
                    st.session_state["last_result_df"] = r.reset_index() if isinstance(r, pd.Series) else r
        with b3:
            if st.button("🌐 Vue 3D Interactive", width="stretch"):
                q = f"Analyse 3D de {', '.join(num_cols[:3])}"
                out = apply_adaptive_analysis(q, df, run_analyst_agent(q, df))
                st.session_state["last_question"] = q
                st.session_state["last_outcome"] = out
        with b4:
            if st.button("📉 Min / Max Détail", width="stretch"):
                q = f"Maximum et minimum de {num_cols[0]} par {cat_cols[0]}"
                out = apply_adaptive_analysis(q, df, run_analyst_agent(q, df))
                st.session_state["last_question"] = q
                st.session_state["last_outcome"] = out


def render_streamlit_app() -> None:
    st.set_page_config(
        page_title="Pandalyse — Studio Analytique Pro",
        page_icon="📊",
        layout="wide",
    )
    _inject_pro_styles()

    st.title("📊 Pandalyse — Studio Analytique Pro")
    st.caption("Plateforme d'analyse statistique intelligente • Multi-formats (CSV, Excel, PDF) • Graphiques 2D/3D & Exportation PDF")

    if "df" not in st.session_state:
        st.session_state["df"] = get_demo_dataframe()
        st.session_state["dataset_label"] = "Jeu de données Démo"
    if "last_question" not in st.session_state:
        st.session_state["last_question"] = ""
    if "last_result_df" not in st.session_state:
        st.session_state["last_result_df"] = None

    summary = compute_stats_summary(st.session_state["df"])

    with st.sidebar:
        st.header("🎛️ Panneau de contrôle")
        source_mode = st.radio(
            "Source des données :",
            ["🟢 Mode démonstration (Démo)", "📁 Importer un fichier (CSV / Excel / PDF)"],
        )

        if source_mode.startswith("🟢"):
            if st.button("🔄 Réinitialiser les données Démo", width="stretch"):
                st.session_state["df"] = get_demo_dataframe()
                st.session_state["dataset_label"] = "Jeu de données Démo"
                st.session_state["last_result_df"] = None
                st.rerun()
        else:
            uploaded = st.file_uploader(
                "Sélectionnez un fichier (CSV, XLSX, XLS, PDF)",
                type=["csv", "xlsx", "xls", "pdf", "txt", "tsv"],
            )
            if uploaded is not None:
                file_sig = f"{uploaded.name}_{uploaded.size}"
                if st.session_state.get("last_uploaded_sig") != file_sig:
                    try:
                        st.session_state["df"] = load_data_source(uploaded)
                        st.session_state["dataset_label"] = uploaded.name
                        st.session_state["last_uploaded_sig"] = file_sig
                        st.session_state["last_result_df"] = None
                        st.success(f"Fichier chargé : {uploaded.name}")
                        summary = compute_stats_summary(st.session_state["df"])
                    except Exception as err:
                        st.error(f"Erreur de lecture : {err}")

        st.divider()
        chart_style = st.selectbox(
            "Type de visualisation interactive :",
            ["auto", "3D", "Pie", "Line", "Box", "Radar"],
        )

        st.divider()
        st.subheader("💾 Exporter & Sauvegarder")
        if not st.session_state["df"].empty:
            pdf_bytes = generate_pdf_report_bytes(
                st.session_state["df"],
                dataset_label=st.session_state.get("dataset_label", "Jeu de données"),
                last_question=st.session_state.get("last_question", ""),
                last_result=st.session_state.get("last_result_df"),
            )
            st.download_button(
                label="📄 Télécharger le rapport complet (PDF)",
                data=pdf_bytes,
                file_name="pandalyse_rapport_complet.pdf",
                mime="application/pdf",
                width="stretch",
            )


    # Rangée principale de KPIs détaillés
    k1, k2, k3, k4, k5 = st.columns(5)
    k1.metric("Lignes", summary["rows"])
    k2.metric("Colonnes", summary["columns"])
    k3.metric("Vars. Numériques", len(summary["numeric_columns"]))
    k4.metric("Valeurs Manquantes", summary["missing_cells"])
    if summary["totals"]:
        first_num = summary["numeric_columns"][0]
        k5.metric(f"Total ({first_num})", f"{summary['totals'][first_num]:,.2f}")
    else:
        k5.metric("Total", "0.00")

    current_df = st.session_state.get("df", pd.DataFrame())
    render_quick_dashboard_controls(current_df)
    tab_overview, tab_data, tab_visuals, tab_query = st.tabs([
        "🧭 Synthèse & Diagnostic Détaillé",
        "📋 Données & Édition directe",
        "📈 Graphiques Interactifs / 3D / Radar",
        "⚡ Requête IA & Génération de Code",
    ])

    with tab_overview:
        st.subheader("Synthèse exécutive automatique")
        for ins in summary["insights"]:
            st.markdown(f'<div class="insight-card">{ins}</div>', unsafe_allow_html=True)

        col_stat, col_corr = st.columns([1.25, 1])
        with col_stat:
            st.markdown("**Tableau statistique complet (Moyenne, Médiane, Quartiles, Écart-type)**")
            if not summary["detailed_table"].empty:
                st.dataframe(summary["detailed_table"], width="stretch")
            else:
                st.info("Aucune colonne numérique disponible pour les statistiques détaillées.")

        with col_corr:
            st.markdown("**Matrice de corrélation**")
            corr_fig = build_correlation_heatmap(st.session_state["df"])
            if corr_fig is not None:
                st.plotly_chart(corr_fig, width="stretch",
        key=f"plotly_chart_1_{abs(hash((question if 'question' in locals() else '', chart_style if 'chart_style' in locals() else '', 1))) % 1000000}"
    )
            else:
                st.info("Ajoutez au moins deux colonnes numériques pour visualiser les corrélations.")

        if summary["categorical_columns"]:
            st.markdown("**Répartition des variables catégorielles**")
            cat_cols_ui = st.columns(min(3, len(summary["categorical_columns"])))
            for idx, c_col in enumerate(summary["categorical_columns"][:3]):
                with cat_cols_ui[idx]:
                    vc = st.session_state["df"][c_col].value_counts(dropna=False).reset_index()
                    vc.columns = [c_col, "Effectif"]
                    st.dataframe(vc.head(8), width="stretch")

    with tab_data:
        st.info("Modifiez directement les cellules ou ajoutez des lignes dans le tableau ; tous les indicateurs et exports PDF/Excel se mettent à jour automatiquement :")
        edited_df = st.data_editor(
            st.session_state["df"],
            num_rows="dynamic",
            width="stretch",
            key="pro_data_editor",
        )
        st.session_state["df"] = edited_df

    with tab_visuals:
        fig = build_plotly_figure(st.session_state["df"], chart_style=chart_style)
        if fig is not None:
            st.plotly_chart(fig, width="stretch",
        key=f"plotly_chart_2_{abs(hash((question if 'question' in locals() else '', chart_style if 'chart_style' in locals() else '', 2))) % 1000000}"
    )
        else:
            st.warning("Ajoutez des colonnes numériques et catégorielles pour afficher le graphique interactif.")

    with tab_query:
        question = st.text_input(
            "Posez votre question librement (Français, Arabe, Darija ou Anglais) :",
            value=st.session_state.get("last_question", "Top 3 des équipes par points en graphique"),
            key="free_question_input",
        )

        launch_clicked = st.button("🚀 Lancer l'analyse", type="primary", key="btn_lancer_analyse")
        if launch_clicked:
            outcome = apply_adaptive_analysis(question, st.session_state["df"], run_analyst_agent(question, st.session_state["df"]))
            st.session_state["last_question"] = question
            st.session_state["last_outcome"] = outcome
            if outcome.get("ok") and isinstance(outcome.get("result"), (pd.DataFrame, pd.Series)):
                r_df = outcome["result"].reset_index() if isinstance(outcome["result"], pd.Series) else outcome["result"]
                st.session_state["last_result_df"] = r_df
        elif st.session_state.get("last_outcome") is not None:
            outcome = st.session_state["last_outcome"]
        else:
            outcome = None

        if outcome is not None:

            col_code, col_res = st.columns([1, 1.2])
            with col_code:
                st.markdown("**Code Python généré et exécuté**")
                st.code(outcome["code"], language="python")
                st.caption(f"Statut de l'autocontrôle : {outcome['attempts']} tentative(s)")
                st.download_button(
                    label="⬇️ Télécharger ce script (.py)",
                    data=outcome["code"].encode("utf-8"),
                    file_name="analyse_generee.py",
                    mime="text/x-python",
                )

            with col_res:
                st.markdown("**Résultat détaillé de l'analyse**")
                smart_note = build_smart_note(question, st.session_state["df"])
                if smart_note:
                    st.info(smart_note)
                if outcome["ok"]:
                    if HAS_PLOTLY:
                        dynamic_fig = build_plotly_figure(
                            st.session_state["df"],
                            question=question,
                            chart_style=chart_style,
                        )
                        if dynamic_fig is not None:
                            st.plotly_chart(dynamic_fig, width="stretch",
        key=f"plotly_chart_3_{abs(hash((question if 'question' in locals() else '', chart_style if 'chart_style' in locals() else '', 3))) % 1000000}"
    )
                    if outcome["chart_path"]:
                        st.image(outcome["chart_path"], width="stretch")
                    res_val = outcome["result"]
                    if isinstance(res_val, (pd.DataFrame, pd.Series)):
                        res_df = res_val.reset_index() if isinstance(res_val, pd.Series) else res_val
                        st.session_state["last_result_df"] = res_df
                        st.dataframe(res_df, width="stretch")
                    elif res_val is not None:
                        st.success(str(res_val))
                else:
                    st.warning(f"Ajustement automatique effectué après : {outcome.get('error', '')}")
                    fb_out = apply_adaptive_analysis(question, st.session_state["df"], {"ok": False, "attempts": outcome.get("attempts", 1)})
                    if fb_out.get("ok"):
                        if fb_out.get("chart_path") and Path(fb_out["chart_path"]).exists():
                            st.image(fb_out["chart_path"], width="stretch")
                        if isinstance(fb_out.get("result"), (pd.DataFrame, pd.Series)):
                            r_df = fb_out["result"].reset_index() if isinstance(fb_out["result"], pd.Series) else fb_out["result"]
                            st.session_state["last_result_df"] = r_df
                            st.dataframe(r_df, width="stretch")
                    else:
                        st.error(outcome.get("error") or "Erreur inattendue lors de l'analyse.")


def run_cli_self_test() -> None:
    """Test rapide de validation du moteur, des requêtes multilingues et de l'export PDF/Excel."""
    df = get_demo_dataframe()
    res_bar = run_analyst_agent("Top 3 des équipes par points en graphique", df)
    assert res_bar["ok"], f"Échec du test graphique : {res_bar['error']}"

    res_3d = run_analyst_agent("Analyse 3D des points et des buts", df)
    assert res_3d["ok"], f"Échec du test 3D : {res_3d['error']}"

    titanic_sample = pd.DataFrame({
        "Name": ["Passenger A", "Passenger B", "Passenger C"],
        "Sex": ["male", "female", "female"],
        "Age": [22.0, 38.0, 26.0],
        "Pclass": [3, 1, 3],
        "Fare": [7.25, 71.28, 7.92],
        "Survived": [0, 1, 1],
    })
    res_titanic = run_analyst_agent("Moyenne de Fare par Pclass en graphique", titanic_sample)
    assert res_titanic["ok"], f"Échec du test fichier externe : {res_titanic['error']}"

    pdf_out = generate_pdf_report_bytes(df, "Test Démo", "Top 3 des équipes par points", res_bar["result"])
    assert len(pdf_out) > 2000, "Le fichier PDF généré est trop petit."

    xlsx_out = generate_excel_report_bytes(df, res_bar["result"])
    assert len(xlsx_out) > 2000, "Le fichier Excel généré est trop petit."

    print("OK — Tous les tests (Analyse, 3D, Fichiers externes, Export PDF & Excel) ont réussi !")
    print(res_bar["result"])


if __name__ == "__main__":
    if "--test" in sys.argv:
        run_cli_self_test()
    elif _is_running_in_streamlit():
        render_streamlit_app()
    elif HAS_STREAMLIT:
        print("Pour lancer l'interface web : streamlit run pandalyse_agent.py")
        print("Pour lancer le test rapide : python pandalyse_agent.py --test")
    else:
        run_cli_self_test()
