import streamlit as st
import pandas as pd
from datetime import date, datetime
import io

# ───────── CONFIG DE PAGE ─────────
st.set_page_config(page_title="Carnet Prépa Physique", page_icon="🏋️", layout="wide")

# ───────── MOT DE PASSE (simple) ─────────
pwd = st.text_input("Mot de passe", type="password")
if pwd != st.secrets.get("APP_PASSWORD", ""):
    st.stop()

# ───────── CONNEXION GOOGLE SHEETS ─────────
import gspread
from google.oauth2.service_account import Credentials

def gs_client():
    # on ouvre PAR CLÉ → pas besoin de scope Drive
    creds = Credentials.from_service_account_info(
        st.secrets["gcp_service_account"],
        scopes=["https://www.googleapis.com/auth/spreadsheets"]
    )
    return gspread.authorize(creds)

SHEET_KEY   = st.secrets["gsheets"]["sheet_key"]           # clé de la feuille (entre /d/ et /edit)
WS_SESS     = st.secrets["gsheets"].get("sessions_ws", "Sessions")
WS_EXOS     = st.secrets["gsheets"].get("exercises_ws", "Exercises")

SESS_COLS = [
    "session_id","date","athlete","groupe","type_seance","duree_min",
    "rpe_session","poids_corps","notes","auteur","saison"
]
EXOS_COLS = [
    "session_id","exercice","charge_kg","series","reps","rpe","recup_s","cote","commentaire","volume"
]

def open_ws(name, cols):
    c = gs_client()
    sh = c.open_by_key(SHEET_KEY)
    try:
        ws = sh.worksheet(name)
    except gspread.WorksheetNotFound:
        ws = sh.add_worksheet(name, rows=2000, cols=len(cols))
        ws.append_row(cols)
    return ws

@st.cache_data(ttl=10)
def load_data():
    ws_s = open_ws(WS_SESS, SESS_COLS)
    ws_e = open_ws(WS_EXOS, EXOS_COLS)
    df_s = pd.DataFrame(ws_s.get_all_records())
    df_e = pd.DataFrame(ws_e.get_all_records())
    if not df_s.empty:
        df_s["date"] = pd.to_datetime(df_s["date"], errors="coerce")
        for c in ["duree_min","rpe_session","poids_corps"]:
            if c in df_s: df_s[c] = pd.to_numeric(df_s[c], errors="coerce")
    if not df_e.empty:
        for c in ["charge_kg","series","reps","rpe","recup_s","volume"]:
            if c in df_e: df_e[c] = pd.to_numeric(df_e[c], errors="coerce")
    return df_s, df_e

def clear_cache():
    load_data.clear()

def season_from_date(d: date) -> str:
    return f"{d.year-1}-{d.year}" if d.month < 7 else f"{d.year}-{d.year+1}"

def new_session_id() -> str:
    return datetime.now().strftime("%Y%m%d-%H%M%S")

# ───────── UTILITAIRES ÉDITION (chercher/mettre à jour) ─────────
def a1_letters(n:int) -> str:
    s = ""
    while n > 0:
        n, r = divmod(n-1, 26); s = chr(65+r)+s
    return s

def find_row_by_id(ws, session_id:str|int):
    colA = ws.col_values(1)  # "session_id" supposé en A1
    for i, v in enumerate(colA, start=1):
        if i == 1:  # header
            continue
        if str(v).strip() == str(session_id).strip():
            return i
    return None

def replace_exercises_for_session(ws_e, session_id, exos_df: pd.DataFrame):
    # supprime l'existant pour ce session_id
    matches = ws_e.findall(str(session_id))
    for cell in sorted(matches, key=lambda c: c.row, reverse=True):
        ws_e.delete_rows(cell.row)
    ex = exos_df.fillna("")
    ex = ex[ex["exercice"].astype(str).str.strip() != ""].copy()
    if ex.empty: 
        return
    # calcule volume
    ex["charge_kg"] = pd.to_numeric(ex["charge_kg"], errors="coerce")
    ex["series"]    = pd.to_numeric(ex["series"], errors="coerce")
    ex["reps"]      = pd.to_numeric(ex["reps"], errors="coerce")
    ex["volume"]    = (ex["charge_kg"].fillna(0)*ex["reps"].fillna(0)*ex["series"].fillna(0)).round(2)
    ex["session_id"]= str(session_id)
    ex = ex.reindex(columns=EXOS_COLS)
    ws_e.append_rows(ex.astype(str).values.tolist())

# ───────── UI ─────────
st.title("🏋️ Carnet Prépa Physique")
st.caption("Séances par athlète/groupe, exos (charges/séries/reps/RPE/récup), suivi et export — stocké dans Google Sheets.")

tab_new, tab_view = st.tabs(["➕ Nouvelle séance", "🔎 Consulter / Modifier / Exporter"])

# ========== ONGLET NOUVELLE ==========
with tab_new:
    df_s, df_e = load_data()

    st.subheader("Infos séance")
    with st.form("form_new", clear_on_submit=True):
        c1,c2,c3,c4 = st.columns(4)
        d = c1.date_input("Date", value=date.today(), format="DD/MM/YYYY")
        athlete = c2.text_input("Athlète", placeholder="Nom Prénom")
        groupe  = c3.text_input("Groupe", placeholder="U15, Adultes, Compétiteurs…")
        ttype   = c4.selectbox("Type", ["Force","Hypertrophie","Puissance","Vitesse","Endurance","Mixte"])

        c5,c6,c7,c8 = st.columns(4)
        duree   = c5.number_input("Durée (min)", 10, 240, 60, 5)
        rpe_s   = c6.slider("RPE séance", 1, 10, 6)
        poids   = c7.number_input("Poids (kg)", min_value=0.0, value=0.0, step=0.5, format="%.1f")
        auteur  = c8.text_input("Auteur", value="")

        notes = st.text_area("Notes (contexte, fatigue, contraintes…)", height=80)

        st.markdown("### Exercices")
        default_rows = 6
        init = pd.DataFrame([{
            "exercice":"","charge_kg":"","series":"","reps":"","rpe":"","recup_s":"","cote":"","commentaire":""
        } for _ in range(default_rows)])

        exos = st.data_editor(
            init,
            column_config={
                "exercice":  st.column_config.TextColumn("Exercice"),
                "charge_kg": st.column_config.NumberColumn("Charge (kg)", step=2.5),
                "series":    st.column_config.NumberColumn("Séries", step=1),
                "reps":      st.column_config.NumberColumn("Reps", step=1),
                "rpe":       st.column_config.NumberColumn("RPE", min_value=1, max_value=10, step=1),
                "recup_s":   st.column_config.NumberColumn("Récup (s)", step=15),
                "cote":      st.column_config.TextColumn("Côté (G/D/—)"),
                "commentaire": st.column_config.TextColumn("Commentaire"),
            },
            num_rows="dynamic",
            use_container_width=True
        )

        submit = st.form_submit_button("💾 Enregistrer la séance")
        if submit:
            sid = new_session_id()
            ws_s = open_ws(WS_SESS, SESS_COLS)
            row = {
                "session_id": sid,
                "date": pd.to_datetime(d).strftime("%Y-%m-%d"),
                "athlete": athlete.strip(),
                "groupe": groupe.strip(),
                "type_seance": ttype,
                "duree_min": int(duree),
                "rpe_session": int(rpe_s),
                "poids_corps": float(poids),
                "notes": notes.strip(),
                "auteur": auteur.strip(),
                "saison": season_from_date(d)
            }
            ws_s.append_row([row.get(k,"") for k in SESS_COLS])

            ws_e = open_ws(WS_EXOS, EXOS_COLS)
            replace_exercises_for_session(ws_e, sid, exos)
            clear_cache()
            st.success(f"✅ Séance enregistrée (ID {sid})")

# ========== ONGLET CONSULTER / MODIFIER ==========
with tab_view:
    df_s, df_e = load_data()
    if df_s.empty:
        st.info("Aucune séance. Ajoute-en depuis l’onglet **Nouvelle séance**.")
        st.stop()

    st.subheader("Filtres")
    c1,c2,c3,c4 = st.columns(4)
    dmin = pd.to_datetime(df_s["date"].min()).date() if df_s["date"].notna().any() else date.today()
    dmax = pd.to_datetime(df_s["date"].max()).date() if df_s["date"].notna().any() else date.today()
    date_range = c1.date_input("Plage dates", value=(dmin, dmax))
    athletes = ["Tous"] + sorted([a for a in df_s["athlete"].dropna().unique() if str(a).strip()!=""])
    athlete_sel = c2.selectbox("Athlète", athletes, index=0)
    groupes = ["Tous"] + sorted([g for g in df_s["groupe"].dropna().unique() if str(g).strip()!=""])
    groupe_sel = c3.selectbox("Groupe", groupes, index=0)
    types = ["Tous"] + sorted(df_s["type_seance"].dropna().unique())
    type_sel = c4.selectbox("Type", types, index=0)

    dff = df_s.copy()
    if isinstance(date_range, tuple) and len(date_range)==2:
        dff = dff[(dff["date"].dt.date >= date_range[0]) & (dff["date"].dt.date <= date_range[1])]
    if athlete_sel != "Tous": dff = dff[dff["athlete"] == athlete_sel]
    if groupe_sel  != "Tous": dff = dff[dff["groupe"] == groupe_sel]
    if type_sel    != "Tous": dff = dff[dff["type_seance"] == type_sel]
    dff = dff.sort_values("date", ascending=False)

    st.subheader("Séances")
    show = dff[["date","athlete","groupe","type_seance","duree_min","rpe_session","saison","session_id"]].copy()
    show["date"] = pd.to_datetime(show["date"], errors="coerce").dt.strftime("%d/%m/%Y")
    st.dataframe(show, use_container_width=True, hide_index=True)

    # ───── ÉDITION (incluse) ─────
    st.divider()
    st.subheader("✏️ Modifier une séance")

    if dff.empty:
        st.caption("Aucune séance à éditer avec les filtres actuels.")
    else:
        choix = dff.copy()
        choix["label"] = choix.apply(lambda r: f"{r['session_id']} — {pd.to_datetime(r['date']).strftime('%d/%m/%Y')} — {r['athlete'] or r['groupe']}", axis=1)
        selected_sid = st.selectbox("Choisis une séance", options=choix["session_id"].tolist(),
                                    format_func=lambda sid: choix.loc[choix['session_id']==sid, "label"].values[0])

        row = df_s.loc[df_s["session_id"]==selected_sid].iloc[0]

        with st.form("edit_form", clear_on_submit=False):
            c1,c2,c3,c4 = st.columns(4)
            new_date  = c1.date_input("Date", value=pd.to_datetime(row["date"]).date(), format="DD/MM/YYYY")
            new_ath   = c2.text_input("Athlète", value=str(row.get("athlete","")))
            new_grp   = c3.text_input("Groupe",  value=str(row.get("groupe","")))
            new_type  = c4.selectbox("Type", ["Force","Hypertrophie","Puissance","Vitesse","Endurance","Mixte"], index=0 if row.get("type_seance","Force") not in ["Force","Hypertrophie","Puissance","Vitesse","Endurance","Mixte"] else ["Force","Hypertrophie","Puissance","Vitesse","Endurance","Mixte"].index(row.get("type_seance","Force")))

            c5,c6,c7,c8 = st.columns(4)
            new_duree = c5.number_input("Durée (min)", 10, 240, int(row.get("duree_min",60)), 5)
            base_rpe  = int(row.get("rpe_session",6)) if pd.notna(row.get("rpe_session",6)) else 6
            new_rpe_s = c6.slider("RPE séance", 1, 10, base_rpe)
            new_poids = c7.number_input("Poids (kg)", min_value=0.0, value=float(row.get("poids_corps",0.0) or 0.0), step=0.5, format="%.1f")
            new_auteur= c8.text_input("Auteur", value=str(row.get("auteur","")))

            new_notes = st.text_area("Notes", value=str(row.get("notes","")), height=80)

            st.markdown("#### Exercices (remplacera la liste existante)")
            # pré-remplir exos existants
            ex_exist = df_e[df_e["session_id"]==selected_sid][["exercice","charge_kg","series","reps","rpe","recup_s","cote","commentaire"]].copy()
            if ex_exist.empty:
                ex_exist = pd.DataFrame([{"exercice":"","charge_kg":"","series":"","reps":"","rpe":"","recup_s":"","cote":"","commentaire":""} for _ in range(6)])
            exos_edit = st.data_editor(
                ex_exist,
                column_config={
                    "exercice":  st.column_config.TextColumn("Exercice"),
                    "charge_kg": st.column_config.NumberColumn("Charge (kg)", step=2.5),
                    "series":    st.column_config.NumberColumn("Séries", step=1),
                    "reps":      st.column_config.NumberColumn("Reps", step=1),
                    "rpe":       st.column_config.NumberColumn("RPE", min_value=1, max_value=10, step=1),
                    "recup_s":   st.column_config.NumberColumn("Récup (s)", step=15),
                    "cote":      st.column_config.TextColumn("Côté (G/D/—)"),
                    "commentaire": st.column_config.TextColumn("Commentaire"),
                },
                num_rows="dynamic",
                use_container_width=True
            )

            submit_edit = st.form_submit_button("💾 Enregistrer les modifications")
            if submit_edit:
                ws_s = open_ws(WS_SESS, SESS_COLS)
                row_idx = find_row_by_id(ws_s, selected_sid)
                if row_idx is None:
                    st.error("Séance introuvable dans Google Sheets.")
                else:
                    updated = {
                        "session_id": selected_sid,
                        "date": pd.to_datetime(new_date).strftime("%Y-%m-%d"),
                        "athlete": new_ath.strip(),
                        "groupe": new_grp.strip(),
                        "type_seance": new_type,
                        "duree_min": int(new_duree),
                        "rpe_session": int(new_rpe_s),
                        "poids_corps": float(new_poids),
                        "notes": new_notes.strip(),
                        "auteur": new_auteur.strip(),
                        "saison": season_from_date(new_date)
                    }
                    end_col = a1_letters(len(SESS_COLS))
                    ws_s.update(f"A{row_idx}:{end_col}{row_idx}", [[updated.get(k,"") for k in SESS_COLS]])

                    ws_e = open_ws(WS_EXOS, EXOS_COLS)
                    replace_exercises_for_session(ws_e, selected_sid, exos_edit)

                    clear_cache()
                    st.success("Modifications enregistrées ✅")
                    st.rerun()

    # Stats rapides & export
    st.divider()
    st.subheader("Export & Stats")
    joined = pd.merge(dff, df_e, on="session_id", how="left")
    st.download_button("⬇️ Export CSV (séances + exos filtrés)",
        data=joined.to_csv(index=False).encode("utf-8"),
        file_name="prep_physique_export.csv", mime="text/csv")
    out = io.BytesIO()
    with pd.ExcelWriter(out, engine="xlsxwriter") as writer:
        dff.to_excel(writer, index=False, sheet_name="Sessions")
        joined.to_excel(writer, index=False, sheet_name="Exercises")
    st.download_button("⬇️ Export Excel (xlsx)",
        data=out.getvalue(),
        file_name="prep_physique_export.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
