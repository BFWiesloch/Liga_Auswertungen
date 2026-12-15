import hmac
import io
import os
import re
import urllib.parse
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Optional, Set, Tuple

import numpy as np
import pandas as pd
import requests
from requests.auth import HTTPBasicAuth
import streamlit as st

ANONYM_PLATZHALTER = "Anonym (keine Einw.)"
SPIELART_OPTIONEN = ["Liga", "Test", "Freundsch."]

DATEINAMEN_MANNSCHAFTEN: Dict[str, str] = {
    "Mannschaft 1": "Petanque_Liga_Daten_1.xlsx",
    "Mannschaft 2": "Petanque_Liga_Daten_2.xlsx",
    "Mannschaft 3": "Petanque_Liga_Daten_3.xlsx",
    "Mannschaft 4": "Petanque_Liga_Daten_4.xlsx",
}


def _normalisiere_datum_str(val) -> str:
    if val is None or (isinstance(val, float) and np.isnan(val)):
        return ""
    if isinstance(val, (datetime, pd.Timestamp)):
        return val.strftime("%Y-%m-%d")
    text = str(val).strip()
    if not text or text.lower() in {"nan", "none", "nat"}:
        return ""
    m_de = re.fullmatch(r"(\d{1,2})\.(\d{1,2})\.(\d{4})", text)
    if m_de:
        return f"{int(m_de.group(3)):04d}-{int(m_de.group(2)):02d}-{int(m_de.group(1)):02d}"
    return text[:10]


def _normalisiere_spielart(val) -> str:
    if val is None:
        return "Liga"
    if isinstance(val, bool):
        return "Liga" if val else "Freundsch."
    text = str(val).strip()
    if text in SPIELART_OPTIONEN:
        return text
    low = text.lower()
    if low in {"true", "1", "wahr", "ja", "yes", "liga"}:
        return "Liga"
    if low in {"test", "testspiel"}:
        return "Test"
    if low in {"freundsch.", "freundschaft", "freundschaftsspiel", "false", "0", "nein", "no"}:
        return "Freundsch."
    return "Liga"


def _normalisiere_punkte_optional(val) -> Optional[int]:
    if val is None:
        return None
    try:
        if pd.isna(val):
            return None
    except (TypeError, ValueError):
        pass
    s = str(val).strip()
    if s == "" or s.lower() in {"nan", "none", "<na>"}:
        return None
    try:
        return max(0, min(13, int(float(s))))
    except Exception:
        return None


def _finde_secrets_pfade() -> List[Path]:
    kandidaten = [
        Path.cwd() / ".streamlit" / "secrets.toml",
        Path(__file__).resolve().parent / ".streamlit" / "secrets.toml",
        Path.home() / ".streamlit" / "secrets.toml",
    ]
    gesehen = set()
    eindeutige: List[Path] = []
    for p in kandidaten:
        rp = str(p.resolve()) if p.exists() else str(p)
        if rp not in gesehen:
            gesehen.add(rp)
            eindeutige.append(p)
    return eindeutige


def _to_plain_dict(obj):
    if isinstance(obj, dict):
        return {str(k): _to_plain_dict(v) for k, v in obj.items()}
    try:
        # Streamlit AttrDict / Mapping
        return {str(k): _to_plain_dict(obj[k]) for k in obj.keys()}
    except Exception:
        return obj


def _lade_toml_daten() -> Tuple[Optional[dict], Optional[str]]:
    # Zuerst st.secrets nutzen, falls verfügbar (rekursiv in normale Dicts wandeln)
    try:
        if hasattr(st, "secrets") and len(st.secrets) > 0:
            plain = _to_plain_dict(st.secrets)
            if isinstance(plain, dict) and plain:
                return plain, "st.secrets"
    except Exception:
        pass

    for pfad in _finde_secrets_pfade():
        if pfad.exists():
            try:
                import tomllib

                data = tomllib.loads(pfad.read_text(encoding="utf-8"))
                if isinstance(data, dict):
                    return data, str(pfad)
            except Exception as exc:
                st.warning(f"Konnte secrets.toml '{pfad}' nicht lesen: {exc}")
    return None, None


def _lade_hidrive_config(
    toml_data: Optional[dict] = None,
    toml_quelle: Optional[str] = None,
) -> Tuple[Optional[Dict[str, str]], Optional[str]]:
    user = os.environ.get("HIDRIVE_USER", "").strip()
    password = os.environ.get("HIDRIVE_PASSWORD", "")
    base_url = os.environ.get("HIDRIVE_BASE_URL", "").strip().rstrip("/")
    quelle_info = "Umgebungsvariablen" if (user and password and base_url) else None

    if not (user and password and base_url):
        if toml_data is None:
            toml_data, toml_quelle = _lade_toml_daten()
        if isinstance(toml_data, dict):
            hd = toml_data.get("hidrive", {})
            if isinstance(hd, dict):
                user = user or str(hd.get("user", "")).strip()
                password = password or str(hd.get("password", ""))
                raw_url = hd.get("base_url") or hd.get("url") or hd.get("webdav_url") or ""
                base_url = base_url or str(raw_url).strip().rstrip("/")
                if user and password and base_url:
                    quelle_info = toml_quelle

    if user and password and base_url:
        return {"user": user, "password": password, "base_url": base_url}, quelle_info
    return None, None


def _extrahiere_passwort_regeln(toml_data: Optional[dict]) -> Tuple[List[str], Dict[str, str]]:
    admin_pws: List[str] = []
    team_pws: Dict[str, str] = {}

    if not isinstance(toml_data, dict):
        return admin_pws, team_pws

    def _collect_pw_values(obj) -> None:
        if isinstance(obj, str) and obj.strip():
            admin_pws.append(obj.strip())
        elif isinstance(obj, list):
            for item in obj:
                if isinstance(item, str) and item.strip():
                    admin_pws.append(item.strip())
        elif isinstance(obj, dict):
            for v in obj.values():
                if isinstance(v, str) and v.strip():
                    admin_pws.append(v.strip())
                elif isinstance(v, list):
                    for item in v:
                        if isinstance(item, str) and item.strip():
                            admin_pws.append(item.strip())

    for key in ["app_password", "admin_password", "admin_passwords", "master_password", "super_password"]:
        if key in toml_data:
            _collect_pw_values(toml_data.get(key))

    for sec_key in ["auth", "admin", "admins", "app", "security", "passwords"]:
        sec_val = toml_data.get(sec_key)
        if isinstance(sec_val, dict):
            for sub_key in [
                "admin_password",
                "admin_passwords",
                "app_password",
                "app_passwords",
                "password",
                "passwords",
                "master_password",
            ]:
                if sub_key in sec_val:
                    _collect_pw_values(sec_val.get(sub_key))

    for team_section_key in ["team_passwords", "teampassword", "team_password", "teampasswords"]:
        raw_team_pws = toml_data.get(team_section_key, {})
        if isinstance(raw_team_pws, dict):
            for m_key, pw_val in raw_team_pws.items():
                if pw_val is None:
                    continue
                pw_str = str(pw_val).strip()
                if not pw_str:
                    continue
                k_str = str(m_key).strip()
                if k_str.lower() in {"admin", "administrator", "root", "app"}:
                    admin_pws.append(pw_str)
                elif k_str in DATEINAMEN_MANNSCHAFTEN:
                    team_pws[k_str] = pw_str
                elif k_str.isdigit() and f"Mannschaft {int(k_str)}" in DATEINAMEN_MANNSCHAFTEN:
                    team_pws[f"Mannschaft {int(k_str)}"] = pw_str
                else:
                    m_match = re.fullmatch(r"mannschaft[_\s-]*(\d+)", k_str, flags=re.IGNORECASE)
                    if m_match:
                        cand = f"Mannschaft {int(m_match.group(1))}"
                        if cand in DATEINAMEN_MANNSCHAFTEN:
                            team_pws[cand] = pw_str

    return admin_pws, team_pws


def _pruefe_passwort(
    passwort_eingabe: str,
    admin_pws: List[str],
    team_pws: Dict[str, str],
) -> Tuple[bool, Set[str], str]:
    if not (admin_pws or team_pws):
        return True, set(DATEINAMEN_MANNSCHAFTEN.keys()), "Kein Passwort in secrets.toml hinterlegt"

    pw = (passwort_eingabe or "").strip()
    if not pw:
        return False, set(), "Bitte Passwort eingeben."

    if any(hmac.compare_digest(pw, adm) for adm in admin_pws):
        return True, set(DATEINAMEN_MANNSCHAFTEN.keys()), "Admin-/App-Zugriff (alle Mannschaften)"

    erlaubte: Set[str] = set()
    for m_name, sec_pw in team_pws.items():
        if hmac.compare_digest(pw, sec_pw):
            erlaubte.add(m_name)

    if not erlaubte:
        return False, set(), "Ungültiges Passwort."

    return True, erlaubte, f"Mannschaftszugriff: {', '.join(sorted(erlaubte))}"


def _fetch_hidrive(url: str, cfg: Dict[str, str]) -> Optional[bytes]:
    resp = requests.get(url, auth=HTTPBasicAuth(cfg["user"], cfg["password"]), timeout=25)
    resp.raise_for_status()
    return resp.content


def _lade_spieltage_aus_quelle(
    mannschaft: str,
    quelle: str,
    downloads_dir: Path,
    hidrive_cfg: Optional[Dict[str, str]],
) -> Tuple[pd.DataFrame, str, List[str]]:
    fname = DATEINAMEN_MANNSCHAFTEN[mannschaft]
    lokaler_pfad = downloads_dir / fname
    hinweise: List[str] = []

    def _parse_xls(raw_bytes: bytes) -> Tuple[pd.DataFrame, Optional[str]]:
        xls = pd.ExcelFile(io.BytesIO(raw_bytes))
        if "Spieltage" not in xls.sheet_names:
            return pd.DataFrame(), f"Blatt 'Spieltage' fehlt (vorhanden: {xls.sheet_names})"
        df = pd.read_excel(xls, sheet_name="Spieltage")
        if df.empty:
            return pd.DataFrame(), "Blatt 'Spieltage' ist leer"
        if "Spielart" not in df.columns and "Ligaspiel" in df.columns:
            df["Spielart"] = df["Ligaspiel"].apply(_normalisiere_spielart)
        df["Mannschaft"] = mannschaft
        df["Datum"] = df["Datum"].apply(_normalisiere_datum_str)
        df["Spielart"] = df["Spielart"].apply(_normalisiere_spielart)
        df["Begegnung_Nr"] = pd.to_numeric(df.get("Begegnung_Nr", 1), errors="coerce").fillna(1).astype(int)
        df["Gegner"] = df.get("Gegner", "").fillna("").astype(str).str.strip()
        df["Team"] = df.get("Team", "").fillna("").astype(str).str.strip()
        for col in ["Spieler_1", "Spieler_2", "Spieler_3", "Ausgewechselt", "Einwechselspieler"]:
            if col not in df.columns:
                df[col] = ""
            df[col] = df[col].apply(
                lambda x: "" if pd.isna(x) or str(x).strip().lower() in {"nan", "none", "<na>"} else str(x).strip()
            )
        df["Punkte_Eigen"] = df.get("Punkte_Eigen", pd.Series(dtype=object)).apply(_normalisiere_punkte_optional)
        df["Punkte_Gegner"] = df.get("Punkte_Gegner", pd.Series(dtype=object)).apply(_normalisiere_punkte_optional)
        return df, None

    versuche = []
    if quelle in {"auto", "hidrive"}:
        if hidrive_cfg:
            url = f"{hidrive_cfg['base_url']}/{urllib.parse.quote(fname)}"
            versuche.append(("HiDrive", lambda u=url: _fetch_hidrive(u, hidrive_cfg), url))
        else:
            hinweise.append("HiDrive nicht konfiguriert")
    if quelle in {"auto", "local"}:
        versuche.append(("Lokal", lambda p=lokaler_pfad: p.read_bytes() if p.exists() else None, str(lokaler_pfad)))

    for label, fn, ort in versuche:
        try:
            data = fn()
            if data:
                df_parsed, parse_err = _parse_xls(data)
                if not df_parsed.empty:
                    return df_parsed, label, hinweise
                if parse_err:
                    hinweise.append(f"{label} ({ort}): {parse_err}")
            else:
                hinweise.append(f"{label} ({ort}): Datei nicht vorhanden")
        except Exception as exc:
            hinweise.append(f"{label} ({ort}): {exc}")

    return pd.DataFrame(), "Nicht gefunden", hinweise


def auswerten_spieltage(
    df: pd.DataFrame,
    spielart_filter: Optional[str] = None,
    jahr_filter: Optional[int] = None,
) -> Tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    if df.empty:
        return pd.DataFrame(), pd.DataFrame(), pd.DataFrame()

    work = df.copy()
    if spielart_filter and spielart_filter != "Alle":
        work = work[work["Spielart"] == spielart_filter]
    if jahr_filter is not None:
        work = work[work["Datum"].str.startswith(f"{jahr_filter:04d}-")]

    if work.empty:
        return pd.DataFrame(), pd.DataFrame(), pd.DataFrame()

    beg_rows = []
    for (m_name, dat, art, b_nr), grp in work.groupby(["Mannschaft", "Datum", "Spielart", "Begegnung_Nr"], sort=True):
        gegner_list = [g for g in grp["Gegner"].tolist() if g]
        gegner = gegner_list[-1] if gegner_list else "—"
        spiele_gew = 0
        spiele_verl = 0
        spiele_offen = 0
        pkt_eig_sum = 0
        pkt_geg_sum = 0

        for _, r in grp.iterrows():
            pe = _normalisiere_punkte_optional(r.get("Punkte_Eigen"))
            pg = _normalisiere_punkte_optional(r.get("Punkte_Gegner"))
            if pe is not None and pg is not None:
                pkt_eig_sum += pe
                pkt_geg_sum += pg
                if pe > pg:
                    spiele_gew += 1
                elif pg > pe:
                    spiele_verl += 1
            else:
                spiele_offen += 1

        beg_rows.append({
            "Mannschaft": m_name,
            "Datum": dat,
            "Spielart": art,
            "Begegnung": int(b_nr),
            "Gegner": gegner,
            "Spiele_Gew": spiele_gew,
            "Spiele_Verl": spiele_verl,
            "Spiele_Offen": spiele_offen,
            "Punkte_Eigen": pkt_eig_sum,
            "Punkte_Gegner": pkt_geg_sum,
            "Punkte_Diff": pkt_eig_sum - pkt_geg_sum,
        })
    df_begegnungen = pd.DataFrame(beg_rows)

    work_fmt = work.copy()
    work_fmt["Format"] = work_fmt["Team"].apply(
        lambda t: "Triplette" if str(t).startswith("T") else ("Doublette" if str(t).startswith("D") else "Sonstiges")
    )
    fmt_rows = []
    for (m_name, art, fmt), grp in work_fmt.groupby(["Mannschaft", "Spielart", "Format"], sort=True):
        gew = 0
        verl = 0
        pe_tot = 0
        pg_tot = 0
        for _, r in grp.iterrows():
            pe = _normalisiere_punkte_optional(r.get("Punkte_Eigen"))
            pg = _normalisiere_punkte_optional(r.get("Punkte_Gegner"))
            if pe is not None and pg is not None:
                pe_tot += pe
                pg_tot += pg
                if pe > pg:
                    gew += 1
                elif pg > pe:
                    verl += 1
        anz_gewertet = gew + verl
        quote = round((gew / anz_gewertet) * 100, 1) if anz_gewertet > 0 else 0.0
        fmt_rows.append({
            "Mannschaft": m_name,
            "Spielart": art,
            "Format": fmt,
            "Partien_Gewertet": anz_gewertet,
            "Siege": gew,
            "Niederlagen": verl,
            "Siegquote_%": quote,
            "Punkte_Eigen": pe_tot,
            "Punkte_Gegner": pg_tot,
            "Punkte_Diff": pe_tot - pg_tot,
        })
    df_formate = pd.DataFrame(fmt_rows)

    spieler_stats: Dict[Tuple[str, str], Dict[str, int]] = {}

    def _get_entry(m_name: str, sp_name: str) -> Dict[str, int]:
        key = (m_name, sp_name)
        if key not in spieler_stats:
            spieler_stats[key] = {
                "Mannschaft": m_name,
                "Spieler": sp_name,
                "Einsaetze": 0,
                "Start_Triplette": 0,
                "Start_Doublette": 0,
                "Eingewechselt": 0,
                "Ausgewechselt": 0,
                "Team_Siege": 0,
                "Team_Niederlagen": 0,
            }
        return spieler_stats[key]

    for _, r in work.iterrows():
        m_name = str(r["Mannschaft"])
        t_code = str(r.get("Team", "")).strip()
        is_t = t_code.startswith("T")
        is_d = t_code.startswith("D")

        pe = _normalisiere_punkte_optional(r.get("Punkte_Eigen"))
        pg = _normalisiere_punkte_optional(r.get("Punkte_Gegner"))
        gewonnen = 1 if (pe is not None and pg is not None and pe > pg) else 0
        verloren = 1 if (pe is not None and pg is not None and pg > pe) else 0

        start_spieler = [
            str(r.get(c, "")).strip()
            for c in ["Spieler_1", "Spieler_2", "Spieler_3"]
            if str(r.get(c, "")).strip() and str(r.get(c, "")).strip() != ANONYM_PLATZHALTER
        ]
        aus_name = str(r.get("Ausgewechselt", "")).strip()
        ein_name = str(r.get("Einwechselspieler", "")).strip()

        for sp in start_spieler:
            st_entry = _get_entry(m_name, sp)
            st_entry["Einsaetze"] += 1
            if is_t:
                st_entry["Start_Triplette"] += 1
            elif is_d:
                st_entry["Start_Doublette"] += 1
            if sp == aus_name:
                st_entry["Ausgewechselt"] += 1
            st_entry["Team_Siege"] += gewonnen
            st_entry["Team_Niederlagen"] += verloren

        if ein_name and ein_name != ANONYM_PLATZHALTER:
            ein_entry = _get_entry(m_name, ein_name)
            ein_entry["Einsaetze"] += 1
            ein_entry["Eingewechselt"] += 1
            ein_entry["Team_Siege"] += gewonnen
            ein_entry["Team_Niederlagen"] += verloren

    df_spieler = pd.DataFrame(list(spieler_stats.values()))
    if not df_spieler.empty:
        df_spieler = df_spieler.sort_values(
            by=["Mannschaft", "Einsaetze", "Team_Siege", "Spieler"],
            ascending=[True, False, False, True],
        ).reset_index(drop=True)

    return df_begegnungen, df_formate, df_spieler


def _erstelle_excel_bytes(df_beg: pd.DataFrame, df_fmt: pd.DataFrame, df_sp: pd.DataFrame) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df_beg.to_excel(writer, sheet_name="Begegnungen", index=False)
        df_fmt.to_excel(writer, sheet_name="Formate", index=False)
        df_sp.to_excel(writer, sheet_name="Spieler", index=False)
    buf.seek(0)
    return buf.getvalue()


def run_webapp() -> None:
    st.set_page_config(page_title="Pétanque Liga – Spieltagsauswertung", layout="wide")
    st.title("Pétanque Liga – Spieltagsauswertung")

    toml_data, toml_quelle = _lade_toml_daten()
    admin_pws, team_pws = _extrahiere_passwort_regeln(toml_data)
    hat_pw_schutz = bool(admin_pws or team_pws)

    if "auth_freigegeben_teams" not in st.session_state:
        st.session_state["auth_freigegeben_teams"] = set() if hat_pw_schutz else set(DATEINAMEN_MANNSCHAFTEN.keys())
        st.session_state["auth_status_text"] = "" if hat_pw_schutz else "Kein Passwort in secrets.toml hinterlegt"

    with st.sidebar:
        st.header("Zugang & Datenquelle")
        if hat_pw_schutz:
            pw_input = st.text_input("Passwort", type="password", key="pw_input_webapp")
            col_login, col_logout = st.columns(2)
            with col_login:
                if st.button("Anmelden", use_container_width=True):
                    ok, teams, info = _pruefe_passwort(pw_input, admin_pws, team_pws)
                    if ok:
                        st.session_state["auth_freigegeben_teams"] = teams
                        st.session_state["auth_status_text"] = info
                    else:
                        st.error(info)
            with col_logout:
                if st.button("Abmelden", use_container_width=True):
                    st.session_state["auth_freigegeben_teams"] = set()
                    st.session_state["auth_status_text"] = ""

        erlaubte_teams: Set[str] = st.session_state.get("auth_freigegeben_teams", set())
        if hat_pw_schutz and not erlaubte_teams:
            st.warning("Bitte Passwort eingeben, um auf Mannschaftsdaten zuzugreifen.")
            st.stop()

        if st.session_state.get("auth_status_text"):
            st.success(st.session_state["auth_status_text"])

        quelle_wahl = st.selectbox(
            "Datenquelle",
            options=["auto", "hidrive", "local"],
            format_func=lambda x: {
                "auto": "Auto (HiDrive mit lokalem Fallback)",
                "hidrive": "IONOS HiDrive",
                "local": "Lokaler Downloads-Ordner",
            }[x],
            index=0,
        )
        downloads_pfad_str = st.text_input("Lokaler Downloads-Ordner", value=str(Path.home() / "Downloads"))
        downloads_dir = Path(downloads_pfad_str.strip() or str(Path.home() / "Downloads"))

        verfuegbare_mannschaften = [m for m in DATEINAMEN_MANNSCHAFTEN.keys() if m in erlaubte_teams]
        gewaehlte_mannschaften = st.multiselect(
            "Mannschaften",
            options=verfuegbare_mannschaften,
            default=verfuegbare_mannschaften,
        )
        spielart_wahl = st.selectbox("Spielart", options=["Liga", "Alle"] + SPIELART_OPTIONEN, index=0)
        jahr_text = st.text_input("Jahr (optional, z. B. 2026)", value="")
        jahr_filter: Optional[int] = int(jahr_text.strip()) if jahr_text.strip().isdigit() else None

    if not gewaehlte_mannschaften:
        st.info("Bitte links mindestens eine Mannschaft auswählen.")
        return

    hidrive_cfg, hd_quelle = _lade_hidrive_config(toml_data, toml_quelle) if quelle_wahl in {"auto", "hidrive"} else (None, None)
    if quelle_wahl in {"auto", "hidrive"}:
        if hd_quelle:
            st.caption(f"HiDrive-Konfiguration geladen aus: `{hd_quelle}`")
        else:
            st.caption("Keine vollständige HiDrive-Konfiguration (`[hidrive]`) gefunden.")

    gesammelte_dfs: List[pd.DataFrame] = []
    status_zeilen: List[str] = []

    for m_name in gewaehlte_mannschaften:
        df_m, src_used, hinweise = _lade_spieltage_aus_quelle(m_name, quelle_wahl, downloads_dir, hidrive_cfg)
        status_zeilen.append(f"**{m_name}:** `{src_used}` ({len(df_m)} Zeilen)")
        for h in hinweise:
            status_zeilen.append(f"  - {h}")
        if not df_m.empty:
            gesammelte_dfs.append(df_m)

    with st.expander("Datenquellen-Status", expanded=not bool(gesammelte_dfs)):
        for line in status_zeilen:
            st.markdown(line)

    if not gesammelte_dfs:
        st.warning("Keine Spieltagsdaten im Blatt `Spieltage` gefunden.")
        return

    df_gesamt = pd.concat(gesammelte_dfs, ignore_index=True)
    df_beg, df_fmt, df_sp = auswerten_spieltage(df_gesamt, spielart_filter=spielart_wahl, jahr_filter=jahr_filter)

    if df_beg.empty and df_fmt.empty and df_sp.empty:
        st.info("Für die gewählten Filter (Spielart / Jahr) liegen keine Daten vor.")
        return

    tab1, tab2, tab3 = st.tabs(["Begegnungen", "Formatvergleich", "Spielerstatistik"])

    with tab1:
        st.subheader("Begegnungsübersicht")
        st.dataframe(df_beg, use_container_width=True, hide_index=True)

    with tab2:
        st.subheader("Formatvergleich (Triplette vs. Doublette)")
        st.dataframe(df_fmt, use_container_width=True, hide_index=True)

    with tab3:
        st.subheader("Spielerstatistik")
        st.dataframe(df_sp, use_container_width=True, hide_index=True)

    excel_bytes = _erstelle_excel_bytes(df_beg, df_fmt, df_sp)
    dateiname_export = f"Spieltage_Auswertung_{datetime.now().strftime('%Y-%m-%d_%H-%M')}.xlsx"
    st.download_button(
        label="Auswertung als Excel (.xlsx) herunterladen",
        data=excel_bytes,
        file_name=dateiname_export,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


if __name__ == "__main__":
    run_webapp()
