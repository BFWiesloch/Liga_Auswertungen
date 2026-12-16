import hmac
import hashlib
import io
import json
import os
import platform
import re
import secrets
import time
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
IS_LOCAL = platform.system() == "Windows"
LOKALER_DOWNLOAD_PFAD = os.path.join(os.path.expanduser("~"), "Downloads")

DATEINAMEN_MANNSCHAFTEN: Dict[str, str] = {
    "Mannschaft 1": "Petanque_Liga_Daten_1.xlsx",
    "Mannschaft 2": "Petanque_Liga_Daten_2.xlsx",
    "Mannschaft 3": "Petanque_Liga_Daten_3.xlsx",
    "Mannschaft 4": "Petanque_Liga_Daten_4.xlsx",
}

# ==============================================================================
# PASSWORTSCHUTZ (EIGENE PASSWORTDATEI FÜR AUSWERTUNGSTOOL + ADMIN-RÜCKSETZEN)
# ==============================================================================
PASSWORT_DATEINAME_HIDRIVE = "Auswertungen_Passwoerter.json"
PASSWORT_DATEI_LOKAL = os.path.join(LOKALER_DOWNLOAD_PFAD, PASSWORT_DATEINAME_HIDRIVE)
PBKDF2_ITERATIONEN = 200_000

LOGIN_MAX_FEHLVERSUCHE = 5
LOGIN_SPERRE_BASIS_SEKUNDEN = 120
LOGIN_SPERRE_MAX_SEKUNDEN = 30 * 60
LOGIN_SCHUTZ_KEYS: Set[str] = {
    "login_fehlversuche",
    "login_sperre_bis",
    "login_sperre_stufe",
}


def _berechne_sperrdauer_sekunden(eskalationsstufe: int) -> int:
    sperre = LOGIN_SPERRE_BASIS_SEKUNDEN * (2 ** max(0, eskalationsstufe))
    return min(sperre, LOGIN_SPERRE_MAX_SEKUNDEN)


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
        return {str(k): _to_plain_dict(obj[k]) for k in obj.keys()}
    except Exception:
        return obj


@st.cache_data(ttl=120)
def _lade_toml_daten_gecached() -> Tuple[Optional[dict], Optional[str]]:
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


def _lade_toml_daten() -> Tuple[Optional[dict], Optional[str]]:
    return _lade_toml_daten_gecached()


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


def _erstelle_passwort_eintrag(klartext_pw: str) -> dict:
    salt_hex = secrets.token_hex(16)
    dk = hashlib.pbkdf2_hmac(
        "sha256",
        str(klartext_pw).encode("utf-8"),
        bytes.fromhex(salt_hex),
        PBKDF2_ITERATIONEN,
    )
    return {
        "salt": salt_hex,
        "hash": dk.hex(),
        "iterations": PBKDF2_ITERATIONEN,
        "updated_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }


def _pruefe_passwort_eintrag(klartext_pw: str, eintrag: object) -> bool:
    if not isinstance(eintrag, dict):
        return False
    salt_hex = str(eintrag.get("salt", "")).strip()
    hash_hex = str(eintrag.get("hash", "")).strip()
    if not salt_hex or not hash_hex:
        return False
    try:
        iterationen = int(eintrag.get("iterations", PBKDF2_ITERATIONEN))
        dk = hashlib.pbkdf2_hmac(
            "sha256",
            str(klartext_pw).encode("utf-8"),
            bytes.fromhex(salt_hex),
            iterationen,
        )
        return hmac.compare_digest(dk.hex(), hash_hex)
    except Exception:
        return False


def _baue_hidrive_passwort_url(
    toml_data: Optional[dict] = None,
    toml_quelle: Optional[str] = None,
) -> Tuple[Optional[str], Optional[Dict[str, str]]]:
    cfg, _ = _lade_hidrive_config(toml_data, toml_quelle)
    if not cfg:
        return None, None
    url = f"{cfg['base_url']}/{urllib.parse.quote(PASSWORT_DATEINAME_HIDRIVE)}"
    return url, cfg


@st.cache_data(ttl=120)
def _lade_cloud_passwoerter_gecached(pw_url: str, user: str, password: str) -> Tuple[dict, Optional[str]]:
    try:
        resp = requests.get(
            pw_url,
            auth=HTTPBasicAuth(user, password),
            timeout=20,
        )
        if resp.status_code == 404:
            return {}, None
        resp.raise_for_status()
        daten = json.loads(resp.content.decode("utf-8"))
        if isinstance(daten, dict):
            return daten, None
        return {}, None
    except Exception as exc:
        return {}, str(exc)


def _lade_cloud_passwoerter(
    toml_data: Optional[dict] = None,
    toml_quelle: Optional[str] = None,
) -> dict:
    pw_url, cfg = _baue_hidrive_passwort_url(toml_data, toml_quelle)
    if pw_url and cfg:
        daten, err = _lade_cloud_passwoerter_gecached(pw_url, cfg["user"], cfg["password"])
        if err is None:
            return daten
    if os.path.exists(PASSWORT_DATEI_LOKAL):
        try:
            with open(PASSWORT_DATEI_LOKAL, "r", encoding="utf-8") as f:
                daten = json.load(f)
            if isinstance(daten, dict):
                return daten
        except Exception:
            pass
    return {}


def _speichere_cloud_passwoerter(
    daten_dict: dict,
    toml_data: Optional[dict] = None,
    toml_quelle: Optional[str] = None,
) -> Tuple[bool, str]:
    json_bytes = json.dumps(daten_dict, indent=2, ensure_ascii=False).encode("utf-8")
    pw_url, cfg = _baue_hidrive_passwort_url(toml_data, toml_quelle)
    if pw_url and cfg:
        try:
            resp = requests.put(
                pw_url,
                data=json_bytes,
                auth=HTTPBasicAuth(cfg["user"], cfg["password"]),
                headers={"Content-Type": "application/json; charset=utf-8"},
                timeout=20,
            )
            resp.raise_for_status()
            _lade_cloud_passwoerter_gecached.clear()
            if IS_LOCAL:
                try:
                    os.makedirs(os.path.dirname(PASSWORT_DATEI_LOKAL), exist_ok=True)
                    with open(PASSWORT_DATEI_LOKAL, "wb") as f:
                        f.write(json_bytes)
                except Exception:
                    pass
            return True, f"Passwort erfolgreich in eigener Datei auf IONOS HiDrive ('{PASSWORT_DATEINAME_HIDRIVE}') gespeichert!"
        except Exception as exc:
            return False, f"Fehler beim Speichern auf IONOS HiDrive: {exc}"

    if IS_LOCAL:
        try:
            os.makedirs(os.path.dirname(PASSWORT_DATEI_LOKAL), exist_ok=True)
            with open(PASSWORT_DATEI_LOKAL, "wb") as f:
                f.write(json_bytes)
            return True, f"HiDrive nicht konfiguriert – Passwort lokal in '{PASSWORT_DATEI_LOKAL}' gespeichert."
        except Exception as exc:
            return False, f"Fehler beim lokalen Speichern: {exc}"

    return False, "IONOS HiDrive ist in den Streamlit Secrets nicht konfiguriert."


def _extrahiere_passwort_regeln(toml_data: Optional[dict]) -> Tuple[List[str], Dict[str, str]]:
    admin_pws: List[str] = []
    team_pws: Dict[str, str] = {}

    if not isinstance(toml_data, dict):
        return admin_pws, team_pws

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
                    if pw_str not in admin_pws:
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

    legacy_pw = str(toml_data.get("app_password", "")).strip()
    if legacy_pw and legacy_pw not in admin_pws:
        admin_pws.append(legacy_pw)

    return admin_pws, team_pws


def _pruefe_zugang_fuer_rolle(
    rolle_key: str,
    eingabe_pw: str,
    toml_data: Optional[dict] = None,
    toml_quelle: Optional[str] = None,
) -> bool:
    pw = str(eingabe_pw or "")
    if not pw:
        return False

    cloud_pws = _lade_cloud_passwoerter(toml_data, toml_quelle)
    admin_secrets, team_secrets = _extrahiere_passwort_regeln(toml_data)

    if rolle_key == "Admin":
        if "Admin" in cloud_pws and _pruefe_passwort_eintrag(pw, cloud_pws["Admin"]):
            return True
        return any(hmac.compare_digest(pw, adm_pw) for adm_pw in admin_secrets)

    if rolle_key in DATEINAMEN_MANNSCHAFTEN:
        if rolle_key in cloud_pws:
            return _pruefe_passwort_eintrag(pw, cloud_pws[rolle_key])
        sec_pw = team_secrets.get(rolle_key, "")
        return bool(sec_pw) and hmac.compare_digest(pw, sec_pw)

    return False


def _ermittle_erlaubte_mannschaften(
    eingabe_pw: str,
    toml_data: Optional[dict] = None,
    toml_quelle: Optional[str] = None,
) -> Tuple[Optional[List[str]], Optional[str]]:
    pw = str(eingabe_pw or "")
    if not pw:
        return None, None

    alle_mannschaften = list(DATEINAMEN_MANNSCHAFTEN.keys())
    cloud_pws = _lade_cloud_passwoerter(toml_data, toml_quelle)
    admin_secrets, team_secrets = _extrahiere_passwort_regeln(toml_data)

    if "Admin" in cloud_pws and _pruefe_passwort_eintrag(pw, cloud_pws["Admin"]):
        return alle_mannschaften, "Admin"
    if any(hmac.compare_digest(pw, adm_pw) for adm_pw in admin_secrets):
        return alle_mannschaften, "Admin"

    for m_name in alle_mannschaften:
        if m_name in cloud_pws:
            if _pruefe_passwort_eintrag(pw, cloud_pws[m_name]):
                return [m_name], m_name
        else:
            sec_pw = team_secrets.get(m_name, "")
            if sec_pw and hmac.compare_digest(pw, sec_pw):
                return [m_name], m_name

    return None, None


def _abmelden() -> None:
    keys_zum_loeschen = [
        key for key in st.session_state.keys()
        if key not in LOGIN_SCHUTZ_KEYS
    ]
    for key in keys_zum_loeschen:
        del st.session_state[key]
    st.rerun()


def _pruefe_einstiegs_passwort(
    toml_data: Optional[dict] = None,
    toml_quelle: Optional[str] = None,
) -> bool:
    alle_mannschaften = list(DATEINAMEN_MANNSCHAFTEN.keys())
    admin_pws, team_pws = _extrahiere_passwort_regeln(toml_data)
    cloud_pws = _lade_cloud_passwoerter(toml_data, toml_quelle)
    hat_pw_schutz = bool(admin_pws or team_pws or cloud_pws)

    if IS_LOCAL:
        st.session_state["passwort_korrekt"] = True
        st.session_state["erlaubte_mannschaften"] = alle_mannschaften
        st.session_state["login_rolle"] = "Admin (Lokal)"
        st.session_state["auth_freigegeben_teams"] = set(alle_mannschaften)
        st.session_state["auth_status_text"] = "Admin-Zugriff (Lokal – alle Mannschaften)"
        return True

    if not hat_pw_schutz:
        st.session_state["passwort_korrekt"] = True
        st.session_state["erlaubte_mannschaften"] = alle_mannschaften
        st.session_state["login_rolle"] = "Admin (Ohne Passwort)"
        st.session_state["auth_freigegeben_teams"] = set(alle_mannschaften)
        st.session_state["auth_status_text"] = "Kein Passwort in secrets.toml hinterlegt"
        return True

    if st.session_state.get("passwort_korrekt", False) and st.session_state.get("erlaubte_mannschaften"):
        return True

    st.session_state.setdefault("login_fehlversuche", 0)
    st.session_state.setdefault("login_sperre_bis", 0.0)
    st.session_state.setdefault("login_sperre_stufe", 0)
    st.session_state.setdefault("login_pw_feld_nr", 0)

    st.title("🔒 Pétanque Liga – Spieltagsauswertung")
    st.markdown("Bitte geben Sie Ihr Mannschafts- oder Admin-Passwort ein, um das Auswertungstool zu starten.")

    jetzt = time.monotonic()
    sperre_bis = float(st.session_state.get("login_sperre_bis", 0.0))
    ist_gesperrt = jetzt < sperre_bis

    if ist_gesperrt:
        rest_sek = int(sperre_bis - jetzt) + 1
        minuten, sekunden = divmod(rest_sek, 60)
        st.error(
            f"🚫 Zu viele Fehlversuche. Der Login ist aktuell für "
            f"{minuten} Min. {sekunden:02d} Sek. gesperrt."
        )
    elif sperre_bis > 0.0:
        st.session_state["login_sperre_bis"] = 0.0

    pw_feld_key = f"login_pw_input_{st.session_state['login_pw_feld_nr']}"
    eingabe = st.text_input(
        "Passwort",
        type="password",
        key=pw_feld_key,
        disabled=ist_gesperrt,
    )

    if st.button("Anmelden", type="primary", disabled=ist_gesperrt):
        jetzt_klick = time.monotonic()
        sperre_bis_klick = float(st.session_state.get("login_sperre_bis", 0.0))
        if jetzt_klick < sperre_bis_klick:
            rest_sek = int(sperre_bis_klick - jetzt_klick) + 1
            minuten, sekunden = divmod(rest_sek, 60)
            st.error(
                f"🚫 Zu viele Fehlversuche. Der Login ist aktuell für "
                f"{minuten} Min. {sekunden:02d} Sek. gesperrt."
            )
            return False

        erlaubte, rolle = _ermittle_erlaubte_mannschaften(eingabe, toml_data, toml_quelle)
        if erlaubte and rolle:
            st.session_state["login_fehlversuche"] = 0
            st.session_state["login_sperre_bis"] = 0.0
            st.session_state["login_sperre_stufe"] = 0
            st.session_state["login_pw_feld_nr"] = int(st.session_state.get("login_pw_feld_nr", 0)) + 1
            st.session_state["passwort_korrekt"] = True
            st.session_state["erlaubte_mannschaften"] = erlaubte
            st.session_state["login_rolle"] = rolle
            st.session_state["auth_freigegeben_teams"] = set(erlaubte)
            if rolle == "Admin":
                st.session_state["auth_status_text"] = "Admin-Zugriff (alle Mannschaften)"
            else:
                st.session_state["auth_status_text"] = f"Mannschaftszugriff: {rolle}"
            st.rerun()

        fehlversuche = int(st.session_state.get("login_fehlversuche", 0)) + 1
        st.session_state["login_fehlversuche"] = fehlversuche
        st.session_state["login_pw_feld_nr"] = int(st.session_state.get("login_pw_feld_nr", 0)) + 1

        if fehlversuche >= LOGIN_MAX_FEHLVERSUCHE:
            stufe = fehlversuche - LOGIN_MAX_FEHLVERSUCHE
            sperrdauer = _berechne_sperrdauer_sekunden(stufe)
            st.session_state["login_sperre_stufe"] = stufe
            st.session_state["login_sperre_bis"] = jetzt_klick + sperrdauer
            minuten = sperrdauer // 60
            st.error(
                f"❌ Falsches Passwort ({fehlversuche}. Fehlversuch). "
                f"Login für {minuten} Minuten gesperrt."
            )
        else:
            verbleibend = LOGIN_MAX_FEHLVERSUCHE - fehlversuche
            st.warning(
                f"❌ Falsches Passwort ({fehlversuche}. Fehlversuch). "
                f"Noch {verbleibend} Versuch(e) bis zur 2-Minuten-Sperre."
            )

    return False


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
) -> Tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    if df.empty:
        return pd.DataFrame(), pd.DataFrame(), pd.DataFrame(), pd.DataFrame(), pd.DataFrame()

    work = df.copy()
    if spielart_filter and spielart_filter != "Alle":
        work = work[work["Spielart"] == spielart_filter]
    if jahr_filter is not None:
        work = work[work["Datum"].str.startswith(f"{jahr_filter:04d}-")]

    if work.empty:
        return pd.DataFrame(), pd.DataFrame(), pd.DataFrame(), pd.DataFrame(), pd.DataFrame()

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

    # Formkurve / Zeitverlauf (auf Basis der Begegnungen chronologisch je Mannschaft)
    df_formkurve = pd.DataFrame()
    if not df_begegnungen.empty:
        fk = df_begegnungen.sort_values(
            by=["Mannschaft", "Datum", "Begegnung"],
            ascending=[True, True, True],
        ).copy()
        fk["Partien_Gewertet"] = fk["Spiele_Gew"] + fk["Spiele_Verl"]
        fk["Siegquote_%"] = np.where(
            fk["Partien_Gewertet"] > 0,
            np.round((fk["Spiele_Gew"] / fk["Partien_Gewertet"]) * 100.0, 1),
            0.0,
        )
        fk["Kum_Siege"] = fk.groupby("Mannschaft")["Spiele_Gew"].cumsum()
        fk["Kum_Niederlagen"] = fk.groupby("Mannschaft")["Spiele_Verl"].cumsum()
        fk["Kum_Punkte_Diff"] = fk.groupby("Mannschaft")["Punkte_Diff"].cumsum()
        fk["Spieltag_Label"] = fk["Datum"].astype(str) + " (B" + fk["Begegnung"].astype(str) + ")"
        df_formkurve = fk[
            [
                "Mannschaft",
                "Datum",
                "Begegnung",
                "Spieltag_Label",
                "Spielart",
                "Gegner",
                "Partien_Gewertet",
                "Spiele_Gew",
                "Spiele_Verl",
                "Siegquote_%",
                "Punkte_Eigen",
                "Punkte_Gegner",
                "Punkte_Diff",
                "Kum_Siege",
                "Kum_Niederlagen",
                "Kum_Punkte_Diff",
            ]
        ].reset_index(drop=True)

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
    kombi_stats: Dict[Tuple[str, str, Tuple[str, ...]], Dict[str, object]] = {}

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
        gewertet = pe is not None and pg is not None
        gewonnen = 1 if (gewertet and pe > pg) else 0
        verloren = 1 if (gewertet and pg > pe) else 0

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

        # Zusammenspiel / Duos & Trios (nur benannte Spieler, inkl. Einwechsel-Formation)
        aktive_spieler = list(start_spieler)
        if ein_name and ein_name != ANONYM_PLATZHALTER:
            if aus_name and aus_name in aktive_spieler:
                aktive_spieler = [ein_name if s == aus_name else s for s in aktive_spieler]
            elif ein_name not in aktive_spieler:
                aktive_spieler.append(ein_name)

        eindeutige_spieler = tuple(sorted(set(aktive_spieler)))
        fmt_label = "Triplette" if is_t else ("Doublette" if is_d else "Sonstiges")
        erforderliche_groesse = 3 if is_t else (2 if is_d else 2)

        if len(eindeutige_spieler) >= erforderliche_groesse and fmt_label in {"Doublette", "Triplette"}:
            k_key = (m_name, fmt_label, eindeutige_spieler)
            if k_key not in kombi_stats:
                kombi_stats[k_key] = {
                    "Mannschaft": m_name,
                    "Format": fmt_label,
                    "Formation": " + ".join(eindeutige_spieler),
                    "Einsaetze": 0,
                    "Partien_Gewertet": 0,
                    "Siege": 0,
                    "Niederlagen": 0,
                    "Punkte_Eigen": 0,
                    "Punkte_Gegner": 0,
                }
            k_entry = kombi_stats[k_key]
            k_entry["Einsaetze"] = int(k_entry["Einsaetze"]) + 1
            if gewertet and pe is not None and pg is not None:
                k_entry["Partien_Gewertet"] = int(k_entry["Partien_Gewertet"]) + 1
                k_entry["Siege"] = int(k_entry["Siege"]) + gewonnen
                k_entry["Niederlagen"] = int(k_entry["Niederlagen"]) + verloren
                k_entry["Punkte_Eigen"] = int(k_entry["Punkte_Eigen"]) + pe
                k_entry["Punkte_Gegner"] = int(k_entry["Punkte_Gegner"]) + pg

    df_spieler = pd.DataFrame(list(spieler_stats.values()))
    if not df_spieler.empty:
        df_spieler = df_spieler.sort_values(
            by=["Mannschaft", "Einsaetze", "Team_Siege", "Spieler"],
            ascending=[True, False, False, True],
        ).reset_index(drop=True)

    df_zusammenspiel = pd.DataFrame(list(kombi_stats.values()))
    if not df_zusammenspiel.empty:
        df_zusammenspiel["Siegquote_%"] = np.where(
            df_zusammenspiel["Partien_Gewertet"] > 0,
            np.round((df_zusammenspiel["Siege"] / df_zusammenspiel["Partien_Gewertet"]) * 100.0, 1),
            0.0,
        )
        df_zusammenspiel["Punkte_Diff"] = df_zusammenspiel["Punkte_Eigen"] - df_zusammenspiel["Punkte_Gegner"]
        df_zusammenspiel = df_zusammenspiel[
            [
                "Mannschaft",
                "Format",
                "Formation",
                "Einsaetze",
                "Partien_Gewertet",
                "Siege",
                "Niederlagen",
                "Siegquote_%",
                "Punkte_Eigen",
                "Punkte_Gegner",
                "Punkte_Diff",
            ]
        ].sort_values(
            by=["Mannschaft", "Format", "Einsaetze", "Siege", "Punkte_Diff", "Formation"],
            ascending=[True, True, False, False, False, True],
        ).reset_index(drop=True)

    return df_begegnungen, df_formate, df_spieler, df_formkurve, df_zusammenspiel


def _erstelle_excel_bytes(
    df_beg: pd.DataFrame,
    df_fmt: pd.DataFrame,
    df_sp: pd.DataFrame,
    df_fk: pd.DataFrame,
    df_zus: pd.DataFrame,
) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df_beg.to_excel(writer, sheet_name="Begegnungen", index=False)
        df_fmt.to_excel(writer, sheet_name="Formate", index=False)
        df_sp.to_excel(writer, sheet_name="Spieler", index=False)
        df_fk.to_excel(writer, sheet_name="Formkurve", index=False)
        df_zus.to_excel(writer, sheet_name="Zusammenspiel", index=False)
    buf.seek(0)
    return buf.getvalue()


def run_webapp() -> None:
    st.set_page_config(page_title="Pétanque Liga – Spieltagsauswertung", layout="wide")

    toml_data, toml_quelle = _lade_toml_daten()
    if not _pruefe_einstiegs_passwort(toml_data, toml_quelle):
        st.stop()

    st.title("Pétanque Liga – Spieltagsauswertung")

    erlaubte_mannschaften = [
        m for m in st.session_state.get("erlaubte_mannschaften", [])
        if m in DATEINAMEN_MANNSCHAFTEN
    ]
    if not erlaubte_mannschaften:
        _abmelden()

    aktuelle_rolle = st.session_state.get("login_rolle", "")
    ist_admin_modus = aktuelle_rolle in {"Admin", "Admin (Lokal)"}
    cloud_pws_aktuell = _lade_cloud_passwoerter(toml_data, toml_quelle)

    with st.sidebar:
        st.header("Zugang & Filter")
        if st.session_state.get("auth_status_text"):
            st.success(st.session_state["auth_status_text"])

        if len(erlaubte_mannschaften) == 1:
            gewaehlte_mannschaften = list(erlaubte_mannschaften)
        else:
            gewaehlte_mannschaften = st.multiselect(
                "Mannschaften",
                options=erlaubte_mannschaften,
                default=erlaubte_mannschaften,
            )

        with st.expander("📂 Datenquelle & Ordner", expanded=False):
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

        st.divider()

        st.markdown("**Filter**")
        with st.expander("Spielart & Jahr", expanded=False):
            spielart_wahl = st.selectbox("Spielart", options=["Alle"] + SPIELART_OPTIONEN, index=0)
            jahr_text = st.text_input("Jahr (optional, z. B. 2026)", value="")
            jahr_filter: Optional[int] = int(jahr_text.strip()) if jahr_text.strip().isdigit() else None

        st.divider()

        with st.expander("🔑 Einstiegspasswort ändern", expanded=bool(st.session_state.get("pw_ausw_feedback"))):
            st.caption(f"Eigene Passwortdatei: `{PASSWORT_DATEINAME_HIDRIVE}`")
            if ist_admin_modus:
                ziel_optionen = ["Admin"] + list(DATEINAMEN_MANNSCHAFTEN.keys())
                ziel_rolle = st.selectbox(
                    "Zugang auswählen",
                    options=ziel_optionen,
                    index=0,
                    key="pw_ausw_ziel_rolle",
                )
                st.caption("Hinweis: Das Admin-Passwort aus den Streamlit Secrets bleibt zusätzlich als Notfall-Zugang aktiv.")
            else:
                ziel_rolle = aktuelle_rolle if aktuelle_rolle in DATEINAMEN_MANNSCHAFTEN else erlaubte_mannschaften[0]
                st.caption(f"Passwort ändern für: **{ziel_rolle}**")

            braucht_altes_pw = not (ist_admin_modus and ziel_rolle != "Admin")
            if braucht_altes_pw:
                altes_pw = st.text_input("Aktuelles Passwort", type="password", key="pw_ausw_alt")
            else:
                altes_pw = ""

            neues_pw_1 = st.text_input("Neues Passwort (mind. 6 Zeichen)", type="password", key="pw_ausw_neu_1")
            neues_pw_2 = st.text_input("Neues Passwort wiederholen", type="password", key="pw_ausw_neu_2")

            if st.button(
                "💾 Neues Passwort speichern",
                width="stretch",
                help=f"Speichert das neue Passwort verschlüsselt in '{PASSWORT_DATEINAME_HIDRIVE}' auf IONOS HiDrive.",
                key="btn_ausw_save_pw",
            ):
                pw1_val = str(st.session_state.get("pw_ausw_neu_1", neues_pw_1) or "")
                pw2_val = str(st.session_state.get("pw_ausw_neu_2", neues_pw_2) or "")
                alt_val = str(st.session_state.get("pw_ausw_alt", altes_pw) or "") if braucht_altes_pw else ""

                if braucht_altes_pw and not _pruefe_zugang_fuer_rolle(ziel_rolle, alt_val, toml_data, toml_quelle):
                    st.session_state["pw_ausw_feedback"] = ("error", "❌ Das aktuelle Passwort ist nicht korrekt.")
                elif len(pw1_val.strip()) < 6:
                    st.session_state["pw_ausw_feedback"] = (
                        "error",
                        f"❌ Das neue Passwort muss mindestens 6 Zeichen lang sein "
                        f"(erkannt: {len(pw1_val)} Zeichen / {len(pw1_val.strip())} ohne Leerzeichen).",
                    )
                elif pw1_val != pw2_val:
                    st.session_state["pw_ausw_feedback"] = ("error", "❌ Die beiden neuen Passwörter stimmen nicht überein.")
                else:
                    daten_neu = dict(cloud_pws_aktuell)
                    daten_neu[ziel_rolle] = _erstelle_passwort_eintrag(pw1_val.strip())
                    ok_pw, msg_pw = _speichere_cloud_passwoerter(daten_neu, toml_data, toml_quelle)
                    if ok_pw:
                        for k in ["pw_ausw_alt", "pw_ausw_neu_1", "pw_ausw_neu_2"]:
                            st.session_state.pop(k, None)
                        st.session_state["pw_ausw_feedback"] = ("success", f"✅ {msg_pw}")
                        st.rerun()
                    else:
                        st.session_state["pw_ausw_feedback"] = ("error", f"❌ {msg_pw}")

            if ist_admin_modus and ziel_rolle in cloud_pws_aktuell:
                if st.button(
                    "↩️ Auf Secrets-Standard zurücksetzen",
                    width="stretch",
                    help="Entfernt das überschriebene Cloud-Passwort und nutzt wieder den Wert aus den Streamlit Secrets.",
                    key="btn_ausw_reset_pw",
                ):
                    daten_reset = dict(cloud_pws_aktuell)
                    daten_reset.pop(ziel_rolle, None)
                    ok_rst, msg_rst = _speichere_cloud_passwoerter(daten_reset, toml_data, toml_quelle)
                    if ok_rst:
                        st.session_state["pw_ausw_feedback"] = (
                            "success",
                            f"✅ {ziel_rolle} auf Standard-Passwort aus Secrets zurückgesetzt.",
                        )
                        st.rerun()
                    else:
                        st.session_state["pw_ausw_feedback"] = ("error", f"❌ {msg_rst}")

            fb = st.session_state.pop("pw_ausw_feedback", None)
            if isinstance(fb, tuple) and len(fb) == 2:
                kind, text = fb
                if kind == "success":
                    st.success(text)
                else:
                    st.error(text)

        if not IS_LOCAL:
            if st.button("🚪 Abmelden", width="stretch", key="btn_ausw_logout"):
                _abmelden()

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
    df_beg, df_fmt, df_sp, df_fk, df_zus = auswerten_spieltage(
        df_gesamt,
        spielart_filter=spielart_wahl,
        jahr_filter=jahr_filter,
    )

    if df_beg.empty and df_fmt.empty and df_sp.empty:
        st.info("Für die gewählten Filter (Spielart / Jahr) liegen keine Daten vor.")
        return

    tab1, tab2, tab3, tab4, tab5 = st.tabs([
        "Begegnungen",
        "Formatvergleich",
        "Spielerstatistik",
        "Formkurve / Zeitverlauf",
        "Zusammenspiel / Duos",
    ])

    with tab1:
        st.subheader("Begegnungsübersicht")
        st.dataframe(df_beg, width="stretch", hide_index=True)

    with tab2:
        st.subheader("Formatvergleich (Triplette vs. Doublette)")
        st.dataframe(df_fmt, width="stretch", hide_index=True)

    with tab3:
        st.subheader("Spielerstatistik")
        st.dataframe(df_sp, width="stretch", hide_index=True)

    with tab4:
        st.subheader("Formkurve & Spieltagsverlauf")
        if df_fk.empty:
            st.info("Keine Verlaufsdaten für die gewählte Auswahl vorhanden.")
        else:
            col_c1, col_c2 = st.columns(2)
            with col_c1:
                st.markdown("**Siegquote (%) je Begegnung**")
                piv_quote = df_fk.pivot_table(
                    index="Spieltag_Label",
                    columns="Mannschaft",
                    values="Siegquote_%",
                    aggfunc="mean",
                )
                st.line_chart(piv_quote)
            with col_c2:
                st.markdown("**Kumulierte Punktedifferenz**")
                piv_diff = df_fk.pivot_table(
                    index="Spieltag_Label",
                    columns="Mannschaft",
                    values="Kum_Punkte_Diff",
                    aggfunc="last",
                )
                st.line_chart(piv_diff)

            st.dataframe(
                df_fk.drop(columns=["Spieltag_Label"]),
                width="stretch",
                hide_index=True,
            )

    with tab5:
        st.subheader("Zusammenspiel (Doublette-Duos & Triplette-Blöcke)")
        if df_zus.empty:
            st.info("Keine vollständigen Doublette- oder Triplette-Formationen mit benannten Spielern vorhanden.")
        else:
            fmt_filter_zus = st.radio(
                "Format filtern",
                options=["Alle", "Doublette", "Triplette"],
                horizontal=True,
                key="zusammenspiel_fmt_filter",
            )
            df_zus_anzeige = (
                df_zus if fmt_filter_zus == "Alle" else df_zus[df_zus["Format"] == fmt_filter_zus]
            )
            st.dataframe(df_zus_anzeige, width="stretch", hide_index=True)

    excel_bytes = _erstelle_excel_bytes(df_beg, df_fmt, df_sp, df_fk, df_zus)
    dateiname_export = f"Spieltage_Auswertung_{datetime.now().strftime('%Y-%m-%d_%H-%M')}.xlsx"
    st.download_button(
        label="Auswertung als Excel (.xlsx) herunterladen",
        data=excel_bytes,
        file_name=dateiname_export,
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    )


if __name__ == "__main__":
    run_webapp()