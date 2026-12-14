import argparse
import io
import os
import re
import urllib.parse
from datetime import datetime
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import numpy as np
import pandas as pd
import requests
from requests.auth import HTTPBasicAuth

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


def _lade_hidrive_config_aus_secrets_oder_env() -> Tuple[Optional[Dict[str, str]], Optional[str]]:
    user = os.environ.get("HIDRIVE_USER", "").strip()
    password = os.environ.get("HIDRIVE_PASSWORD", "")
    base_url = os.environ.get("HIDRIVE_BASE_URL", "").strip().rstrip("/")
    quelle_info = "Umgebungsvariablen" if (user and password and base_url) else None

    if not (user and password and base_url):
        kandidaten = [
            Path.cwd() / ".streamlit" / "secrets.toml",
            Path(__file__).resolve().parent / ".streamlit" / "secrets.toml",
            Path.home() / ".streamlit" / "secrets.toml",
        ]
        # Doppelte Pfade bereinigen, Reihenfolge erhalten
        gesehen = set()
        eindeutige_kandidaten = []
        for p in kandidaten:
            rp = str(p.resolve()) if p.exists() else str(p)
            if rp not in gesehen:
                gesehen.add(rp)
                eindeutige_kandidaten.append(p)

        for pfad in eindeutige_kandidaten:
            if pfad.exists():
                try:
                    import tomllib

                    data = tomllib.loads(pfad.read_text(encoding="utf-8"))
                    hd = data.get("hidrive", {})
                    if not isinstance(hd, dict):
                        continue
                    user = user or str(hd.get("user", "")).strip()
                    password = password or str(hd.get("password", ""))
                    raw_url = hd.get("base_url") or hd.get("url") or hd.get("webdav_url") or ""
                    base_url = base_url or str(raw_url).strip().rstrip("/")
                    if user and password and base_url:
                        quelle_info = str(pfad)
                        break
                except Exception as exc:
                    print(f"[Warnung] Konnte secrets.toml '{pfad}' nicht lesen: {exc}")

    if user and password and base_url:
        return {"user": user, "password": password, "base_url": base_url}, quelle_info
    return None, None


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


def main() -> None:
    parser = argparse.ArgumentParser(description="Auswertung historischer Spieltage aus den Liga-XLS-Dateien.")
    parser.add_argument(
        "--quelle",
        choices=["auto", "hidrive", "local"],
        default="auto",
        help="Datenquelle: 'auto' (HiDrive mit lokalem Fallback), 'hidrive' oder 'local'.",
    )
    parser.add_argument(
        "--mannschaften",
        nargs="+",
        choices=list(DATEINAMEN_MANNSCHAFTEN.keys()),
        default=list(DATEINAMEN_MANNSCHAFTEN.keys()),
        help="Ein oder mehrere Mannschaften auswählen.",
    )
    parser.add_argument(
        "--spielart",
        choices=["Alle"] + SPIELART_OPTIONEN,
        default="Liga",
        help="Nach Spielart filtern (Standard: Liga).",
    )
    parser.add_argument("--jahr", type=int, default=None, help="Optionales Kalenderjahr (z. B. 2026).")
    parser.add_argument(
        "--downloads-dir",
        type=Path,
        default=Path.home() / "Downloads",
        help="Pfad zum lokalen Downloads-Ordner.",
    )
    parser.add_argument(
        "--output",
        type=Path,
        default=None,
        help="Zielpfad für den Excel-Auswertungsbericht (.xlsx).",
    )
    args = parser.parse_args()

    hidrive_cfg: Optional[Dict[str, str]] = None
    secrets_quelle: Optional[str] = None
    if args.quelle in {"auto", "hidrive"}:
        hidrive_cfg, secrets_quelle = _lade_hidrive_config_aus_secrets_oder_env()
        if secrets_quelle:
            print(f"[Info] HiDrive-Konfiguration geladen aus: {secrets_quelle}")
        else:
            print("[Info] Keine vollständige HiDrive-Konfiguration ([hidrive] mit user, password, base_url) gefunden.")

    gesammelte_dfs: List[pd.DataFrame] = []

    for m_name in args.mannschaften:
        df_m, src_used, hinweise = _lade_spieltage_aus_quelle(m_name, args.quelle, args.downloads_dir, hidrive_cfg)
        print(f"[{m_name}] Quelle: {src_used} | Zeilen eingelesen: {len(df_m)}")
        for h in hinweise:
            print(f"   -> {h}")
        if not df_m.empty:
            gesammelte_dfs.append(df_m)

    if not gesammelte_dfs:
        print("Keine Spieltagsdaten gefunden.")
        return

    df_gesamt = pd.concat(gesammelte_dfs, ignore_index=True)
    df_beg, df_fmt, df_sp = auswerten_spieltage(df_gesamt, spielart_filter=args.spielart, jahr_filter=args.jahr)

    print("\n=== BEGEGNUNGSÜBERSICHT ===")
    print(df_beg.to_string(index=False) if not df_beg.empty else "Keine Daten.")

    print("\n=== FORMATVERGLEICH (TRIPLETTE VS. DOUBLETTE) ===")
    print(df_fmt.to_string(index=False) if not df_fmt.empty else "Keine Daten.")

    print("\n=== SPIELERSTATISTIK ===")
    print(df_sp.to_string(index=False) if not df_sp.empty else "Keine Daten.")

    out_path = args.output or (
        args.downloads_dir / f"Spieltage_Auswertung_{datetime.now().strftime('%Y-%m-%d_%H-%M')}.xlsx"
    )
    out_path.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        df_beg.to_excel(writer, sheet_name="Begegnungen", index=False)
        df_fmt.to_excel(writer, sheet_name="Formate", index=False)
        df_sp.to_excel(writer, sheet_name="Spieler", index=False)
    print(f"\nExcel-Auswertung gespeichert unter: {out_path}")


if __name__ == "__main__":
    main()
