from __future__ import annotations

import datetime as dt
import re
import shutil
import unicodedata
from dataclasses import dataclass
from pathlib import Path
from typing import Callable

import numpy as np
import pandas as pd


OE_MAP = {
    "NE 301": "100000000000000301",
    "SARL 201": "100000000000000201",
    "SA 101": "100000000000000101",
}

TRANSFER_TARGET_OE_VALUE = "100000000000000101"
ALLOWED_TARGET_CODES = {"11000", "11100", "11200", "14000", "14100", "14200"}
CODE_61010 = "61010"

DATE_COL_CANDIDATES = ["Date Début", "Date", "Jour", "Date de prestation"]
COLLAB_COL_CANDIDATES = ["No collaborateur", "Collaborateur", "ID collaborateur"]
COLLAB_NAME_COL_CANDIDATES = [
    "Nom collaborateur",
    "Nom du collaborateur",
    "Collaborateur nom",
    "Nom Collaborateur",
    "Collaborateur name",
    "Collaborator name",
    "Nom",
    "Name",
    "Mitarbeiter",
    "Mitarbeiter Name",
    "Collaborateur",
]
DUREE_COL_CANDIDATES = ["Durée", "Duree", "Durée (min)", "Durée (minutes)"]
CODE_COL_CANDIDATES = ["N° Prestation", "No prestation", "Code prestation", "Prestation", "Code"]
CLIENT_COL_CANDIDATES = ["N° du client", "No client", "ID client", "Client", "KD-Nr", "KD_Nr"]
CLIENT_NAME_COL_CANDIDATES = [
    "Nom client",
    "Nom du client",
    "Client nom",
    "Nom Client",
    "Client name",
    "Klient Name",
    "Kunde Name",
    "Patient Name",
    "Nom",
    "Name",
    "Client",
]
TIME_COL_START = "Début"
TIME_COL_END = "Fin"


@dataclass(frozen=True)
class RunConfig:
    entite_oe: str
    export_root_name: str
    apply_15min_adjustment: bool
    enable_whitelist_transfer: bool
    prestation_whitelist_str: str
    source_client_map_col: str = ""
    target_client_map_col: str = ""
    source_collab_map_col: str = ""
    target_collab_map_col: str = ""

    @property
    def oe_value(self) -> str:
        return OE_MAP[self.entite_oe]

    @property
    def prestation_whitelist(self) -> set[str]:
        if not self.enable_whitelist_transfer:
            return set()
        return {norm_code(x) for x in self.prestation_whitelist_str.split(",") if norm_code(x)}


@dataclass
class RunResult:
    output_dir: Path
    zip_path: Path
    adjusted_path: Path
    raw_preview: pd.DataFrame
    adjusted_preview: pd.DataFrame
    dashboard: pd.DataFrame
    overlaps: pd.DataFrame
    mapping_issues: pd.DataFrame
    unique_mapping_issues: pd.DataFrame
    folder_audit: pd.DataFrame
    files: list[Path]
    messages: list[str]


def run_rda_workflow(
    raw_file: Path,
    mapping_file: Path | None,
    output_base: Path,
    config: RunConfig,
    progress: Callable[[str], None] | None = None,
) -> RunResult:
    messages: list[str] = []

    def log(message: str) -> None:
        messages.append(message)
        if progress:
            progress(message)

    if config.enable_whitelist_transfer and mapping_file is None:
        raise ValueError("Un fichier de mapping est requis lorsque le transfert whitelisté est activé.")

    log("Chargement du fichier RDA brut")
    raw_df = load_table(raw_file)
    date_col = pick_col(raw_df, DATE_COL_CANDIDATES)
    if date_col is None:
        raise ValueError(f"Impossible de trouver une colonne de date. Colonnes essayées : {DATE_COL_CANDIDATES}")

    output_dir = make_output_dir(output_base, raw_df, date_col, config.export_root_name)
    adjusted_path = output_dir / f"{raw_file.stem}_61010_adjusted_no_overlap{raw_file.suffix}"

    log("Application de l'ajustement 61010 et séparation de la whitelist")
    adjusted_df, whitelist_df, meta = adjust_61010(raw_df, config)
    save_table(adjusted_df, adjusted_path)

    log("Vérification des chevauchements")
    overlaps_df = find_overlaps(adjusted_df)

    log("Création du classeur des différences")
    diff_path = output_dir / "RDA_StartEnd_Differences_RAW_vs_ADJ.xlsx"
    differences_df = build_start_end_differences(meta["main_raw_df"], adjusted_df)
    write_excel(diff_path, {"Différences": differences_df})

    log("Création du package d'export Nexus")
    export_nexus(adjusted_df, output_dir, config.oe_value)
    write_prestation_map(adjusted_df, output_dir / "HAS_map_main.csv")

    mapping_issues = pd.DataFrame()
    if config.enable_whitelist_transfer:
        log("Création du package de transfert whitelisté 201 -> 101")
        mapping_issues = export_whitelist_transfer(whitelist_df, mapping_file, output_dir, config)
    else:
        log("Transfert whitelisté désactivé")

    log("Création du tableau de bord")
    unique_mapping_issues = build_unique_mapping_issues(mapping_issues)
    dashboard_df = build_dashboard(meta["main_raw_df"], adjusted_df, overlaps_df, mapping_issues)
    dashboard_sheets = {"Tableau_de_bord": dashboard_df, "Chevauchements": overlaps_df}
    if not unique_mapping_issues.empty:
        dashboard_sheets["IDs_Uniques_Non_Mappés"] = unique_mapping_issues
        dashboard_sheets["Lignes_Mapping_Non_Trouvées"] = mapping_issues
    write_excel(output_dir / "Dashboard_Récap.xlsx", dashboard_sheets)

    log("Création du résumé collaborateurs/clients")
    write_collaborator_client_summary(adjusted_df, output_dir / "Collaborator_Client_Summary.xlsx")

    log("Exécution de l'audit final du dossier")
    folder_audit = audit_output_folders(output_dir, include_whitelist=config.enable_whitelist_transfer)
    write_excel(output_dir / "Final_Audit.xlsx", {"Audit_Dossier": folder_audit})

    log("Création du fichier ZIP à télécharger")
    zip_path = shutil.make_archive(str(output_dir), "zip", output_dir)
    files = sorted([p for p in output_dir.rglob("*") if p.is_file()])

    return RunResult(
        output_dir=output_dir,
        zip_path=Path(zip_path),
        adjusted_path=adjusted_path,
        raw_preview=raw_df.head(20),
        adjusted_preview=adjusted_df.head(20),
        dashboard=dashboard_df,
        overlaps=overlaps_df,
        mapping_issues=mapping_issues,
        unique_mapping_issues=unique_mapping_issues,
        folder_audit=folder_audit,
        files=files,
        messages=messages,
    )


def load_table(path: Path) -> pd.DataFrame:
    ext = path.suffix.lower()
    if ext == ".xlsx":
        return pd.read_excel(path)
    if ext == ".csv":
        return pd.read_csv(path)
    raise ValueError(f"Type de fichier non pris en charge : {ext}. Utilisez un fichier .xlsx ou .csv.")


def save_table(df: pd.DataFrame, path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    if path.suffix.lower() == ".xlsx":
        df.to_excel(path, index=False)
    else:
        df.to_csv(path, index=False)


def write_excel(path: Path, sheets: dict[str, pd.DataFrame]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        for name, df in sheets.items():
            df.to_excel(writer, sheet_name=name[:31], index=False)


def pick_col(df: pd.DataFrame, candidates: list[str]) -> str | None:
    return next((c for c in candidates if c in df.columns), None)


def make_output_dir(output_base: Path, raw_df: pd.DataFrame, date_col: str, export_root_name: str) -> Path:
    output_base.mkdir(parents=True, exist_ok=True)
    date_series = pd.to_datetime(raw_df[date_col], dayfirst=True, errors="coerce").dropna()
    if date_series.empty:
        folder_name = "RDA-output"
    else:
        first = date_series.iloc[0]
        folder_name = f"RDA-{int(first.month):02d}{int(first.year)}"
    if export_root_name.strip():
        folder_name = safe_folder_name(export_root_name.strip())

    candidate = output_base / folder_name
    if not candidate.exists():
        candidate.mkdir(parents=True)
        return candidate

    stamp = dt.datetime.now().strftime("%Y%m%d_%H%M%S")
    candidate = output_base / f"{folder_name}_{stamp}"
    candidate.mkdir(parents=True)
    return candidate


def norm_code(x) -> str:
    if pd.isna(x):
        return ""
    if isinstance(x, (int, np.integer)):
        return str(int(x))
    if isinstance(x, (float, np.floating)):
        if np.isfinite(x) and abs(x - round(x)) < 1e-9:
            return str(int(round(x)))
        s = str(x).strip()
    else:
        s = str(x).strip()
    if s.endswith(".0") and s[:-2].isdigit():
        s = s[:-2]
    if s.isdigit():
        return s
    runs = re.findall(r"\d+", s)
    return sorted(runs, key=len, reverse=True)[0] if runs else s


def to_min(t):
    if pd.isna(t):
        return np.nan
    if isinstance(t, pd.Timestamp):
        return int(t.hour) * 60 + int(t.minute)
    if isinstance(t, dt.time):
        return int(t.hour) * 60 + int(t.minute)
    if isinstance(t, (float, int)) and not isinstance(t, bool):
        x = float(t)
        if 0 <= x < 1.0:
            return int(round(x * 24 * 60)) % (24 * 60)
        if 0 <= x < 24 * 60 and abs(x - round(x)) < 1e-9:
            return int(round(x))
        if 0 <= x < 24:
            return int(round(x * 60))
    s = str(t).strip()
    parsed = pd.to_datetime(s, dayfirst=True, errors="coerce")
    if not pd.isna(parsed):
        return int(parsed.hour) * 60 + int(parsed.minute)
    tok = s.split()[-1]
    parts = tok.split(":")
    if len(parts) >= 2 and parts[0].lstrip("+-").isdigit() and parts[1].isdigit():
        return int(parts[0]) * 60 + int(parts[1])
    return np.nan


def end_abs_min(end_min, start_min):
    if pd.isna(end_min) or pd.isna(start_min):
        return np.nan
    e = int(end_min)
    s = int(start_min)
    return e if e >= s else e + 1440


def diff_with_midnight_wrap(end_min, start_min):
    if pd.isna(end_min) or pd.isna(start_min):
        return np.nan
    d = int(end_min) - int(start_min)
    return d if d >= 0 else d + 1440


def minutes_to_hhmmss_mod(m_abs) -> str:
    if pd.isna(m_abs):
        return np.nan
    m = int(m_abs) % 1440
    return f"{m // 60:02d}:{m % 60:02d}:00"


def adjust_61010(raw_df: pd.DataFrame, config: RunConfig) -> tuple[pd.DataFrame, pd.DataFrame, dict[str, pd.DataFrame]]:
    df = raw_df.copy()
    for col in (TIME_COL_START, TIME_COL_END):
        if col not in df.columns:
            raise KeyError(f"Colonne horaire requise manquante : {col!r}")

    code_col = pick_col(df, CODE_COL_CANDIDATES)
    date_col = pick_col(df, DATE_COL_CANDIDATES)
    collab_col = pick_col(df, COLLAB_COL_CANDIDATES)
    duree_col = pick_col(df, DUREE_COL_CANDIDATES)
    if code_col is None or date_col is None or collab_col is None or duree_col is None:
        raise ValueError(
            "Colonnes requises manquantes. "
            f"Trouvé : code={code_col}, date={date_col}, collaborateur={collab_col}, durée={duree_col}"
        )

    df[code_col] = df[code_col].apply(norm_code)
    whitelist_codes = config.prestation_whitelist
    whitelist_mask = df[code_col].isin(whitelist_codes) if whitelist_codes else pd.Series(False, index=df.index)
    whitelist_df = df.loc[whitelist_mask].copy()
    main_raw_df = df.loc[~whitelist_mask].copy()

    if main_raw_df.empty:
        out = main_raw_df.copy()
        out["Temps retiré"] = pd.Series(dtype="int64")
        out["Temps ajouté"] = pd.Series(dtype="int64")
        return out, whitelist_df, {"main_raw_df": main_raw_df}

    if not config.apply_15min_adjustment:
        out = main_raw_df.copy()
        out["Temps retiré"] = 0
        out["Temps ajouté"] = 0
        return out, whitelist_df, {"main_raw_df": main_raw_df}

    work = main_raw_df.copy()
    work["Temps retiré"] = 0
    work["Temps ajouté"] = 0
    work["_start_min"] = work[TIME_COL_START].apply(to_min)
    work["_end_min"] = work[TIME_COL_END].apply(to_min)
    work["_start_abs0"] = work["_start_min"].astype("Float64")
    work["_end_abs0"] = work.apply(lambda r: end_abs_min(r["_end_min"], r["_start_min"]), axis=1).astype("Float64")
    work["_dur0"] = work.apply(lambda r: diff_with_midnight_wrap(r["_end_min"], r["_start_min"]), axis=1).astype("Float64")
    work["_jour"] = pd.to_datetime(work[date_col], dayfirst=True, errors="coerce").dt.date

    allowed_norm = {norm_code(c) for c in ALLOWED_TARGET_CODES}
    code_61010_norm = norm_code(CODE_61010)

    processed = []
    for _, block in work.groupby(["_jour", collab_col], dropna=False, sort=False):
        processed.append(process_adjustment_block(block, code_col, duree_col, allowed_norm, code_61010_norm))

    full = pd.concat(processed, axis=0).sort_index()
    delta = pd.to_numeric(full[duree_col], errors="coerce").fillna(0) - pd.to_numeric(full["_dur0"], errors="coerce").fillna(0)
    codes = full[code_col].apply(norm_code)
    bad_recv = full[(delta > 0) & (~codes.isin(allowed_norm))]
    bad_give = full[(delta < 0) & (codes != code_61010_norm)]
    if int(round(delta.sum())) != 0:
        raise ValueError(f"L'ajustement n'est pas neutre en durée. Somme de l'écart : {delta.sum()}")
    if not bad_recv.empty:
        raise ValueError("L'ajustement ajouterait des minutes à des codes prestation non autorisés.")
    if not bad_give.empty:
        raise ValueError("L'ajustement retirerait des minutes à des codes prestation autres que 61010.")

    final_cols = list(main_raw_df.columns)
    for col in ["Temps retiré", "Temps ajouté"]:
        if col not in final_cols:
            final_cols.append(col)
    out = full.reindex(columns=final_cols)
    validate_duration_matches_times(out)
    return out, whitelist_df, {"main_raw_df": main_raw_df}


def process_adjustment_block(
    block: pd.DataFrame,
    code_col: str,
    duree_col: str,
    allowed_norm: set[str],
    code_61010_norm: str,
) -> pd.DataFrame:
    b = block.sort_values(by=["_start_abs0", "_end_abs0"]).copy()
    valid = b["_start_abs0"].notna() & b["_end_abs0"].notna() & b["_dur0"].notna()
    if not valid.any():
        return b

    valid_index = b.index[valid].tolist()
    order = b.loc[valid_index].sort_values(by=["_start_abs0", "_end_abs0"]).index.tolist()
    dur0 = pd.to_numeric(b["_dur0"], errors="coerce").fillna(0).astype(int)
    dur_new = dur0.copy()
    targets = [i for i in valid_index if norm_code(b.loc[i, code_col]) in allowed_norm]

    for i in valid_index:
        if norm_code(b.loc[i, code_col]) != code_61010_norm:
            continue
        current = int(dur_new.loc[i])
        if current <= 15:
            continue
        target = pick_nearest_target_after(b, i, targets)
        if target is None:
            continue
        surplus = current - 15
        dur_new.loc[i] = 15
        dur_new.loc[target] = int(dur_new.loc[target]) + surplus

    delta = dur_new - dur0
    b["Temps ajouté"] = np.where(delta > 0, delta, 0).astype(int)
    b["Temps retiré"] = np.where(delta < 0, -delta, 0).astype(int)
    b[duree_col] = dur_new.astype(int)

    current_start = int(b.loc[order[0], "_start_abs0"])
    previous_original_end = None
    for idx in order:
        original_start = int(b.loc[idx, "_start_abs0"])
        if previous_original_end is not None:
            gap = max(0, original_start - previous_original_end)
            current_start += gap
        current_end = current_start + int(dur_new.loc[idx])
        b.loc[idx, TIME_COL_START] = minutes_to_hhmmss_mod(current_start)
        b.loc[idx, TIME_COL_END] = minutes_to_hhmmss_mod(current_end)
        current_start = current_end
        previous_original_end = int(b.loc[idx, "_end_abs0"])

    return b


def pick_nearest_target_after(block: pd.DataFrame, source_idx, target_indices: list) -> int | None:
    if not target_indices:
        return None
    source_end = float(block.loc[source_idx, "_end_abs0"])
    best_idx = None
    best_distance = float("inf")
    for idx in target_indices:
        target_start = float(block.loc[idx, "_start_abs0"])
        if target_start >= source_end and target_start - source_end < best_distance:
            best_distance = target_start - source_end
            best_idx = idx
    return best_idx


def validate_duration_matches_times(df: pd.DataFrame) -> None:
    duree_col = pick_col(df, DUREE_COL_CANDIDATES)
    if duree_col is None:
        return
    check = df.copy()
    check["_calc"] = check.apply(lambda r: diff_with_midnight_wrap(to_min(r[TIME_COL_END]), to_min(r[TIME_COL_START])), axis=1)
    duration = pd.to_numeric(check[duree_col], errors="coerce")
    bad = check[duration.notna() & check["_calc"].notna() & (duration.round().astype("Int64") != check["_calc"].round().astype("Int64"))]
    if not bad.empty:
        raise ValueError(f"{len(bad)} lignes ont une Durée qui ne correspond pas à Début/Fin après ajustement.")


def build_start_end_differences(raw_df: pd.DataFrame, adjusted_df: pd.DataFrame) -> pd.DataFrame:
    rows = []
    common = min(len(raw_df), len(adjusted_df))
    for i in range(common):
        raw = raw_df.iloc[i]
        adj = adjusted_df.iloc[i]
        if raw.get(TIME_COL_START) != adj.get(TIME_COL_START) or raw.get(TIME_COL_END) != adj.get(TIME_COL_END):
            rows.append(
                {
                    "Ligne": i,
                    "RAW Début": raw.get(TIME_COL_START),
                    "ADJ Début": adj.get(TIME_COL_START),
                    "RAW Fin": raw.get(TIME_COL_END),
                    "ADJ Fin": adj.get(TIME_COL_END),
                    "Temps retiré": adj.get("Temps retiré", 0),
                    "Temps ajouté": adj.get("Temps ajouté", 0),
                }
            )
    return pd.DataFrame(rows)


def find_overlaps(df: pd.DataFrame) -> pd.DataFrame:
    date_col = pick_col(df, DATE_COL_CANDIDATES)
    collab_col = pick_col(df, COLLAB_COL_CANDIDATES)
    code_col = pick_col(df, CODE_COL_CANDIDATES)
    if date_col is None or collab_col is None:
        return pd.DataFrame()
    check = df.copy()
    check["_jour_chk"] = pd.to_datetime(check[date_col], dayfirst=True, errors="coerce").dt.date
    check["_start_min_chk"] = check[TIME_COL_START].apply(to_min)
    check["_end_min_chk"] = check.apply(lambda r: end_abs_min(to_min(r[TIME_COL_END]), to_min(r[TIME_COL_START])), axis=1)
    overlaps = []
    for (jour, collab), sub in check.groupby(["_jour_chk", collab_col], dropna=False, sort=False):
        b = sub.reset_index().sort_values(by=["_start_min_chk", "_end_min_chk"])
        for pos in range(len(b) - 1):
            first = b.iloc[pos]
            second = b.iloc[pos + 1]
            if pd.isna(first["_end_min_chk"]) or pd.isna(second["_start_min_chk"]):
                continue
            if int(first["_end_min_chk"]) > int(second["_start_min_chk"]):
                overlaps.append(
                    {
                        "Date": jour,
                        "Collaborateur": collab,
                        "Index ligne 1": first["index"],
                        "Début ligne 1": first[TIME_COL_START],
                        "Fin ligne 1": first[TIME_COL_END],
                        "Code ligne 1": first[code_col] if code_col else None,
                        "Index ligne 2": second["index"],
                        "Début ligne 2": second[TIME_COL_START],
                        "Fin ligne 2": second[TIME_COL_END],
                        "Code ligne 2": second[code_col] if code_col else None,
                        "Minutes de chevauchement": int(first["_end_min_chk"]) - int(second["_start_min_chk"]),
                    }
                )
    return pd.DataFrame(overlaps)


def build_dashboard(
    original_df: pd.DataFrame,
    adjusted_df: pd.DataFrame,
    overlaps_df: pd.DataFrame,
    mapping_issues: pd.DataFrame | None = None,
) -> pd.DataFrame:
    duree_col = pick_col(adjusted_df, DUREE_COL_CANDIDATES)
    collab_col = pick_col(adjusted_df, COLLAB_COL_CANDIDATES)
    temps_retire = adjusted_df["Temps retiré"] if "Temps retiré" in adjusted_df.columns else pd.Series([0])
    temps_ajoute = adjusted_df["Temps ajouté"] if "Temps ajouté" in adjusted_df.columns else pd.Series([0])
    rows = []
    if duree_col:
        orig_total = pd.to_numeric(original_df[duree_col], errors="coerce").fillna(0).sum()
        adj_total = pd.to_numeric(adjusted_df[duree_col], errors="coerce").fillna(0).sum()
        rows.extend(
            [
                {"Indicateur": "Durée totale d'origine", "Valeur": int(orig_total)},
                {"Indicateur": "Durée totale ajustée", "Valeur": int(adj_total)},
                {"Indicateur": "Durée d'origine - durée ajustée", "Valeur": int(orig_total - adj_total)},
            ]
        )
    rows.extend(
        [
            {"Indicateur": "Total Temps retiré", "Valeur": int(pd.to_numeric(temps_retire, errors="coerce").fillna(0).sum())},
            {"Indicateur": "Total Temps ajouté", "Valeur": int(pd.to_numeric(temps_ajoute, errors="coerce").fillna(0).sum())},
            {"Indicateur": "Paires en chevauchement", "Valeur": int(len(overlaps_df))},
        ]
    )
    if mapping_issues is not None:
        unique_mapping_issues = build_unique_mapping_issues(mapping_issues)
        rows.extend(
            [
                {"Indicateur": "Lignes de mapping non trouvées", "Valeur": int(mapping_issues["Ligne source"].nunique()) if not mapping_issues.empty else 0},
                {"Indicateur": "Lignes client non mappées", "Valeur": int((mapping_issues["Problème"] == "Client non mappé").sum()) if not mapping_issues.empty else 0},
                {"Indicateur": "Lignes collaborateur non mappées", "Valeur": int((mapping_issues["Problème"] == "Collaborateur non mappé").sum()) if not mapping_issues.empty else 0},
                {"Indicateur": "IDs uniques non mappés", "Valeur": int(len(unique_mapping_issues))},
                {"Indicateur": "IDs client uniques non mappés", "Valeur": int((unique_mapping_issues["Problème"] == "Client non mappé").sum()) if not unique_mapping_issues.empty else 0},
                {"Indicateur": "IDs collaborateur uniques non mappés", "Valeur": int((unique_mapping_issues["Problème"] == "Collaborateur non mappé").sum()) if not unique_mapping_issues.empty else 0},
            ]
        )
    if duree_col and collab_col:
        rows.append({"Indicateur": "Collaborateurs dans la sortie ajustée", "Valeur": int(adjusted_df[collab_col].nunique(dropna=True))})
    return pd.DataFrame(rows)


def format_date(d) -> str:
    parsed = pd.to_datetime(d, dayfirst=True, errors="coerce")
    return "" if pd.isna(parsed) else parsed.strftime("%d.%m.%Y")


def format_time(t) -> str:
    if pd.isna(t):
        return ""
    if isinstance(t, pd.Timestamp):
        return t.strftime("%H:%M")
    if isinstance(t, dt.time):
        return f"{t.hour:02d}:{t.minute:02d}"
    if isinstance(t, (float, int)) and not isinstance(t, bool):
        x = float(t)
        if 0 <= x < 1:
            mins = int(round(x * 24 * 60)) % 1440
            return f"{mins // 60:02d}:{mins % 60:02d}"
    s = str(t).strip()
    parsed = pd.to_datetime(s, dayfirst=True, errors="coerce")
    if not pd.isna(parsed):
        return parsed.strftime("%H:%M")
    tok = s.split()[-1]
    parts = tok.split(":")
    if len(parts) >= 2 and parts[0].lstrip("+-").isdigit() and parts[1].isdigit():
        return f"{int(parts[0]):02d}:{int(parts[1]):02d}"
    return s[:5]


def safe_folder_name(name) -> str:
    clean = "".join(c if c.isalnum() or c in " ._+-" else "_" for c in str(name)).strip()
    return clean or "output"


def to_nexus_csv(df_src: pd.DataFrame, oe_value: str) -> pd.DataFrame:
    date_col = pick_col(df_src, DATE_COL_CANDIDATES)
    code_col = pick_col(df_src, CODE_COL_CANDIDATES)
    duree_col = pick_col(df_src, DUREE_COL_CANDIDATES)
    client_col = pick_col(df_src, CLIENT_COL_CANDIDATES)
    collab_col = pick_col(df_src, COLLAB_COL_CANDIDATES)
    required = {
        "date": date_col,
        "code": code_col,
        "duration": duree_col,
        "client": client_col,
        "collaborator": collab_col,
    }
    missing = [name for name, col in required.items() if col is None]
    if missing:
        raise ValueError(f"Colonnes requises manquantes pour l'export Nexus : {missing}")
    return pd.DataFrame(
        {
            "Datum": df_src[date_col].apply(format_date),
            "Von": df_src[TIME_COL_START].apply(format_time),
            "Bis": df_src[TIME_COL_END].apply(format_time),
            "Leistungscode": df_src[code_col].apply(norm_code).astype(str),
            "Dauer_verrechnet": pd.to_numeric(df_src[duree_col], errors="coerce").fillna(0).astype(int),
            "OE": oe_value,
            "KD-Nr": numeric_id_series(df_src[client_col]).fillna(0).astype(int),
            "Klient": 0,
            "Einsatzgrund": numeric_id_series(df_src[client_col]).fillna(0).apply(lambda x: 2 if int(x) != 0 else 0).astype(int),
            "Mitarbeiter-ID": numeric_id_series(df_src[collab_col]).fillna(0).astype(int),
        }
    )


def write_batch_file(batch_path: Path, csv_name: str, oe_value: str, map_rel: str) -> None:
    text = (
        "@echo off\n"
        "chcp 65001\n"
        f"\"..\\nx-spi-client\\Asebis.Client.StarterCommand.exe\" "
        f"/u=nexus /p=fAvNCDnW3E /t=ImportLeistungen_CSV /o={oe_value} "
        f"/f=\"{csv_name}\" /map=\"{map_rel}\" /v\n"
        "Pause\n"
    )
    batch_path.write_text(text, encoding="utf-8")


def export_nexus(adjusted_df: pd.DataFrame, output_dir: Path, oe_value: str) -> None:
    nexus_df = to_nexus_csv(adjusted_df, oe_value)
    duree_col = "Dauer_verrechnet"
    code_col = "Leistungscode"
    collab_col = "Mitarbeiter-ID"

    total = int(nexus_df[duree_col].sum())
    folder_all = output_dir / "01_All_Collabs_One_CSV"
    folder_all.mkdir(parents=True, exist_ok=True)
    all_name = f"RDA_All_Collabs+{total}.csv"
    nexus_df.to_csv(folder_all / all_name, index=False, sep=";")
    write_batch_file(folder_all / "RDA_All_Collabs_batch.bat", all_name, oe_value, "..\\HAS_map_main.csv")

    folder_61010 = output_dir / "02_Collabs_With_61010_One_CSV"
    folder_61010.mkdir(parents=True, exist_ok=True)
    with_61010_ids = set(nexus_df.loc[nexus_df[code_col].apply(norm_code) == CODE_61010, collab_col].dropna().astype(int))
    subset_61010 = nexus_df[nexus_df[collab_col].isin(with_61010_ids)].copy()
    if not subset_61010.empty:
        total_61010 = int(subset_61010[duree_col].sum())
        csv_name = f"RDA_Collabs_With_61010+{total_61010}.csv"
        subset_61010.to_csv(folder_61010 / csv_name, index=False, sep=";")
        write_batch_file(folder_61010 / "RDA_Collabs_With_61010_batch.bat", csv_name, oe_value, "..\\HAS_map_main.csv")

    folder_per = output_dir / "03_Per_Collab_Separate"
    folder_per.mkdir(parents=True, exist_ok=True)
    for collab, group in nexus_df.groupby(collab_col, dropna=False, sort=True):
        group_total = int(group[duree_col].sum())
        collab_label = safe_folder_name(str(collab))
        collab_folder = folder_per / f"RDA-{collab_label}+{group_total}"
        collab_folder.mkdir(parents=True, exist_ok=True)
        csv_name = f"RDA-{collab_label}+{group_total}.csv"
        group.to_csv(collab_folder / csv_name, index=False, sep=";")
        write_batch_file(collab_folder / f"RDA-{collab_label}_batch.bat", csv_name, oe_value, "..\\..\\HAS_map_main.csv")

    summary = nexus_df.groupby(collab_col, dropna=False)[duree_col].sum().reset_index()
    summary.to_csv(output_dir / "RDA_duree_check.csv", index=False, sep=";")


def write_prestation_map(df: pd.DataFrame, path: Path) -> None:
    code_col = pick_col(df, CODE_COL_CANDIDATES)
    if code_col is None:
        return
    codes = sorted(c for c in df[code_col].apply(norm_code).dropna().unique().tolist() if c)
    pd.DataFrame({"Code_ext": codes, "Leistungstarif_nummer": codes}).to_csv(path, index=False, sep=";")


def norm_col_transfer(s) -> str:
    text = unicodedata.normalize("NFKD", str(s)).encode("ascii", "ignore").decode("ascii")
    text = text.strip().lower().replace("#", "no")
    text = re.sub(r"n\s*o", "no", text)
    text = re.sub(r"[^a-z0-9]+", "_", text)
    return re.sub(r"_+", "_", text).strip("_")


def pick_col_transfer(df: pd.DataFrame, candidates: list[str]) -> str | None:
    lookup = {norm_col_transfer(c): c for c in df.columns}
    for cand in candidates:
        key = norm_col_transfer(cand)
        if key in lookup:
            return lookup[key]
    return None


def pick_optional_col_transfer(df: pd.DataFrame, candidates: list[str], exclude: set[str] | None = None) -> str | None:
    exclude_norm = {norm_col_transfer(c) for c in (exclude or set())}
    lookup = {norm_col_transfer(c): c for c in df.columns}
    for cand in candidates:
        key = norm_col_transfer(cand)
        if key in lookup and key not in exclude_norm:
            return lookup[key]
    return None


def numeric_id_series(s: pd.Series) -> pd.Series:
    extracted = s.astype(str).str.extract(r"(\d+)")[0]
    return pd.to_numeric(extracted, errors="coerce").astype("Int64")


def explicit_or_auto_col(df_map: pd.DataFrame, explicit_name: str, role: str, side: str) -> str:
    if explicit_name and str(explicit_name).strip():
        wanted = norm_col_transfer(explicit_name)
        lookup = {norm_col_transfer(c): c for c in df_map.columns}
        if wanted not in lookup:
            raise ValueError(f"Colonne de mapping configurée '{explicit_name}' introuvable. Colonnes disponibles : {list(df_map.columns)}")
        return lookup[wanted]

    role_tokens = {
        "client": ["client", "klient", "kunde", "kd"],
        "collab": ["collab", "collaborateur", "collaborator", "mitarbeiter", "employee"],
    }[role]
    entity_token = "101" if side == "target" else "201"
    side_tokens = ["sa", "target", "to", "new", "101"] if side == "target" else ["sarl", "source", "from", "old", "201"]

    scored = []
    for col in df_map.columns:
        n = norm_col_transfer(col)
        if not any(tok in n for tok in role_tokens):
            continue
        score = 0
        if entity_token in n:
            score += 10
        if any(tok in n for tok in side_tokens):
            score += 3
        if any(tok in n for tok in ["no", "nr", "id", "nummer"]):
            score += 1
        if score > 0:
            scored.append((score, col, n))

    if not scored:
        raise ValueError(
            f"Impossible de détecter automatiquement la colonne de mapping {side} {role}. "
            f"Définissez la colonne de mapping correspondante. Colonnes disponibles : {list(df_map.columns)}"
        )
    scored.sort(key=lambda x: (-x[0], x[2]))
    best_score = scored[0][0]
    best = [col for score, col, _ in scored if score == best_score]
    if len(best) > 1:
        raise ValueError(f"Colonnes de mapping ambiguës pour {side} {role} : {best}. Définissez explicitement la bonne colonne.")
    return best[0]


def export_whitelist_transfer(whitelist_df: pd.DataFrame, mapping_file: Path | None, output_dir: Path, config: RunConfig) -> pd.DataFrame:
    folder = output_dir / "02_Whitelisted_Ready_For_101"
    folder.mkdir(parents=True, exist_ok=True)
    if whitelist_df.empty:
        return pd.DataFrame()
    if mapping_file is None:
        raise ValueError("Le fichier de mapping est requis pour le transfert whitelisté.")

    with pd.ExcelFile(mapping_file) as xls:
        sheet_names = list(xls.sheet_names)
        clients_sheet = next((s for s in sheet_names if "client" in norm_col_transfer(s)), None)
        collabs_sheet = next((s for s in sheet_names if "collab" in norm_col_transfer(s) or "collabor" in norm_col_transfer(s)), None)
        if not clients_sheet or not collabs_sheet:
            raise ValueError(f"Impossible de trouver les feuilles clients et collaborateurs dans {mapping_file}. Feuilles trouvées : {sheet_names}")

        clients_map_df = pd.read_excel(xls, sheet_name=clients_sheet)
        collabs_map_df = pd.read_excel(xls, sheet_name=collabs_sheet)

    src_client_col = explicit_or_auto_col(clients_map_df, config.source_client_map_col, "client", "source")
    tgt_client_col = explicit_or_auto_col(clients_map_df, config.target_client_map_col, "client", "target")
    src_collab_col = explicit_or_auto_col(collabs_map_df, config.source_collab_map_col, "collab", "source")
    tgt_collab_col = explicit_or_auto_col(collabs_map_df, config.target_collab_map_col, "collab", "target")

    client_map = {
        int(k): int(v)
        for k, v in zip(numeric_id_series(clients_map_df[src_client_col]), numeric_id_series(clients_map_df[tgt_client_col]))
        if pd.notna(k) and pd.notna(v)
    }
    collab_map = {
        int(k): int(v)
        for k, v in zip(numeric_id_series(collabs_map_df[src_collab_col]), numeric_id_series(collabs_map_df[tgt_collab_col]))
        if pd.notna(k) and pd.notna(v)
    }

    date_col = pick_col_transfer(whitelist_df, DATE_COL_CANDIDATES)
    prest_col = pick_col_transfer(whitelist_df, CODE_COL_CANDIDATES)
    duree_col = pick_col_transfer(whitelist_df, DUREE_COL_CANDIDATES)
    client_col = pick_col_transfer(whitelist_df, CLIENT_COL_CANDIDATES)
    client_name_col = pick_optional_col_transfer(whitelist_df, CLIENT_NAME_COL_CANDIDATES, exclude={client_col} if client_col else set())
    collab_col = pick_col_transfer(whitelist_df, COLLAB_COL_CANDIDATES)
    collab_name_col = pick_optional_col_transfer(whitelist_df, COLLAB_NAME_COL_CANDIDATES, exclude={collab_col} if collab_col else set())
    required = [("date", date_col), ("prestation", prest_col), ("duration", duree_col), ("client", client_col), ("collaborator", collab_col)]
    missing = [name for name, col in required if col is None]
    if missing:
        raise ValueError(f"Colonnes requises manquantes pour le transfert whitelisté : {missing}")

    mapped = whitelist_df.copy()
    mapped["orig_client_no"] = numeric_id_series(mapped[client_col])
    mapped["orig_collab_no"] = numeric_id_series(mapped[collab_col])
    mapped["KD-Nr"] = mapped["orig_client_no"].map(client_map).fillna(0).astype(int)
    mapped["Mitarbeiter-ID"] = mapped["orig_collab_no"].map(collab_map).fillna(0).astype(int)
    mapped["Einsatzgrund"] = mapped["KD-Nr"].apply(lambda x: 2 if int(x) != 0 else 0).astype(int)

    transfer_df = pd.DataFrame(
        {
            "Datum": mapped[date_col].apply(format_date),
            "Von": mapped[TIME_COL_START].apply(format_time),
            "Bis": mapped[TIME_COL_END].apply(format_time),
            "Leistungscode": mapped[prest_col].apply(norm_code).astype(str),
            "Dauer_verrechnet": pd.to_numeric(mapped[duree_col], errors="coerce").fillna(0).astype(int),
            "OE": TRANSFER_TARGET_OE_VALUE,
            "KD-Nr": mapped["KD-Nr"],
            "Klient": 0,
            "Einsatzgrund": mapped["Einsatzgrund"],
            "Mitarbeiter-ID": mapped["Mitarbeiter-ID"],
        }
    )

    codes = sorted(c for c in transfer_df["Leistungscode"].dropna().astype(str).unique().tolist() if c)
    pd.DataFrame({"Code_ext": codes, "Leistungstarif_nummer": codes}).to_csv(output_dir / "HAS_map.csv", index=False, sep=";")

    total = int(transfer_df["Dauer_verrechnet"].sum())
    csv_name = f"RDA_Whitelisted_Ready_For_101+{total}.csv"
    transfer_df.to_csv(folder / csv_name, index=False, sep=";", encoding="utf-8")
    write_transfer_batch(folder / "RDA_Whitelisted_Ready_For_101_batch.bat", csv_name)
    mapped.to_excel(folder / "RDA_Whitelisted_Original_Format.xlsx", index=False)

    unmapped_client = mapped["orig_client_no"].notna() & (mapped["orig_client_no"] != 0) & (mapped["KD-Nr"] == 0)
    unmapped_collab = mapped["orig_collab_no"].notna() & (mapped["orig_collab_no"] != 0) & (mapped["Mitarbeiter-ID"] == 0)
    mapping_issues = build_mapping_issues(
        mapped=mapped,
        unmapped_client=unmapped_client,
        unmapped_collab=unmapped_collab,
        date_col=date_col,
        prest_col=prest_col,
        duree_col=duree_col,
        client_col=client_col,
        client_name_col=client_name_col,
        collab_col=collab_col,
        collab_name_col=collab_name_col,
    )
    summary = pd.DataFrame(
        [
            ["Lignes whitelistées", len(mapped)],
            ["Total minutes whitelistées", total],
            ["Lignes client mappées", int((mapped["KD-Nr"] != 0).sum())],
            ["Lignes client non mappées", int(unmapped_client.sum())],
            ["Lignes collaborateur mappées", int((mapped["Mitarbeiter-ID"] != 0).sum())],
            ["Lignes collaborateur non mappées", int(unmapped_collab.sum())],
            ["Feuille clients", clients_sheet],
            ["Feuille collaborateurs", collabs_sheet],
            ["Colonnes de mapping client", f"{src_client_col} -> {tgt_client_col}"],
            ["Colonnes de mapping collaborateur", f"{src_collab_col} -> {tgt_collab_col}"],
        ],
        columns=["Indicateur", "Valeur"],
    )
    unique_mapping_issues = build_unique_mapping_issues(mapping_issues)
    qa_sheets = {"Résumé": summary, "Import_CSV": transfer_df, "Lignes_Source_Mappées": mapped}
    if not unique_mapping_issues.empty:
        qa_sheets["IDs_Uniques_Non_Mappés"] = unique_mapping_issues
        qa_sheets["Lignes_Mapping_Non_Trouvées"] = mapping_issues
    write_excel(folder / "RDA_Whitelisted_Ready_For_101_QA.xlsx", qa_sheets)
    return mapping_issues


def build_mapping_issues(
    mapped: pd.DataFrame,
    unmapped_client: pd.Series,
    unmapped_collab: pd.Series,
    date_col: str,
    prest_col: str,
    duree_col: str,
    client_col: str,
    client_name_col: str | None,
    collab_col: str,
    collab_name_col: str | None,
) -> pd.DataFrame:
    rows = []
    issue_specs = [
        ("Client non mappé", unmapped_client, "orig_client_no", client_col),
        ("Collaborateur non mappé", unmapped_collab, "orig_collab_no", collab_col),
    ]
    for issue, mask, orig_id_col, source_value_col in issue_specs:
        for idx, row in mapped.loc[mask].iterrows():
            rows.append(
                {
                    "Problème": issue,
                    "Ligne source": int(idx) + 2,
                    "ID d'origine": row.get(orig_id_col),
                    "Valeur source": row.get(source_value_col),
                    "Date": row.get(date_col),
                    "Prestation": norm_code(row.get(prest_col)),
                    "Durée": row.get(duree_col),
                    "Client": row.get(client_col),
                    "Nom client": row.get(client_name_col) if client_name_col else "",
                    "Collaborateur": row.get(collab_col),
                    "Nom collaborateur": row.get(collab_name_col) if collab_name_col else "",
                    "KD-Nr en sortie": row.get("KD-Nr"),
                    "Mitarbeiter-ID en sortie": row.get("Mitarbeiter-ID"),
                }
            )
    return pd.DataFrame(rows)


def build_unique_mapping_issues(mapping_issues: pd.DataFrame) -> pd.DataFrame:
    if mapping_issues.empty:
        return pd.DataFrame()

    rows = []
    group_cols = ["Problème", "ID d'origine"]
    for (issue, original_id), group in mapping_issues.groupby(group_cols, dropna=False, sort=True):
        rows.append(
            {
                "Problème": issue,
                "ID d'origine": original_id,
                "Valeur source": first_non_empty(group["Valeur source"]),
                "Nom client": join_unique_values(group["Nom client"]) if "Nom client" in group else "",
                "Nom collaborateur": join_unique_values(group["Nom collaborateur"]) if "Nom collaborateur" in group else "",
                "Occurrences": int(len(group)),
                "Lignes source": ", ".join(str(int(row)) for row in sorted(group["Ligne source"].dropna().unique())),
                "Dates": ", ".join(str(x) for x in sorted(group["Date"].dropna().astype(str).unique())),
                "Prestations": ", ".join(str(x) for x in sorted(group["Prestation"].dropna().astype(str).unique())),
            }
        )
    return pd.DataFrame(rows)


def first_non_empty(series: pd.Series):
    values = series.dropna()
    if values.empty:
        return ""
    return values.iloc[0]


def join_unique_values(series: pd.Series) -> str:
    values = [str(x).strip() for x in series.dropna().tolist() if str(x).strip()]
    return ", ".join(sorted(set(values)))


def write_transfer_batch(batch_path: Path, csv_name: str) -> None:
    text = (
        "@echo off\n"
        "chcp 65001\n"
        f"\"..\\nx-spi-client\\Asebis.Client.StarterCommand.exe\" "
        f"/u=nexus /p=fAvNCDnW3E /t=ImportLeistungen_CSV /o={TRANSFER_TARGET_OE_VALUE} "
        f"/f=\"{csv_name}\" /map=\"..\\HAS_map.csv\" /v\n"
        "Pause\n"
    )
    batch_path.write_text(text, encoding="utf-8")


def write_collaborator_client_summary(df: pd.DataFrame, path: Path) -> None:
    collab_id_col = pick_col(df, COLLAB_COL_CANDIDATES)
    code_col = pick_col(df, CODE_COL_CANDIDATES)
    client_col = pick_col(df, CLIENT_COL_CANDIDATES)
    sheets = {}
    if collab_id_col:
        collab_cols = [collab_id_col]
        if "Collaborateur" in df.columns and "Collaborateur" not in collab_cols:
            collab_cols.append("Collaborateur")
        all_collabs = df[collab_cols].drop_duplicates().reset_index(drop=True)
        sheets["Tous les collaborateurs"] = all_collabs
        if code_col:
            sheets["Collaborateurs 61010"] = df[df[code_col].apply(norm_code) == CODE_61010][collab_cols].drop_duplicates().reset_index(drop=True)
    if client_col:
        client_cols = [client_col]
        if "Client" in df.columns and "Client" not in client_cols:
            client_cols.append("Client")
        sheets["Tous les clients"] = df[client_cols].drop_duplicates().reset_index(drop=True)
    if sheets:
        with pd.ExcelWriter(path, engine="xlsxwriter") as writer:
            for name, frame in sheets.items():
                frame.to_excel(writer, sheet_name=name[:31], index=False)


def audit_output_folders(output_dir: Path, include_whitelist: bool) -> pd.DataFrame:
    folders = ["01_All_Collabs_One_CSV", "02_Collabs_With_61010_One_CSV", "03_Per_Collab_Separate"]
    if include_whitelist:
        folders.append("02_Whitelisted_Ready_For_101")
    rows = []
    for folder_name in folders:
        folder_path = output_dir / folder_name
        csv_files = sorted(folder_path.rglob("*.csv")) if folder_path.exists() else []
        csv_count = 0
        row_count = 0
        duration_sum = 0
        time_sum = 0
        mismatch_rows = 0
        for csv_path in csv_files:
            try:
                csv_df = pd.read_csv(csv_path, sep=";")
            except Exception:
                continue
            if not {"Von", "Bis", "Dauer_verrechnet"}.issubset(csv_df.columns):
                continue
            csv_count += 1
            row_count += len(csv_df)
            duration = pd.to_numeric(csv_df["Dauer_verrechnet"], errors="coerce").fillna(0)
            calc = csv_df.apply(lambda r: diff_with_midnight_wrap(to_min(r["Bis"]), to_min(r["Von"])), axis=1)
            duration_sum += int(duration.sum())
            time_sum += int(pd.to_numeric(calc, errors="coerce").fillna(0).sum())
            mismatch_rows += int((duration.astype(int) != pd.to_numeric(calc, errors="coerce").fillna(0).astype(int)).sum())
        rows.append(
            {
                "Dossier": folder_name,
                "Dossier existe": folder_path.exists(),
                "Fichiers CSV": csv_count,
                "Lignes": row_count,
                "Sum Dauer_verrechnet": duration_sum,
                "Somme calculée Von/Bis": time_sum,
                "Différence": duration_sum - time_sum,
                "Lignes en écart": mismatch_rows,
            }
        )
    return pd.DataFrame(rows)
