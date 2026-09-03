from __future__ import annotations

import hashlib
import os
import tempfile
import zipfile
from io import BytesIO
from pathlib import Path

import pandas as pd
import streamlit as st

from rda_processor import (
    CLIENT_COL_CANDIDATES,
    COLLAB_COL_CANDIDATES,
    CODE_COL_CANDIDATES,
    OE_MAP,
    RunConfig,
    explicit_or_auto_col,
    norm_code,
    norm_col_transfer,
    numeric_id_series,
    pick_col_transfer,
    run_rda_workflow,
)


APP_DIR = Path(__file__).resolve().parent
APP_HOME = Path(os.environ.get("RDA_APP_HOME", APP_DIR)).resolve()
OUTPUT_BASE = APP_HOME / "outputs"
TEMPLATE_ZIP_NAME = "les_fishier_models.zip"
TEMPLATE_DIR_NAME = "templates"
DESKTOP_MODE = os.environ.get("RDA_DESKTOP_MODE") == "1"


def template_zip_path() -> Path | None:
    template_dirs = [
        APP_HOME / TEMPLATE_DIR_NAME,
        APP_HOME.parent / TEMPLATE_DIR_NAME,
        APP_DIR / TEMPLATE_DIR_NAME,
    ]
    for template_dir in dict.fromkeys(template_dirs):
        candidate = template_dir / TEMPLATE_ZIP_NAME
        if candidate.exists():
            return candidate
    return None


def available_output_path(folder: Path, filename: str) -> Path:
    target = folder / filename
    if not target.exists():
        return target
    stem = target.stem
    suffix = target.suffix
    for index in range(1, 1000):
        candidate = folder / f"{stem} ({index}){suffix}"
        if not candidate.exists():
            return candidate
    raise RuntimeError(f"Impossible de trouver un nom de fichier disponible pour {filename}.")


def save_template_to_downloads(template_path: Path) -> Path:
    destination_dir = Path.home() / "Downloads"
    destination_dir.mkdir(parents=True, exist_ok=True)
    destination = available_output_path(destination_dir, template_path.name)
    destination.write_bytes(template_path.read_bytes())
    return destination


def save_bytes_with_dialog(data: bytes, filename: str) -> Path | None:
    """Ask desktop users where to save generated output."""
    import tkinter as tk
    from tkinter import filedialog

    downloads_dir = Path.home() / "Downloads"
    initial_dir = downloads_dir if downloads_dir.is_dir() else Path.home()
    suffix = Path(filename).suffix
    filetypes_by_suffix = {
        ".zip": [("Fichier ZIP", "*.zip")],
        ".xlsx": [("Classeur Excel", "*.xlsx")],
        ".csv": [("Fichier CSV", "*.csv")],
    }
    filetypes = [*filetypes_by_suffix.get(suffix.lower(), []), ("Tous les fichiers", "*.*")]

    root = tk.Tk()
    root.withdraw()
    root.attributes("-topmost", True)
    root.update()
    try:
        selected = filedialog.asksaveasfilename(
            parent=root,
            title="Enregistrer le fichier",
            initialdir=str(initial_dir),
            initialfile=filename,
            defaultextension=suffix,
            filetypes=filetypes,
        )
    finally:
        root.destroy()

    if not selected:
        return None
    destination = Path(selected)
    destination.write_bytes(data)
    return destination


def load_import_upload(import_file) -> pd.DataFrame:
    data = import_file.getvalue()
    suffix = Path(import_file.name).suffix.lower()
    if suffix == ".xlsx":
        return pd.read_excel(BytesIO(data))
    if suffix == ".csv":
        parsed = []
        for sep in [";", ","]:
            try:
                df = pd.read_csv(BytesIO(data), sep=sep)
            except Exception:
                continue
            parsed.append(df)
            if any(col in df.columns for col in ["Datum", "Leistungscode", "Dauer_verrechnet", "Mitarbeiter-ID"]):
                return df
        if parsed:
            return max(parsed, key=lambda df: len(df.columns))
        return pd.read_csv(BytesIO(data), sep=None, engine="python")
    raise ValueError("Type de fichier non pris en charge. Utilisez un fichier .csv ou .xlsx.")


def pick_import_code_col(df: pd.DataFrame) -> str:
    candidates = ["Leistungscode", "Code_ext", *CODE_COL_CANDIDATES]
    for candidate in candidates:
        if candidate in df.columns:
            return candidate
    raise ValueError(f"Impossible de trouver une colonne de code prestation. Colonnes disponibles : {list(df.columns)}")


def build_has_map_from_nexus_import(import_file) -> tuple[bytes, pd.DataFrame]:
    df = load_import_upload(import_file)
    code_col = pick_import_code_col(df)
    codes = sorted(c for c in df[code_col].apply(norm_code).dropna().unique().tolist() if c)
    if not codes:
        raise ValueError("Aucun code prestation trouvé dans le fichier d'import Nexus.")
    map_df = pd.DataFrame({"Code_ext": codes, "Leistungstarif_nummer": codes})
    return map_df.to_csv(index=False, sep=";").encode("utf-8"), map_df


def load_mapping_sheets(mapping_file) -> tuple[pd.DataFrame, pd.DataFrame, dict[str, str]]:
    data = BytesIO(mapping_file.getvalue())
    with pd.ExcelFile(data) as xls:
        sheet_names = list(xls.sheet_names)
        clients_sheet = next((s for s in sheet_names if "client" in norm_col_transfer(s)), None)
        collabs_sheet = next((s for s in sheet_names if "collab" in norm_col_transfer(s) or "collabor" in norm_col_transfer(s)), None)
        if not clients_sheet or not collabs_sheet:
            raise ValueError(f"Impossible de trouver les feuilles clients et collaborateurs dans le fichier de mapping. Feuilles trouvées : {sheet_names}")
        clients_df = pd.read_excel(xls, sheet_name=clients_sheet)
        collabs_df = pd.read_excel(xls, sheet_name=collabs_sheet)
    return clients_df, collabs_df, {"Clients sheet": clients_sheet, "Collabs sheet": collabs_sheet}


def oe_target_token(oe_label: str) -> str:
    label = norm_col_transfer(oe_label)
    if "sarl" in label:
        return "sarl"
    if "sa" in label:
        return "sa"
    if "ne" in label:
        return "ne"
    return label


def pick_target_mapping_col(df_map: pd.DataFrame, role: str, oe_label: str) -> str:
    role_tokens = ["client"] if role == "client" else ["collaborateur", "collab", "collaborator"]
    target_token = oe_target_token(oe_label)
    scored = []
    for col in df_map.columns:
        n = norm_col_transfer(col)
        if not any(tok in n for tok in role_tokens):
            continue
        if target_token not in n:
            continue
        score = 0
        if n.startswith("no_") or "_no_" in n or n.startswith("no-"):
            score += 10
        if any(tok in n for tok in ["id", "nr", "nummer"]):
            score += 2
        scored.append((score, col, n))
    if not scored:
        raise ValueError(f"Impossible de trouver une colonne de mapping {role} pour l'OE sélectionnée '{oe_label}'. Colonnes disponibles : {list(df_map.columns)}")
    scored.sort(key=lambda x: (-x[0], x[2]))
    return scored[0][1]


def mapping_id_columns(df_map: pd.DataFrame, role: str) -> list[str]:
    role_tokens = ["client"] if role == "client" else ["collaborateur", "collab", "collaborator"]
    cols = []
    for col in df_map.columns:
        n = norm_col_transfer(col)
        if not any(tok in n for tok in role_tokens):
            continue
        if "name" in n or "nom" in n:
            continue
        if n.startswith("no_") or "_no_" in n or n.endswith("_wf") or "nummer" in n:
            if numeric_id_series(df_map[col]).notna().any():
                cols.append(col)
    return cols


def translate_id_series(source: pd.Series, df_map: pd.DataFrame, target_col: str, role: str, import_col: str) -> tuple[pd.Series, pd.DataFrame]:
    id_cols = mapping_id_columns(df_map, role)
    lookup: dict[int, tuple[int | None, str, int]] = {}
    for row_idx, row in df_map.iterrows():
        target_values = numeric_id_series(pd.Series([row[target_col]]))
        target_id = None if target_values.empty or pd.isna(target_values.iloc[0]) else int(target_values.iloc[0])
        for col in id_cols:
            values = numeric_id_series(pd.Series([row[col]]))
            if not values.empty and pd.notna(values.iloc[0]):
                lookup.setdefault(int(values.iloc[0]), (target_id, col, int(row_idx) + 2))

    original_ids = numeric_id_series(source).fillna(0).astype(int)
    output_ids = []
    detail_rows = []
    for original_id, row_count in original_ids.value_counts().sort_index().items():
        original_id = int(original_id)
        if original_id == 0:
            mapped_id = 0
            found_col = ""
            status = "Conservé à zéro"
            source_row = ""
            explanation = "L'identifiant d'origine dans le fichier import est 0."
        elif original_id in lookup:
            target_id, found_col, source_row = lookup[original_id]
            if target_id is None:
                mapped_id = 0
                status = "ID manquant pour l'OE sélectionnée"
                explanation = f"L'identifiant d'origine existe dans le mapping, mais la colonne '{target_col}' est vide sur cette ligne."
            else:
                mapped_id = target_id
                status = "Mappé"
                explanation = "L'identifiant d'origine a été trouvé et remplacé par l'identifiant de l'OE sélectionnée."
        else:
            mapped_id = 0
            found_col = ""
            source_row = ""
            status = "ID d'origine inconnu"
            explanation = "L'identifiant d'origine n'a été trouvé dans aucune colonne ID reconnue du mapping."
        detail_rows.append(
            {
                "Entity": "Client" if role == "client" else "Collaborator",
                "Import column": import_col,
                "Original ID": original_id,
                "Mapped target ID": mapped_id,
                "Rows in import": int(row_count),
                "Status": status,
                "Found in mapping column": found_col,
                "Target mapping column": target_col,
                "Mapping Excel row": source_row,
                "Explanation": explanation,
            }
        )

    for original_id in original_ids.tolist():
        original_id = int(original_id)
        if original_id == 0 or original_id not in lookup or lookup[original_id][0] is None:
            output_ids.append(0)
        else:
            output_ids.append(lookup[original_id][0])
    return pd.Series(output_ids, index=source.index, dtype="int64"), pd.DataFrame(detail_rows)


def build_mapped_nexus_import(import_file, mapping_file, oe_label: str, oe_value: str) -> tuple[str, bytes, bytes]:
    import_path = Path(import_file.name)
    import_name = import_path.name if import_path.suffix.lower() == ".csv" else f"{import_path.stem}.csv"
    import_df = load_import_upload(import_file).copy()
    clients_df, collabs_df, sheet_info = load_mapping_sheets(mapping_file)

    client_col = pick_col_transfer(import_df, ["KD-Nr", *CLIENT_COL_CANDIDATES])
    collab_col = pick_col_transfer(import_df, ["Mitarbeiter-ID", *COLLAB_COL_CANDIDATES])
    if client_col is None:
        raise ValueError(f"Impossible de trouver une colonne client dans le fichier d'import Nexus. Colonnes disponibles : {list(import_df.columns)}")
    if collab_col is None:
        raise ValueError(f"Impossible de trouver une colonne collaborateur dans le fichier d'import Nexus. Colonnes disponibles : {list(import_df.columns)}")

    target_client_col = pick_target_mapping_col(clients_df, "client", oe_label)
    target_collab_col = pick_target_mapping_col(collabs_df, "collab", oe_label)
    mapped_clients, client_detail = translate_id_series(import_df[client_col], clients_df, target_client_col, "client", client_col)
    mapped_collabs, collab_detail = translate_id_series(import_df[collab_col], collabs_df, target_collab_col, "collab", collab_col)

    import_df[client_col] = mapped_clients
    import_df[collab_col] = mapped_collabs
    if "OE" in import_df.columns:
        import_df["OE"] = oe_value
    if "Einsatzgrund" in import_df.columns:
        import_df["Einsatzgrund"] = import_df[client_col].apply(lambda x: 2 if int(x) != 0 else 0).astype(int)
    if "Klient" in import_df.columns:
        import_df["Klient"] = 0

    details = pd.concat([client_detail, collab_detail], ignore_index=True)
    missing_target = details[details["Status"] == "ID manquant pour l'OE sélectionnée"]
    unknown = details[details["Status"] == "ID d'origine inconnu"]
    summary = pd.DataFrame(
        [
            ["OE sélectionnée", oe_label],
            ["Valeur OE sélectionnée", oe_value],
            ["Feuille clients", sheet_info["Clients sheet"]],
            ["Feuille collaborateurs", sheet_info["Collabs sheet"]],
            ["Colonne mapping client cible", target_client_col],
            ["Colonne mapping collaborateur cible", target_collab_col],
            ["IDs manquants pour l'OE sélectionnée", int(len(missing_target))],
            ["IDs clients manquants pour l'OE sélectionnée", int((missing_target["Entity"] == "Client").sum()) if not missing_target.empty else 0],
            ["IDs collaborateurs manquants pour l'OE sélectionnée", int((missing_target["Entity"] == "Collaborator").sum()) if not missing_target.empty else 0],
            ["IDs d'origine inconnus", int(len(unknown))],
            ["IDs clients d'origine inconnus", int((unknown["Entity"] == "Client").sum()) if not unknown.empty else 0],
            ["IDs collaborateurs d'origine inconnus", int((unknown["Entity"] == "Collaborator").sum()) if not unknown.empty else 0],
        ],
        columns=["Indicateur", "Valeur"],
    )

    qa = BytesIO()
    details_fr = details.replace({"Entity": {"Client": "Client", "Collaborator": "Collaborateur"}}).rename(
        columns={
            "Entity": "Type",
            "Import column": "Colonne du fichier import",
            "Original ID": "ID d'origine",
            "Mapped target ID": "ID cible mappé",
            "Rows in import": "Nombre de lignes dans l'import",
            "Status": "Statut",
            "Found in mapping column": "Colonne où l'ID a été trouvé",
            "Target mapping column": "Colonne cible du mapping",
            "Mapping Excel row": "Ligne Excel du mapping",
            "Explanation": "Explication",
        }
    )
    with pd.ExcelWriter(qa) as writer:
        summary.to_excel(writer, sheet_name="Résumé", index=False)
        details_fr.to_excel(writer, sheet_name="Details_Mapping", index=False)
        import_df.to_excel(writer, sheet_name="Output_CSV", index=False)

    return import_name, import_df.to_csv(index=False, sep=";").encode("utf-8"), qa.getvalue()


def build_nexus_package_zip(mapping_file, import_file, oe_label: str, oe_value: str, package_name: str) -> tuple[bytes, str]:
    safe_name = "".join(c if c.isalnum() or c in "._+-" else "_" for c in package_name.strip()) or "nexus_import_package"
    package_folder = f"{safe_name}_Ready_For_Import"
    map_name = "HAS_map.csv"
    qa_name = "Mapping_Cross_Index_QA.xlsx"
    batch_name = f"{safe_name}_batch.bat"
    import_name, import_bytes, mapping_audit_bytes = build_mapped_nexus_import(import_file, mapping_file, oe_label, oe_value)
    has_map_bytes, _ = build_has_map_from_nexus_import(import_file)
    batch_text = (
        "@echo off\n"
        "chcp 65001\n"
        "\"..\\nx-spi-client\\Asebis.Client.StarterCommand.exe\" "
        f"/u=nexus /p=fAvNCDnW3E /t=ImportLeistungen_CSV /o={oe_value} "
        f"/f=\"{import_name}\" /map=\"..\\{map_name}\" /v\n"
        "Pause\n"
    )

    with tempfile.TemporaryDirectory() as tmp:
        zip_path = Path(tmp) / f"{safe_name}.zip"
        with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            zf.writestr(map_name, has_map_bytes)
            zf.writestr(qa_name, mapping_audit_bytes)
            zf.writestr(f"{package_folder}/{import_name}", import_bytes)
            zf.writestr(f"{package_folder}/{batch_name}", batch_text.encode("utf-8"))
        return zip_path.read_bytes(), zip_path.name


st.set_page_config(page_title="Ajustement RDA 61010", layout="wide")


@st.dialog("Ajustement 61010")
def show_61010_help() -> None:
    st.markdown(
        """
        **Ce que fait cette option**

        Chaque prestation `61010` est limitée à 15 minutes maximum. Les minutes en trop sont déplacées vers la prochaine prestation autorisée, plus tard le même jour, pour le même collaborateur.

        **Fichier utilisé**

        Le fichier RDA brut doit contenir les colonnes de date, collaborateur, code prestation, durée, `Début` et `Fin`.

        **Règles**

        - Seul le code `61010` peut perdre des minutes.
        - Seuls les codes `11000`, `11100`, `11200`, `14000`, `14100` et `14200` peuvent recevoir des minutes.
        - Les lignes sont traitées par collaborateur et par jour.
        - Si une ligne `61010` dure déjà 15 minutes ou moins, elle reste inchangée.
        - Si aucune prestation cible valide n'existe plus tard dans la journée, la ligne `61010` reste inchangée.
        - Le total des minutes doit rester identique. L'application s'arrête si l'ajustement n'est pas neutre en durée.

        **Résultat créé**

        Le RDA ajusté conserve les lignes d'origine, mais met à jour la durée, `Début` et `Fin` lorsque des minutes sont déplacées. Il ajoute aussi `Temps retiré` et `Temps ajouté` pour faciliter le contrôle.
        """
    )


@st.dialog("Transfert whitelisté 201 -> 101")
def show_whitelist_help() -> None:
    st.markdown(
        """
        **Ce que fait cette option**

        Les prestations dont le code est dans la whitelist sont séparées du RDA principal et préparées dans un package d'import Nexus pour l'OE `101`.

        **Fichiers utilisés**

        - Le fichier RDA brut.
        - La whitelist des prestations, séparée par des virgules, par exemple `16011,909,16009,195`.
        - Le fichier de mapping avec les feuilles clients et collaborateurs.

        **Règles**

        - Les lignes dont le code prestation est whitelisté sont retirées du RDA principal ajusté.
        - Les IDs clients et collaborateurs sont convertis depuis le système source vers les IDs de l'OE `101`.
        - Le CSV de transfert utilise l'OE `100000000000000101`.
        - Si un client ou un collaborateur n'est pas trouvé dans le mapping, la sortie garde `0` et le fichier de contrôle le signale.
        - L'ajustement 61010 s'applique seulement aux lignes restantes, non whitelistées.

        **Résultat créé**

        L'application crée `02_Whitelisted_Ready_For_101` avec le CSV de transfert, le fichier batch d'import, le classeur mappé au format d'origine et un classeur de contrôle indiquant les totaux ainsi que les clients/collaborateurs non mappés.
        """
    )


st.markdown(
    """
    <div style="
        display: inline-flex;
        align-items: center;
        gap: 10px;
        width: 220px;
        padding: 14px 18px;
        background: #0f1218;
        border-radius: 0;
        box-sizing: border-box;
    ">
        <span style="
            display: inline-flex;
            align-items: center;
            gap: 3px;
            flex: 0 0 auto;
        ">
            <span style="
                display: block;
                width: 8px;
                height: 24px;
                background: #4fd2c7;
                border-radius: 2px;
            "></span>
            <span style="
                display: block;
                width: 8px;
                height: 24px;
                background: #f4a35f;
                border-radius: 2px;
            "></span>
        </span>
        <span style="
            color: #ffffff;
            font-family: Arial, Helvetica, sans-serif;
            font-size: 14px;
            font-weight: 800;
            letter-spacing: 0;
            line-height: 1;
            text-transform: uppercase;
            white-space: nowrap;
        ">Home Assistance</span>
    </div>
    """,
    unsafe_allow_html=True,
)

with st.sidebar:
    st.header("Configuration")
    entite_oe = st.selectbox("Entité / OE", list(OE_MAP.keys()), index=0)
    export_root_name = st.text_input("Nom du dossier de sortie", value="")

    adjustment_col, adjustment_help_col = st.columns([0.86, 0.14], vertical_alignment="center")
    with adjustment_col:
        apply_15min_adjustment = st.checkbox("Appliquer l'ajustement 61010 à 15 minutes", value=False)
    with adjustment_help_col:
        if st.button("?", key="help_61010_adjustment", help="Expliquer cette option"):
            show_61010_help()

    whitelist_col, whitelist_help_col = st.columns([0.86, 0.14], vertical_alignment="center")
    with whitelist_col:
        enable_whitelist_transfer = st.checkbox("Activer le transfert whitelisté 201 -> 101", value=False)
    with whitelist_help_col:
        if st.button("?", key="help_whitelist_transfer", help="Expliquer cette option"):
            show_whitelist_help()

    prestation_whitelist_str = st.text_input("Prestations whitelistées", value="16011,909,16009,195")

    st.markdown("<div style='height: 32px;'></div>", unsafe_allow_html=True)
    st.divider()
    template_path = template_zip_path()
    if template_path is not None:
        if DESKTOP_MODE:
            if st.button("Télécharger fichier exemplaire", use_container_width=True):
                try:
                    saved_path = save_template_to_downloads(template_path)
                except Exception as exc:
                    st.error(f"Impossible d'enregistrer le fichier exemplaire : {exc}")
                else:
                    st.success(f"Fichier enregistré : {saved_path}")
        else:
            with open(template_path, "rb") as template_file:
                st.download_button(
                    "Télécharger fichier exemplaire",
                    data=template_file.read(),
                    file_name=template_path.name,
                    mime="application/zip",
                    use_container_width=True,
                )
    else:
        st.button("Télécharger fichier exemplaire", disabled=True, use_container_width=True)
        st.caption(f"Ajoutez `{TEMPLATE_ZIP_NAME}` dans le dossier `{TEMPLATE_DIR_NAME}`.")

st.subheader("Fichiers d'entrée")
raw_upload = st.file_uploader("RDA brut (.xlsx ou .csv)", type=["xlsx", "csv"])

mapping_upload = None
if enable_whitelist_transfer:
    mapping_upload = st.file_uploader("Fichier de mapping clients/collaborateurs (.xlsx)", type=["xlsx"])
    st.info("Le fichier de mapping est requis parce que le transfert whitelisté est activé.")
else:
    st.file_uploader("Fichier de mapping clients/collaborateurs (.xlsx)", type=["xlsx"], disabled=True)

config = RunConfig(
    entite_oe=entite_oe,
    export_root_name=export_root_name,
    apply_15min_adjustment=apply_15min_adjustment,
    enable_whitelist_transfer=enable_whitelist_transfer,
    prestation_whitelist_str=prestation_whitelist_str,
)

ready = raw_upload is not None and (not enable_whitelist_transfer or mapping_upload is not None)
run_clicked = st.button("Lancer l'ajustement", type="primary", disabled=not ready)

if "main_downloads" not in st.session_state:
    st.session_state.main_downloads = None

if "nexus_package_download" not in st.session_state:
    st.session_state.nexus_package_download = None

if not ready:
    if raw_upload is None:
        st.warning("Chargez le fichier RDA brut pour activer le lancement.")
    elif enable_whitelist_transfer and mapping_upload is None:
        st.warning("Chargez le fichier de mapping pour activer le lancement.")

if run_clicked:
    status = st.status("Traitement RDA en cours", expanded=True)

    def progress(message: str) -> None:
        status.write(message)

    with tempfile.TemporaryDirectory() as tmp:
        tmp_dir = Path(tmp)
        raw_path = tmp_dir / raw_upload.name
        raw_path.write_bytes(raw_upload.getbuffer())

        mapping_path = None
        if mapping_upload is not None:
            mapping_path = tmp_dir / mapping_upload.name
            mapping_path.write_bytes(mapping_upload.getbuffer())

        try:
            result = run_rda_workflow(
                raw_file=raw_path,
                mapping_file=mapping_path,
                output_base=OUTPUT_BASE,
                config=config,
                progress=progress,
            )
        except Exception as exc:
            status.update(label="Traitement échoué", state="error", expanded=True)
            st.exception(exc)
        else:
            status.update(label="Traitement terminé", state="complete", expanded=False)
            st.success(f"Fichiers créés dans : {result.output_dir}")

            st.session_state.main_downloads = {
                "zip_data": result.zip_path.read_bytes(),
                "zip_name": result.zip_path.name,
                "adjusted_data": result.adjusted_path.read_bytes(),
                "adjusted_name": result.adjusted_path.name,
                "output_dir": str(result.output_dir),
            }

            col1, col2, col3, col4 = st.columns(4)
            col1.metric("Fichiers créés", len(result.files))
            col2.metric("Chevauchements", len(result.overlaps))
            mismatch_total = int(result.folder_audit["Lignes en écart"].sum()) if not result.folder_audit.empty else 0
            col3.metric("Écarts CSV", mismatch_total)
            unmatched_ids = len(result.unique_mapping_issues)
            col4.metric("IDs non mappés", unmatched_ids)

            tab_summary, tab_adjusted, tab_overlaps, tab_unmatched, tab_audit, tab_files = st.tabs(
                ["Résumé", "Aperçu ajusté", "Chevauchements", "Mapping non trouvé", "Audit du dossier", "Fichiers"]
            )
            with tab_summary:
                st.dataframe(result.dashboard, use_container_width=True, hide_index=True)
            with tab_adjusted:
                st.dataframe(result.adjusted_preview, use_container_width=True, hide_index=True)
            with tab_overlaps:
                if result.overlaps.empty:
                    st.success("Aucun chevauchement détecté.")
                else:
                    st.dataframe(result.overlaps, use_container_width=True, hide_index=True)
            with tab_unmatched:
                if result.unique_mapping_issues.empty:
                    st.success("Aucun client ou collaborateur non mappé détecté.")
                else:
                    st.error("Des clients ou collaborateurs non mappés ont été trouvés. Vérifiez les IDs uniques ci-dessous.")
                    st.dataframe(result.unique_mapping_issues, use_container_width=True, hide_index=True)
                    with st.expander("Détails des lignes source"):
                        st.dataframe(result.mapping_issues, use_container_width=True, hide_index=True)
            with tab_audit:
                st.dataframe(result.folder_audit, use_container_width=True, hide_index=True)
            with tab_files:
                file_rows = [{"Fichier": str(p.relative_to(result.output_dir)), "Taille": p.stat().st_size} for p in result.files]
                st.dataframe(file_rows, use_container_width=True, hide_index=True)


main_downloads = st.session_state.main_downloads
if main_downloads is not None:
    st.success("Resultat principal pret au telechargement.")
    st.caption("Copie creee par application : {}".format(main_downloads["output_dir"]))
    col_zip, col_rda = st.columns(2)
    with col_zip:
        if DESKTOP_MODE:
            if st.button("Télécharger le ZIP complet", type="primary", use_container_width=True, key="save_main_zip"):
                try:
                    saved_main_zip = save_bytes_with_dialog(main_downloads["zip_data"], main_downloads["zip_name"])
                except Exception as exc:
                    st.error(f"Impossible d'enregistrer le ZIP : {exc}")
                else:
                    if saved_main_zip is not None:
                        st.success(f"ZIP enregistré dans : {saved_main_zip}")
        else:
            main_zip_clicked = st.download_button("Télécharger le ZIP complet", data=main_downloads["zip_data"], file_name=main_downloads["zip_name"], mime="application/zip", type="primary", use_container_width=True, key="download_main_zip")
            if main_zip_clicked:
                st.success("Téléchargement envoyé au dossier Téléchargements de votre navigateur. Appuyez sur Ctrl+J pour afficher le fichier. Copie application : {}".format(main_downloads["output_dir"]))
    with col_rda:
        if DESKTOP_MODE:
            if st.button("Enregistrer le RDA ajusté", use_container_width=True, key="save_adjusted_file"):
                try:
                    saved_adjusted = save_bytes_with_dialog(
                        main_downloads["adjusted_data"], main_downloads["adjusted_name"]
                    )
                except Exception as exc:
                    st.error(f"Impossible d'enregistrer le RDA ajusté : {exc}")
                else:
                    if saved_adjusted is not None:
                        st.success(f"RDA ajusté enregistré dans : {saved_adjusted}")
        else:
            adjusted_clicked = st.download_button("Télécharger le RDA ajusté", data=main_downloads["adjusted_data"], file_name=main_downloads["adjusted_name"], use_container_width=True, key="download_adjusted_file")
            if adjusted_clicked:
                st.success("Téléchargement envoyé au dossier Téléchargements de votre navigateur. Appuyez sur Ctrl+J pour afficher le fichier.")

st.divider()
with st.expander("Transfert avec fichier préparé", expanded=False):
    st.caption("À utiliser avec un fichier d'import Nexus déjà préparé. L'app crée un ZIP prêt à importer, génère HAS_map.csv depuis les codes Leistungscode, et adapte les IDs client/collaborateur vers l'OE sélectionnée.")

    package_mapping_upload = st.file_uploader(
        "Fichier de mapping clients/collaborateurs (.xlsx)",
        type=["xlsx"],
        key="package_mapping_file",
        help="Chargez le fichier de mapping pour convertir les IDs client et collaborateur vers l'OE cible sélectionnée.",
    )

    package_import_upload = st.file_uploader(
        "Fichier d'import Nexus préparé",
        type=["csv", "xlsx"],
        key="package_import_file",
        help="CSV avec virgules ou points-virgules accepté. Le ZIP contiendra un CSV en points-virgules avec les IDs mappés vers l'OE sélectionnée.",
    )

    package_oe_label = st.selectbox("OE cible pour l'import", list(OE_MAP.keys()), index=list(OE_MAP.keys()).index(entite_oe), key="package_oe")
    package_name = st.text_input("Nom du ZIP", value="nexus_import_package", key="package_name")
    package_ready = package_mapping_upload is not None and package_import_upload is not None
    package_input_signature = None
    if package_ready:
        signature = hashlib.sha256()
        signature.update(package_mapping_upload.getvalue())
        signature.update(package_import_upload.getvalue())
        signature.update(package_oe_label.encode("utf-8"))
        signature.update(package_name.encode("utf-8"))
        package_input_signature = signature.hexdigest()

    create_package_clicked = st.button(
        "Créer les fichiers du package",
        type="primary",
        disabled=not package_ready,
        key="create_nexus_package",
    )

    if create_package_clicked:
        try:
            package_zip, package_zip_name = build_nexus_package_zip(
                mapping_file=package_mapping_upload,
                import_file=package_import_upload,
                oe_label=package_oe_label,
                oe_value=OE_MAP[package_oe_label],
                package_name=package_name,
            )
        except Exception as exc:
            st.session_state.nexus_package_download = None
            st.error("Impossible de créer le package.")
            st.exception(exc)
        else:
            st.session_state.nexus_package_download = {
                "zip_data": package_zip,
                "zip_name": package_zip_name,
                "input_signature": package_input_signature,
            }
            st.success("Les fichiers du package sont prêts. Vous pouvez maintenant enregistrer le ZIP.")

    package_download = st.session_state.nexus_package_download
    if package_download is not None and package_download["input_signature"] != package_input_signature:
        st.session_state.nexus_package_download = None
        package_download = None

    if package_download is not None:
        st.markdown("#### Package généré")
        st.caption(f"Fichier prêt : {package_download['zip_name']}")
        if DESKTOP_MODE:
            if st.button("Enregistrer le ZIP d'import Nexus", type="primary", key="save_nexus_package"):
                try:
                    saved_package_path = save_bytes_with_dialog(
                        package_download["zip_data"], package_download["zip_name"]
                    )
                except Exception as exc:
                    st.error(f"Impossible d'enregistrer le ZIP : {exc}")
                else:
                    if saved_package_path is not None:
                        st.success(f"ZIP enregistré dans : {saved_package_path}")
            st.caption("Une fenêtre Windows vous demandera où enregistrer le ZIP.")
        else:
            prepared_zip_clicked = st.download_button(
                "Télécharger le ZIP d'import Nexus",
                data=package_download["zip_data"],
                file_name=package_download["zip_name"],
                mime="application/zip",
                type="primary",
                key="download_nexus_package",
            )
            if prepared_zip_clicked:
                st.success("Téléchargement envoyé au dossier Téléchargements de votre navigateur. Appuyez sur Ctrl+J pour afficher le fichier.")

    if not package_ready:
        st.session_state.nexus_package_download = None
        missing_package_inputs = []
        if package_mapping_upload is None:
            missing_package_inputs.append("fichier de mapping")
        if package_import_upload is None:
            missing_package_inputs.append("fichier d'import Nexus")
        st.info(f"Chargez le(s) fichier(s) suivant(s) pour créer le ZIP prêt à importer : {', '.join(missing_package_inputs)}.")
