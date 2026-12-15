"""Dual CRM Recycle page: recycle list files against two CRM files, optional state filter, and duplicate checks."""
import gc
import importlib
import io
import tempfile
import zipfile
from pathlib import Path

import pandas as pd
import streamlit as st

import tools as _tools

if not all(
    hasattr(_tools, _name)
    for _name in ("US_STATE_CODES", "run_callable_with_log", "run_re_dual_crm", "safe_name")
):
    _tools = importlib.reload(_tools)

US_STATE_CODES = _tools.US_STATE_CODES
run_callable_with_log = _tools.run_callable_with_log
run_re_dual_crm = _tools.run_re_dual_crm
safe_name = _tools.safe_name

FILLES_DIR = Path(__file__).parent / "filles"
DEFAULT_AM_EXCEL = FILLES_DIR / "Answer Machine Calls.xlsx"
DEFAULT_ZIP_CSV = FILLES_DIR / "MLA ZIP_Targeting.csv"
DEFAULT_DNC_XLSX = FILLES_DIR / "DNC.xlsx"


def _human(n):
    """Format byte size into human-readable units."""
    for unit in ("B", "KB", "MB", "GB"):
        if n < 1024 or unit == "GB":
            return f"{n:.0f} {unit}" if unit == "B" else f"{n:.1f} {unit}"
        n /= 1024


def _make_zip(files):
    """Pack output files dict {rel_path: bytes} into an in-memory ZIP."""
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in files.items():
            z.writestr(name, data)
    return buf.getvalue()


def _save_upload(upload, folder, idx=None):
    """Write a Streamlit UploadedFile to disk and return its Path."""
    folder.mkdir(parents=True, exist_ok=True)
    path = folder / safe_name(upload.name)
    if path.exists() and idx is not None:
        path = folder / f"{idx}_{path.name}"
    path.write_bytes(upload.getbuffer())
    return path


def _resolve_optional_ref(upload, use_default, default_path, folder):
    """Resolve an optional reference file from upload or default path."""
    if use_default:
        return default_path if default_path.exists() else None
    if upload is not None:
        return _save_upload(upload, folder)
    return None


def _render_results():
    """Render Dual CRM Recycle results, metrics, breakdown table, and downloads."""
    res = st.session_state.get("dual_crm_recycle_result")
    if not res:
        return

    st.divider()
    files = res["files"]
    if res["ok"]:
        st.success(f"Finished. {len(files)} output file(s).")
    else:
        st.error("Stopped with an error. Open the log below to see what went wrong.")

    summary = res.get("summary") or {}
    totals = summary.get("totals") or {}
    crm_stats = summary.get("crm_stats") or {}

    if summary:
        c1, c2, c3, c4 = st.columns(4)
        c1.metric("Input Leads", f"{totals.get('raw_recyclable', 0):,}")
        c2.metric(
            "Removed by CRMs",
            f"{totals.get('crm_total', 0):,}",
            help=(
                f"CRM 1 only: {totals.get('crm1_only', 0):,} | "
                f"CRM 2 only: {totals.get('crm2_only', 0):,} | "
                f"Both CRMs: {totals.get('both_crms', 0):,}"
            ),
        )
        c3.metric(
            "List Duplicates",
            f"{totals.get('list_dups_total', 0):,}",
            help=(
                f"Within lists: {totals.get('dup_in_list', 0):,} | "
                f"Across lists: {totals.get('dup_across_lists', 0):,}"
            ),
        )
        c4.metric("Final Clean", f"{totals.get('final_clean', 0):,}")

        st.caption(
            f"CRM Reference Loaded — CRM 1: {crm_stats.get('crm1_unique', 0):,} unique | "
            f"CRM 2: {crm_stats.get('crm2_unique', 0):,} unique | "
            f"Overlap between CRMs: {crm_stats.get('crm_overlap', 0):,} | "
            f"Combined CRM exclusion: {crm_stats.get('crm_combined', 0):,}"
        )

        allowed = summary.get("allowed_states") or []
        if allowed:
            st.caption(f"State Filter Active (ONLY): {', '.join(allowed)}")

        per_file = summary.get("per_file") or []
        if per_file:
            st.subheader("Duplicate & Filter Breakdown")
            rows = []
            for row in per_file:
                rows.append({
                    "List": row.get("list_name", ""),
                    "Input Leads": row.get("raw_recyclable", 0),
                    "Excluded by State": row.get("filtered_out_by_state", 0),
                    "PA Separated": row.get("PA", 0),
                    "CRM 1 Only": row.get("crm1_only", 0),
                    "CRM 2 Only": row.get("crm2_only", 0),
                    "Both CRMs": row.get("both_crms", 0),
                    "AM/DNC": row.get("am_dnc_only", 0),
                    "List Dups": row.get("list_dups_total", 0),
                    "Invalid Phone": row.get("invalid_phone", 0),
                    "Invalid ZIP": row.get("invalid_zip", 0),
                    "Final Clean": row.get("final_clean", 0),
                })
            st.dataframe(pd.DataFrame(rows), use_container_width=True, hide_index=True)

    total_bytes = sum(len(d) for d in files.values())
    if len(files) > 1 and total_bytes <= 60 * 1024 * 1024:
        st.download_button(
            "Download everything (ZIP)",
            _make_zip(files),
            file_name="dual_crm_recycle_results.zip",
            mime="application/zip",
            key="dcr_zip",
        )

    for i, (name, data) in enumerate(files.items()):
        left, right = st.columns([4, 1])
        left.write(f"{name}  ·  {_human(len(data))}")
        right.download_button("Download", data, file_name=Path(name).name, key=f"dcr_dl_{i}")

    with st.expander("Processing Log", expanded=not res["ok"]):
        st.code(res["log"] or "(empty)", language=None)

    if st.button("Clear results", key="dcr_clear"):
        del st.session_state["dual_crm_recycle_result"]
        st.rerun()


def show_dual_crm_recycle_page():
    """Render the Dual CRM Recycle page."""
    st.title("Dual CRM Recycle")
    st.caption(
        "Recycle multiple list files against two CRM files, optionally filter to keep only specific states, "
        "and check/remove duplicates within and across lists."
    )

    st.subheader("1. List Files")
    lists = st.file_uploader(
        "List files (.txt, .csv, .xlsx — select several)",
        type=["txt", "csv", "xlsx", "xls"],
        accept_multiple_files=True,
        key="dcr_lists",
    )
    combine = st.checkbox(
        "Combine all lists into one combined list output",
        value=False,
        key="dcr_combine",
        help="Checked: every selected list file is merged and processed as a single list. Unchecked: each list file is processed separately.",
    )

    st.subheader("2. CRM Files (Numbers found in either CRM are removed)")
    col1, col2 = st.columns(2)
    with col1:
        crm1 = st.file_uploader(
            "CRM File 1 (required)",
            type=["csv", "xlsx", "xls", "xlsm"],
            key="dcr_crm1",
        )
    with col2:
        crm2 = st.file_uploader(
            "CRM File 2 (second CRM)",
            type=["csv", "xlsx", "xls", "xlsm"],
            key="dcr_crm2",
        )

    st.subheader("3. State Filter & Duplicate Check")
    allowed_states = st.multiselect(
        "Filter by State — keep ONLY selected state(s) (leave empty for ALL states)",
        options=US_STATE_CODES,
        default=[],
        key="dcr_states",
        help="If you pick one or more states, ONLY records from those states are kept. Leave empty to keep all states (PA is separated into its own file).",
    )
    remove_list_dups = st.checkbox(
        "Check and remove duplicate phone numbers within & across lists",
        value=True,
        key="dcr_remove_dups",
        help="Keeps the first occurrence of each phone number and removes duplicates inside a list or across multiple lists.",
    )
    save_dups_report = st.checkbox(
        "Export removed duplicates report CSV (with duplicate_reason)",
        value=True,
        key="dcr_save_dups",
    )

    with st.expander("Reference Files & Output Options (AM, DNC, ZIP, Split format)", expanded=False):
        am_txt = st.file_uploader(
            "Answer Machine Calls (.txt, optional)",
            type=["txt", "csv"],
            key="dcr_am_txt",
        )

        use_default_am_xl = st.checkbox(
            f"Use default {DEFAULT_AM_EXCEL.name}",
            value=DEFAULT_AM_EXCEL.exists(),
            key="dcr_use_def_am_xl",
        )
        am_excel = None
        if use_default_am_xl and DEFAULT_AM_EXCEL.exists():
            st.info(f"Using default: {DEFAULT_AM_EXCEL}")
        else:
            am_excel = st.file_uploader(
                "Answer Machine Calls (Excel, optional)",
                type=["xlsx", "xls", "xlsm"],
                key="dcr_am_xl",
            )

        use_default_zip = st.checkbox(
            f"Use default {DEFAULT_ZIP_CSV.name}",
            value=DEFAULT_ZIP_CSV.exists(),
            key="dcr_use_def_zip",
        )
        zip_file = None
        if use_default_zip and DEFAULT_ZIP_CSV.exists():
            st.info(f"Using default: {DEFAULT_ZIP_CSV}")
        else:
            zip_file = st.file_uploader(
                "ZIP targeting file (.csv, optional)",
                type=["csv"],
                key="dcr_zip_file",
            )

        use_default_dnc = st.checkbox(
            f"Use default {DEFAULT_DNC_XLSX.name}",
            value=DEFAULT_DNC_XLSX.exists(),
            key="dcr_use_def_dnc",
        )
        dnc_file = None
        if use_default_dnc and DEFAULT_DNC_XLSX.exists():
            st.info(f"Using default: {DEFAULT_DNC_XLSX}")
        else:
            dnc_file = st.file_uploader(
                "DNC list (Excel, optional)",
                type=["xlsx", "xls", "xlsm"],
                key="dcr_dnc_file",
            )

        name_format = st.text_input(
            "Split file name format",
            value="{}.csv",
            key="dcr_fmt",
            help="The list ID is added in front automatically. Must contain {}.",
        )

    if st.button("Run Dual CRM Recycle", type="primary", key="dcr_run"):
        missing = []
        if not lists:
            missing.append("List files")
        if crm1 is None:
            missing.append("CRM File 1")

        if missing:
            st.error("Missing required upload: " + ", ".join(missing))
        else:
            if crm2 is None:
                st.info("Running with CRM File 1 only (CRM File 2 not uploaded).")
            with st.spinner("Processing lists against CRMs..."):
                with tempfile.TemporaryDirectory() as tmp:
                    tmp_path = Path(tmp)
                    out = tmp_path / "out"
                    out.mkdir(parents=True)

                    saved_lists = [
                        _save_upload(u, tmp_path / "in" / "lists", idx=i)
                        for i, u in enumerate(lists)
                    ]
                    crm1_path = _save_upload(crm1, tmp_path / "in" / "crm1")
                    crm2_path = _save_upload(crm2, tmp_path / "in" / "crm2") if crm2 is not None else None
                    am_txt_path = _save_upload(am_txt, tmp_path / "in" / "am_txt") if am_txt is not None else None
                    am_xl_path = _resolve_optional_ref(am_excel, use_default_am_xl, DEFAULT_AM_EXCEL, tmp_path / "in" / "am_excel")
                    zip_path = _resolve_optional_ref(zip_file, use_default_zip, DEFAULT_ZIP_CSV, tmp_path / "in" / "zip")
                    dnc_path = _resolve_optional_ref(dnc_file, use_default_dnc, DEFAULT_DNC_XLSX, tmp_path / "in" / "dnc")

                    args = {
                        "lists": saved_lists,
                        "combine": bool(combine),
                        "crm1": crm1_path,
                        "crm2": crm2_path,
                        "am_txt": am_txt_path,
                        "am_excel": am_xl_path,
                        "zip_file": zip_path,
                        "dnc": dnc_path,
                        "allowed_states": list(allowed_states),
                        "remove_list_dups": bool(remove_list_dups),
                        "save_duplicates_report": bool(save_dups_report),
                        "name_format": (name_format or "{}.csv").strip(),
                    }

                    ok, log, summary = run_callable_with_log(run_re_dual_crm, args, out)
                    out_files = {
                        p.relative_to(out).as_posix(): p.read_bytes()
                        for p in sorted(out.rglob("*"))
                        if p.is_file()
                    }
                gc.collect()
                st.session_state["dual_crm_recycle_result"] = {
                    "ok": ok,
                    "log": log,
                    "files": out_files,
                    "summary": summary,
                }

    _render_results()
