"""Data Tools - Streamlit UI. Run locally with:  streamlit run app.py"""
import gc
import hmac
import io
import tempfile
import time
import zipfile
from pathlib import Path

import streamlit as st

from tools import TOOLS, run_tool, safe_name
from dual_crm_recycle import show_dual_crm_recycle_page
from db_page import show_database_page
from crm_analysis import save_crm_data, show_crm_analysis_page
from vendor_app import show_vendor_page

st.set_page_config(page_title="Data Tools", layout="centered")


def human(n):
    for unit in ("B", "KB", "MB", "GB"):
        if n < 1024 or unit == "GB":
            return f"{n:.0f} {unit}" if unit == "B" else f"{n:.1f} {unit}"
        n /= 1024


# ---------------------------------------------------------------------
# Password gate (the password lives in the app's Secrets, not in the code)
# ---------------------------------------------------------------------
def require_login():
    try:
        expected = str(st.secrets["APP_PASSWORD"])
    except Exception:
        expected = ""
    if not expected:
        st.error("No password is set. Add APP_PASSWORD in the app's Secrets settings, then reload.")
        st.stop()
    if st.session_state.get("ok"):
        return

    st.title("Data Tools")
    with st.form("login"):
        pw = st.text_input("Password", type="password")
        go = st.form_submit_button("Log in")
    if go:
        if hmac.compare_digest(pw.encode(), expected.encode()):
            st.session_state["ok"] = True
            st.rerun()
        else:
            time.sleep(1)  # slows down guessing
            st.error("Wrong password.")
    st.stop()


# ---------------------------------------------------------------------
# Running a tool
# ---------------------------------------------------------------------
def process(key, spec, values):
    """Save uploads to a temp folder, run the tool, return outputs as bytes."""
    with tempfile.TemporaryDirectory() as tmp:
        tmp = Path(tmp)
        out = tmp / "out"
        out.mkdir(parents=True)
        args = {}
        for f in spec["fields"]:
            v = values[f["name"]]
            if f["kind"] == "text":
                args[f["name"]] = (v or "").strip()
                continue
            if f["kind"] == "check":
                args[f["name"]] = bool(v)
                continue
            
            # Check if user uploaded a file, skipped it, or wants the default path
            if f["kind"] == "file":
                if v == "__SKIP__":
                    args[f["name"]] = None
                elif v is not None:
                    # User uploaded a file
                    folder = tmp / "in" / f["name"]
                    folder.mkdir(parents=True, exist_ok=True)
                    path = folder / safe_name(v.name)
                    path.write_bytes(v.getbuffer())
                    args[f["name"]] = path
                    
                    # Save CRM data for analysis
                    if f["name"] == "crm":
                        from tools import read_file
                        try:
                            df = read_file(path)
                            save_crm_data(df, v.name)
                        except:
                            pass
                elif f.get("default"):
                    # Use default file path
                    default_path = Path(f["default"])
                    if default_path.exists():
                        args[f["name"]] = default_path
                    else:
                        raise ValueError(f"Default file not found: {default_path}")
                elif f.get("optional"):
                    args[f["name"]] = None
                else:
                    raise ValueError(f"Missing required file: {f['label']}")
            else:  # kind == "files" (multiple files)
                if v and len(v) > 0:
                    # User uploaded files
                    folder = tmp / "in" / f["name"]
                    folder.mkdir(parents=True, exist_ok=True)
                    saved = []
                    for i, u in enumerate(v):
                        path = folder / safe_name(u.name)
                        if path.exists():  # two uploads with the same name
                            path = folder / f"{i}_{path.name}"
                        path.write_bytes(u.getbuffer())
                        saved.append(path)
                    args[f["name"]] = saved
                else:
                    raise ValueError(f"Missing required files: {f['label']}")
        
        ok, log = run_tool(key, args, out)
        files = {p.relative_to(out).as_posix(): p.read_bytes() for p in sorted(out.rglob("*")) if p.is_file()}
    gc.collect()
    return {"ok": ok, "log": log, "files": files}


def make_zip(files):
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in files.items():
            z.writestr(name, data)
    return buf.getvalue()


def show_results(key):
    res = st.session_state.get("results", {}).get(key)
    if not res:
        return
    st.divider()
    if res["ok"]:
        st.success(f"Finished. {len(res['files'])} output file(s).")
    else:
        st.error("Stopped with an error. Open the log below to see what went wrong.")

    files = res["files"]
    total = sum(len(d) for d in files.values())
    if len(files) > 1 and total <= 60 * 1024 * 1024:  # a ZIP of big results would double the memory use
        st.download_button("Download everything (ZIP)", make_zip(files), file_name=f"{key}_results.zip",
                           mime="application/zip", key=f"zip_{key}")
    for i, (name, data) in enumerate(files.items()):
        left, right = st.columns([4, 1])
        left.write(f"{name}  ·  {human(len(data))}")
        right.download_button("Download", data, file_name=Path(name).name, key=f"dl_{key}_{i}")

    with st.expander("Log", expanded=not res["ok"]):
        st.code(res["log"] or "(empty)", language=None)
    if st.button("Clear results", key=f"clear_{key}"):
        del st.session_state["results"][key]
        st.rerun()


# ---------------------------------------------------------------------
# Page
# ---------------------------------------------------------------------
require_login()

with st.sidebar:
    if st.button("Log out"):
        st.session_state.clear()
        st.rerun()
    
    st.divider()
    page = st.radio(
        "Select Page",
        ["Data Tools", "Dual CRM Recycle", "CRM Analysis", "Database Viewer", "Vendor Comparison"],
    )

if page == "Data Tools":
    st.title("Data Tools")
    st.caption("Upload your files, set the options and press Run. Results stay in this browser session only "
               "and disappear when you close the page.")

    keys = list(TOOLS)
    tabs = st.tabs([TOOLS[k]["title"] for k in keys])

    for key, tab in zip(keys, tabs):
        spec = TOOLS[key]
        with tab:
            st.write(spec["desc"])
            with st.form(f"form_{key}"):
                values = {}
                for f in spec["fields"]:
                    wid = f"{key}_{f['name']}"
                    if f["kind"] == "text":
                        values[f["name"]] = st.text_input(f["label"], value=f["default"], help=f.get("hint"), key=wid)
                    elif f["kind"] == "check":
                        values[f["name"]] = st.checkbox(f["label"], value=f.get("default", False),
                                                        help=f.get("hint"), key=wid)
                    else:
                        types = [e.strip().lstrip(".") for e in f["accept"].split(",") if e.strip()]
                        
                        # For optional single file uploads, add a Skip checkbox
                        skip_filter = False
                        if f["kind"] == "file" and f.get("optional"):
                            skip_filter = st.checkbox(
                                f"Skip {f['label']} (don't upload / disable filter)",
                                value=False,
                                key=f"skip_{wid}",
                            )
                        if skip_filter:
                            st.caption(f"Skipped: {f['label']}")
                            values[f["name"]] = "__SKIP__"
                        # For single file uploads with default path, add checkbox to use default
                        elif f["kind"] == "file" and f.get("default"):
                            default_path = Path(f["default"])
                            use_default = st.checkbox(
                                f"Use default file: {default_path.name}", 
                                value=True, 
                                key=f"use_default_{wid}"
                            )
                            if use_default:
                                st.info(f"Using default: {default_path}")
                                values[f["name"]] = None  # Will use default in process()
                            else:
                                values[f["name"]] = st.file_uploader(
                                    f"Or upload a different file", 
                                    type=types, 
                                    key=wid
                                )
                        else:
                            label = f"{f['label']} (optional)" if f.get("optional") else f["label"]
                            values[f["name"]] = st.file_uploader(
                                label, 
                                type=types, 
                                accept_multiple_files=(f["kind"] == "files"), 
                                key=wid
                            )
                submitted = st.form_submit_button(f"Run {spec['title']}")

            if submitted:
                # Check for missing required files (only those without defaults)
                missing = []
                for f in spec["fields"]:
                    if f["kind"] not in ("text", "check"):
                        if f["kind"] == "file" and (f.get("default") or f.get("optional") or values[f["name"]] == "__SKIP__"):
                            # Has default, is optional, or explicitly skipped
                            continue
                        if not values[f["name"]]:
                            missing.append(f["label"])
                
                if missing:
                    st.error("Missing file: " + ", ".join(missing))
                else:
                    with st.spinner("Processing your files..."):
                        st.session_state.setdefault("results", {})[key] = process(key, spec, values)
            show_results(key)
elif page == "Dual CRM Recycle":
    show_dual_crm_recycle_page()
elif page == "CRM Analysis":
    show_crm_analysis_page()
elif page == "Vendor Comparison":
    show_vendor_page()
else:
    show_database_page()
