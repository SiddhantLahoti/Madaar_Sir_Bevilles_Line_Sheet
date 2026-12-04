import importlib
import re
import tempfile
from pathlib import Path
import pandas as pd
import streamlit as st
 
import extractor
 
ROOT = Path(__file__).resolve().parent
TEMPLATE_PATH = ROOT / "template.xlsx"
MAPPINGS_PATH = ROOT / "mappings.json"
 
 
def _safe_name(name: str) -> str:
    return re.sub(r'[\\/*?:"<>|]+', "_", name).strip() or "style"
 
 
def _simple_mapping_ui(title: str, key: str, mappings: dict) -> dict:
    st.subheader(f"{title} Mappings")
    df = pd.DataFrame(
        extractor.section_to_rows(mappings, key),
        columns=["Source Value", "Target Option"],
    )
    edited = st.data_editor(
        df,
        num_rows="dynamic",
        use_container_width=True,
        key=f"tbl_{key}",
    )
    if st.button(f"Save {title}", key=f"btn_{key}"):
        mappings[key] = extractor.rows_to_section(edited.fillna("").to_dict(orient="records"))
        extractor.save_mappings(MAPPINGS_PATH, mappings)
        st.success(f"{title} mappings saved.")
    return mappings
 
 
def _metal_mapping_ui(mappings: dict) -> dict:
    st.subheader("Metal Mappings")
    rows = mappings.get("metal", [])
    df = pd.DataFrame(rows, columns=["Column H", "Column I", "Target Option"])
    edited = st.data_editor(
        df,
        num_rows="dynamic",
        use_container_width=True,
        key="tbl_metal",
    )
    if st.button("Save Metal", key="btn_metal"):
        cleaned = []
        for r in edited.fillna("").to_dict(orient="records"):
            h_val = str(r.get("Column H") or "").strip()
            i_val = str(r.get("Column I") or "").strip()
            t_val = str(r.get("Target Option") or "").strip()
            if h_val or i_val:
                cleaned.append({
                    "Column H": h_val,
                    "Column I": i_val,
                    "Target Option": t_val,
                })
        mappings["metal"] = cleaned
        extractor.save_mappings(MAPPINGS_PATH, mappings)
        st.success("Metal mappings saved.")
    return mappings
 
 
def main():
    st.set_page_config(page_title="File A → File B Extractor", layout="wide")
    st.title("File A → File B Extractor")
 
    importlib.reload(extractor)
    mappings = extractor.load_mappings(MAPPINGS_PATH)
 
    tab1, tab2 = st.tabs(["Extract & Generate", "Mappings"])
 
    with tab1:
        if not TEMPLATE_PATH.exists():
            st.error("`template.xlsx` was not found in the project root.")
            return
 
        uploaded = st.file_uploader("Upload File A (.xlsx)", type=["xlsx", "xlsm"])
        if uploaded and st.button("Generate ZIP", type="primary"):
            progress_bar = st.progress(0.0, text="Starting extraction...")
 
            def on_progress(pct: float, msg: str) -> None:
                progress_bar.progress(min(max(pct, 0.0), 1.0), text=msg)
 
            with tempfile.TemporaryDirectory() as tmp:
                file_a_path = Path(tmp) / _safe_name(uploaded.name)
                file_a_path.write_bytes(uploaded.getvalue())
 
                zip_bytes, summary, notes = extractor.process_all_styles_to_zip(
                    file_a_path=file_a_path,
                    template_path=TEMPLATE_PATH,
                    mappings=mappings,
                    progress_callback=on_progress,
                )
 
            if not summary:
                progress_bar.empty()
                st.warning("No 'New style #' headers with style numbers found.")
                return
 
            progress_bar.progress(1.0, text=f"Done! Generated {len(summary)} workbook(s).")
            st.success(f"Generated {len(summary)} workbook(s).")
            st.dataframe(pd.DataFrame(summary), use_container_width=True)
            st.download_button(
                "Download All (ZIP)",
                data=zip_bytes,
                file_name="styles_output.zip",
                mime="application/zip",
            )
 
            if notes:
                st.warning("Warnings / Unmapped Values")
                for n in notes:
                    st.write(f"- {n}")
 
    with tab2:
        mappings = _simple_mapping_ui("Shape", "shape", mappings)
        st.divider()
        mappings = _simple_mapping_ui("Stone", "stone", mappings)
        st.divider()
        mappings = _simple_mapping_ui("Category", "category", mappings)
        st.divider()
        mappings = _metal_mapping_ui(mappings)
 
 
if __name__ == "__main__":
    main()