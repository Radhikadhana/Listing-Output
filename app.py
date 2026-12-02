"""
GED Listing Output Automation
=============================

Run with:  streamlit run app.py

Flow:  Select region -> Select marketplace -> Upload Input ->
       (optional) Ecom Tracker / Category / Image -> Run -> Download

Rules implemented (from the PUMA Listing Automation prompt):
- Region and marketplace are mandatory; Tiktok is offered for MY only.
- Input is mandatory. Missing region / marketplace / Input stops the run with a
  validation message, in that order.
- Ecom Tracker, Category and Image are optional: a missing file is treated as a
  blank data source and never raises an error.
- The selected region and marketplace are kept between interactions and are used
  for processing.
- The Download button appears (centred) only after a successful run.
- Output file names: "Lazada PH_Output.xlsx", "Shopee SG_Output.xlsx",
  "Zalora MY_Output.xlsx", ..., "TiktokMY_Output.xlsx".

All mapping logic lives in processors.py.
"""

import io
import os
import tempfile
import traceback

import streamlit as st

from processors import PROCESSORS, write_output_workbook

REGIONS = ["SG", "MY", "PH"]
ALL_MARKETPLACES = ["Lazada", "Shopee", "Zalora", "Tiktok"]
FILE_TYPES = ["xlsx", "csv"]

st.set_page_config(page_title="GED Listing Output Automation", layout="wide")

for key, default in (
    ("region", None), ("marketplace", None),
    ("output_bytes", None), ("output_filename", None),
    ("status_message", None), ("status_kind", None), ("traceback", None),
):
    st.session_state.setdefault(key, default)


def clear_output():
    """A change to any selection or upload invalidates a previously generated file."""
    st.session_state.output_bytes = None
    st.session_state.output_filename = None


def output_filename(marketplace, region):
    if marketplace == "Tiktok":
        return "TiktokMY_Output.xlsx"
    return f"{marketplace} {region}_Output.xlsx"


# ----------------------------------------------------------------------------
# Left sidebar
# ----------------------------------------------------------------------------
with st.sidebar:
    st.title("GED Listing Output Automation")

    st.subheader("Select region")
    choice = st.selectbox(
        "Select region",
        ["-- Select --"] + REGIONS,
        index=0 if st.session_state.region is None else REGIONS.index(st.session_state.region) + 1,
        label_visibility="collapsed",
    )
    new_region = None if choice == "-- Select --" else choice
    if new_region != st.session_state.region:
        st.session_state.region = new_region
        clear_output()
    # Tiktok exists for MY only
    if st.session_state.region != "MY" and st.session_state.marketplace == "Tiktok":
        st.session_state.marketplace = None

    st.subheader("Marketplace")
    marketplaces = [m for m in ALL_MARKETPLACES if m != "Tiktok" or st.session_state.region == "MY"]
    for mp in marketplaces:
        selected = st.session_state.marketplace == mp
        if st.button(mp, key=f"mp_{mp}", use_container_width=True, type="primary" if selected else "secondary"):
            st.session_state.marketplace = mp
            clear_output()
            st.rerun()

    input_file = ecom_file = category_file = image_file = None
    if st.session_state.marketplace:
        st.subheader("File Uploads")
        input_file = st.file_uploader("Input (Mandatory)", type=FILE_TYPES, key="up_input", on_change=clear_output)
        ecom_file = st.file_uploader("Ecom Tracker (Optional)", type=FILE_TYPES, key="up_ecom", on_change=clear_output)
        category_file = st.file_uploader("Category (Optional)", type=FILE_TYPES, key="up_category", on_change=clear_output)
        image_file = st.file_uploader("Image (Optional)", type=FILE_TYPES, key="up_image", on_change=clear_output)

    run_clicked = st.button("Run", type="primary", use_container_width=True)

# ----------------------------------------------------------------------------
# Main area
# ----------------------------------------------------------------------------
st.header("GED Listing Output Automation")
c1, c2 = st.columns(2)
c1.metric("Selected Region", st.session_state.region or "Not selected")
c2.metric("Selected Marketplace", st.session_state.marketplace or "Not selected")
st.divider()

if run_clicked:
    st.session_state.update(status_message=None, status_kind=None, traceback=None)
    clear_output()

    if not st.session_state.region:
        st.session_state.status_message = "Please select a region before running."
        st.session_state.status_kind = "error"
    elif not st.session_state.marketplace:
        st.session_state.status_message = "Please select a marketplace before running."
        st.session_state.status_kind = "error"
    elif input_file is None:
        st.session_state.status_message = "The Input file is required. Please upload it before running."
        st.session_state.status_kind = "error"
    else:
        # Optional files that were not uploaded are passed as None; every processor
        # treats None as a blank data source.
        try:
            with st.spinner("Generating output..."):
                processor = PROCESSORS[st.session_state.marketplace]
                headers, rows = processor(input_file, ecom_file, category_file, image_file, st.session_state.region)
                with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as tmp:
                    tmp_path = tmp.name
                write_output_workbook(headers, rows, tmp_path)
                with open(tmp_path, "rb") as f:
                    st.session_state.output_bytes = f.read()
                os.remove(tmp_path)
            st.session_state.output_filename = output_filename(
                st.session_state.marketplace, st.session_state.region)
            st.session_state.status_message = (
                f"Output generated successfully: {len(rows)} rows "
                f"({st.session_state.marketplace} {st.session_state.region}).")
            st.session_state.status_kind = "success"
        except NotImplementedError as e:
            st.session_state.status_message = str(e)
            st.session_state.status_kind = "warning"
        except Exception:
            st.session_state.status_message = (
                "The output could not be generated because of an unexpected processing error. "
                "Please check that the uploaded files match the expected format and try again.")
            st.session_state.status_kind = "error"
            st.session_state.traceback = traceback.format_exc()

if st.session_state.status_message:
    show = {"success": st.success, "warning": st.warning, "error": st.error}.get(st.session_state.status_kind, st.info)
    show(st.session_state.status_message)
    if st.session_state.status_kind == "error" and st.session_state.traceback:
        with st.expander("Technical details"):
            st.code(st.session_state.traceback)

if st.session_state.output_bytes:
    st.divider()
    _, centre, _ = st.columns([1, 2, 1])
    with centre:
        st.download_button(
            "Download",
            data=st.session_state.output_bytes,
            file_name=st.session_state.output_filename,
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
            type="primary",
        )
