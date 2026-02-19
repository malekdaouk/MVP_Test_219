import streamlit as st
from main import run_pipeline

st.set_page_config(page_title="Proposal Generator", layout="centered")

st.title("Portfolio Proposal Generator")

st.write("Upload both required files to generate the proposal.")

# ---------------------------

# FILE UPLOADS

# ---------------------------

master_file = st.file_uploader("Upload Portfolio Spreadsheet", type=["xlsx"])
sector_file = st.file_uploader("Upload Sector Mapping File", type=["xlsx"])

# ---------------------------

# RUN PIPELINE

# ---------------------------

if master_file and sector_file:

```
if st.button("Generate Report"):

    with st.spinner("Running analytics and building report..."):
        ppt_bytes = run_pipeline(master_file, sector_file)

    st.success("Report Ready")

    st.download_button(
        label="Download Report",
        data=ppt_bytes,
        file_name="Proposal_Report.pptx",
        mime="application/vnd.openxmlformats-officedocument.presentationml.presentation"
    )
```
