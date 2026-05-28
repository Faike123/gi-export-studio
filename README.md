# GI Export Studio

Deployable Streamlit app for GI data exports.

Current build:

* SAMP style import
* Testing schedule matrix export
* IGNE styled Excel workbook
* Metadata block rows 1 to 5
* Main schedule grid starts at row 7

Future build:

* Flowfinity ZIP import
* AGS import
* AGS export
* QA reports

Run locally:

python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
streamlit run app.py
