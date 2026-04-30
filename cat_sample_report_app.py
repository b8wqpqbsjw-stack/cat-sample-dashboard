import io
import os
import re
import shutil
from datetime import datetime
from pathlib import Path

import pandas as pd
import plotly.express as px
import streamlit as st

# Optional / lazy imports
try:
    import pdfplumber
except ImportError:
    pdfplumber = None
try:
    from pdf2image import convert_from_bytes
    import pytesseract
except ImportError:
    convert_from_bytes = None
    pytesseract = None

import msal
import requests

st.set_page_config(page_title="CAT Fluid Sample Report Processor", layout="wide")

PROCESSED_DIR = Path("processed")
PROCESSED_DIR.mkdir(exist_ok=True)

# ---------- Parsing helpers ----------
def extract_text(pdf_bytes: bytes) -> str:
    text = ""
    if pdfplumber is not None:
        try:
            with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
                text = "\n".join((p.extract_text() or "") for p in pdf.pages)
        except Exception:
            text = ""
    if len(text.strip()) < 200 and convert_from_bytes and pytesseract:
        try:
            images = convert_from_bytes(pdf_bytes, dpi=250)
            ocr = []
            for img in images:
                ocr.append(pytesseract.image_to_string(img))
            text = "\n".join(ocr)
        except Exception as e:
            st.warning(f"OCR fallback failed: {e}")
    return text

def detect_type(text: str) -> str:
    t = text.upper()
    # Priority: FUEL > COOLANT/RADIATOR > ENGINE/GENSET (Oil)
    if re.search(r"\bFUEL\b", t) and ("BULK TANK" in t or "FUEL FOR" in t or "BK FUEL" in t or "FUEL ANALYSIS" in t):
        return "Fuel"
    if "RADIATOR" in t or "COOLANT ANALYSIS" in t or re.search(r"\bCOOLANT\b", t):
        return "Coolant"
    if "ENGINE" in t or "GENSET" in t or "OIL ANALYSIS" in t:
        return "Oil"
    return "Unknown"

def parse_field(pattern, text, default="Unknown", flags=re.IGNORECASE):
    m = re.search(pattern, text, flags)
    return m.group(1).strip() if m else default

def normalize_date(raw: str) -> str:
    raw = (raw or "").strip()
    if not raw or raw == "Unknown":
        return "Unknown"
    for fmt in ("%d-%b-%y", "%d-%b-%Y", "%m/%d/%Y", "%Y-%m-%d"):
        try:
            return datetime.strptime(raw, fmt).strftime("%m-%d-%Y")
        except ValueError:
            continue
    return raw

def parse_status(text: str) -> str:
    for tag in ["No Action Required", "Monitor Compartment", "Action Required", "Resample"]:
        if tag.lower() in text.lower():
            return tag
    return "Unknown"

def parse_report(text: str) -> dict:
    return {
        "equip_num":      parse_field(r"EQUIP\s*NUM[:\s]+([^\n]+?)(?:\s{2,}|CAT\b|SERIAL|$)", text),
        "sample_type":    detect_type(text),
        "interpreted_on": normalize_date(parse_field(r"Interpreted\s*On[:\s]+([0-9]{1,2}-[A-Za-z]{3}-[0-9]{2,4})", text)),
        "serial_number":  parse_field(r"SERIAL\s*NUMBER[:\s]+([A-Z0-9-]+)", text),
        "lab_date":       normalize_date(parse_field(r"Lab\s*Date[:\s]+([0-9]{1,2}-[A-Za-z]{3}-[0-9]{2,4})", text)),
        "status":         parse_status(text),
    }

def build_filename(p: dict) -> str:
    name = f'{p["equip_num"]} {p["sample_type"]} Sample Report {p["interpreted_on"]}.pdf'
    return re.sub(r'[\\/:*?"<>|]', "-", name)

# ---------- SharePoint / Graph helpers ----------
GRAPH = "https://graph.microsoft.com/v1.0"

def get_token(tenant_id: str, client_id: str, client_secret: str) -> str:
    app = msal.ConfidentialClientApplication(
        client_id,
        authority=f"https://login.microsoftonline.com/{tenant_id}",
        client_credential=client_secret,
    )
    result = app.acquire_token_for_client(scopes=["https://graph.microsoft.com/.default"])
    if "access_token" not in result:
        raise RuntimeError(result.get("error_description", "Token acquisition failed"))
    return result["access_token"]

def resolve_site_id(site_url: str, token: str) -> str:
    m = re.match(r"https?://([^/]+)(/.*)?", site_url.strip())
    if not m:
        raise ValueError("Invalid SharePoint site URL")
    host, path = m.group(1), (m.group(2) or "").rstrip("/")
    r = requests.get(f"{GRAPH}/sites/{host}:{path}", headers={"Authorization": f"Bearer {token}"})
    r.raise_for_status()
    return r.json()["id"]

def ensure_folder(site_id: str, folder_path: str, token: str):
    folder_path = folder_path.strip("/")
    # Try lookup first
    lookup = requests.get(
        f"{GRAPH}/sites/{site_id}/drive/root:/{folder_path}",
        headers={"Authorization": f"Bearer {token}"},
    )
    if lookup.status_code == 200:
        return lookup.json()["id"]
    # Create folders incrementally
    parts = folder_path.split("/")
    parent_path = ""
    for part in parts:
        check = requests.get(
            f"{GRAPH}/sites/{site_id}/drive/root:/{(parent_path + '/' + part).strip('/')}",
            headers={"Authorization": f"Bearer {token}"},
        )
        if check.status_code == 200:
            parent_path = (parent_path + "/" + part).strip("/")
            continue
        if parent_path:
            create_url = f"{GRAPH}/sites/{site_id}/drive/root:/{parent_path}:/children"
        else:
            create_url = f"{GRAPH}/sites/{site_id}/drive/root/children"
        body = {"name": part, "folder": {}, "@microsoft.graph.conflictBehavior": "replace"}
        r = requests.post(create_url, headers={"Authorization": f"Bearer {token}"}, json=body)
        r.raise_for_status()
        parent_path = (parent_path + "/" + part).strip("/")
    return parent_path

def graph_upload(file_bytes: bytes, filename: str, folder_path: str, site_id: str, token: str):
    folder_path = folder_path.strip("/")
    ensure_folder(site_id, folder_path, token)
    safe_name = requests.utils.quote(filename)
    if len(file_bytes) < 4 * 1024 * 1024:
        url = f"{GRAPH}/sites/{site_id}/drive/root:/{folder_path}/{safe_name}:/content"
        r = requests.put(url, headers={"Authorization": f"Bearer {token}"}, data=file_bytes)
        r.raise_for_status()
        return r.json()
    # Large file upload session
    url = f"{GRAPH}/sites/{site_id}/drive/root:/{folder_path}/{safe_name}:/createUploadSession"
    r = requests.post(url, headers={"Authorization": f"Bearer {token}"}, json={})
    r.raise_for_status()
    upload_url = r.json()["uploadUrl"]
    chunk = 5 * 1024 * 1024
    total = len(file_bytes)
    rr = None
    for i in range(0, total, chunk):
        end = min(i + chunk, total) - 1
        headers = {
            "Content-Length": str(end - i + 1),
            "Content-Range": f"bytes {i}-{end}/{total}",
        }
        rr = requests.put(upload_url, headers=headers, data=file_bytes[i:end + 1])
        if rr.status_code not in (200, 201, 202):
            rr.raise_for_status()
    return rr.json() if rr is not None else {}

# ---------- UI ----------
st.title("CAT Fluid Sample Report Processor")
st.caption("Drag in CAT (Carter) generator Oil / Coolant / Fuel sample PDFs. Get a dashboard, auto-renamed copies, and one-click SharePoint archiving.")

with st.expander("How naming works", expanded=False):
    st.markdown(
        """
        Each uploaded report is renamed using:

        `{EQUIP NUM} {Type} Sample Report {Interpreted On MM-DD-YYYY}.pdf`

        - **Type** is determined from the report header:
          - `FUEL` keywords (BULK TANK-FUEL, FUEL ANALYSIS) -> **Fuel**
          - `RADIATOR` / `COOLANT` -> **Coolant**
          - `ENGINE` / `GENSET` / `OIL ANALYSIS` -> **Oil**

        Example: `LVL 11 5-1 Fuel Sample Report 04-29-2026.pdf`
        """
    )

# Sidebar - SharePoint config
st.sidebar.header("SharePoint Archive Config")
default_site   = st.secrets.get("sp_site_url", "https://microsoft.sharepoint.com/sites/BoydtonCEOps") if hasattr(st, "secrets") else ""
default_tenant = st.secrets.get("tenant_id", "") if hasattr(st, "secrets") else ""
default_client = st.secrets.get("client_id", "") if hasattr(st, "secrets") else ""
default_secret = st.secrets.get("client_secret", "") if hasattr(st, "secrets") else ""

sp_site       = st.sidebar.text_input("SharePoint site URL", value=default_site)
tenant_id     = st.sidebar.text_input("Tenant ID", value=default_tenant)
client_id     = st.sidebar.text_input("Client ID", value=default_client)
client_secret = st.sidebar.text_input("Client Secret", value=default_secret, type="password")

st.sidebar.markdown("**Folder paths** (relative to the document library root)")
oil_folder     = st.sidebar.text_input("Oil folder",     value="Shared Documents/CAT Sample Reports/Oil")
coolant_folder = st.sidebar.text_input("Coolant folder", value="Shared Documents/CAT Sample Reports/Coolant")
fuel_folder    = st.sidebar.text_input("Fuel folder",    value="Shared Documents/CAT Sample Reports/Fuel")
folder_map = {"Oil": oil_folder, "Coolant": coolant_folder, "Fuel": fuel_folder}

uploaded = st.file_uploader(
    "Drop CAT sample report PDFs here",
    type=["pdf"],
    accept_multiple_files=True,
)

if "processed" not in st.session_state:
    st.session_state.processed = []

if uploaded:
    st.session_state.processed = []
    progress = st.progress(0.0, text="Parsing reports...")
    for i, f in enumerate(uploaded, start=1):
        raw = f.read()
        text = extract_text(raw)
        parsed = parse_report(text)
        new_name = build_filename(parsed)
        out_path = PROCESSED_DIR / new_name
        out_path.write_bytes(raw)
        st.session_state.processed.append({
            "original": f.name,
            "renamed": new_name,
            "bytes": raw,
            **parsed,
        })
        progress.progress(i / len(uploaded), text=f"Processed {f.name}")
    progress.empty()

results = st.session_state.processed

if results:
    df = pd.DataFrame([{
        "Original":       r["original"],
        "Renamed":        r["renamed"],
        "Type":           r["sample_type"],
        "EQUIP NUM":      r["equip_num"],
        "Interpreted On": r["interpreted_on"],
        "Serial Number":  r["serial_number"],
        "Lab Date":       r["lab_date"],
        "Status":         r["status"],
    } for r in results])

    # KPI cards
    needs_attention = df[df["Status"] != "No Action Required"].shape[0]
    c1, c2, c3, c4, c5 = st.columns(5)
    c1.metric("Total Reports", len(df))
    c2.metric("Oil",     int((df["Type"] == "Oil").sum()))
    c3.metric("Coolant", int((df["Type"] == "Coolant").sum()))
    c4.metric("Fuel",    int((df["Type"] == "Fuel").sum()))
    c5.metric("Needs Attention", needs_attention)

    st.subheader("Summary")
    st.dataframe(df, use_container_width=True)

    cc1, cc2 = st.columns(2)
    with cc1:
        type_counts = df["Type"].value_counts().reset_index()
        type_counts.columns = ["Type", "Count"]
        st.plotly_chart(px.bar(type_counts, x="Type", y="Count", color="Type",
                               title="Reports by Type"), use_container_width=True)
    with cc2:
        status_counts = df["Status"].value_counts().reset_index()
        status_counts.columns = ["Status", "Count"]
        st.plotly_chart(px.pie(status_counts, names="Status", values="Count",
                               title="Status Distribution"), use_container_width=True)

    st.subheader("Per-file Details")
    for r in results:
        with st.expander(f"{r['renamed']}  -  {r['status']}"):
            st.json({k: v for k, v in r.items() if k != "bytes"})
            st.download_button(
                "Download renamed copy",
                data=r["bytes"],
                file_name=r["renamed"],
                mime="application/pdf",
                key=f"dl_{r['renamed']}",
            )

    st.divider()
    st.subheader("Archive to SharePoint")
    if st.button("Archive renamed copies to SharePoint"):
        if not all([sp_site, tenant_id, client_id, client_secret]):
            st.error("Provide SharePoint site URL, tenant id, client id, and client secret in the sidebar.")
        else:
            try:
                token = get_token(tenant_id, client_id, client_secret)
                site_id = resolve_site_id(sp_site, token)
            except Exception as e:
                st.error(f"Auth/site lookup failed: {e}")
                token, site_id = None, None
            if token and site_id:
                for r in results:
                    target_folder = folder_map.get(r["sample_type"])
                    if not target_folder:
                        st.warning(f"Skipping {r['renamed']} (unknown type)")
                        continue
                    try:
                        graph_upload(r["bytes"], r["renamed"], target_folder, site_id, token)
                        st.success(f"Uploaded {r['renamed']} -> {target_folder}")
                    except Exception as e:
                        st.error(f"Upload failed for {r['renamed']}: {e}")
else:
    st.info("Drop one or more CAT sample report PDFs above to begin.")
