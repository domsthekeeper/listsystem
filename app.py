import streamlit as st
import pdfplumber
import pandas as pd
import re
import hashlib
from io import BytesIO
from collections import defaultdict, Counter

st.set_page_config(layout="wide")

# =========================
# STYLE
# =========================
st.markdown("""
<style>
.metric-card {
    background-color: #111827;
    padding: 20px;
    border-radius: 12px;
    text-align: center;
    color: white;
}
.metric-title { font-size: 14px; color: #9CA3AF; }
.metric-value { font-size: 28px; font-weight: bold; }
</style>
""", unsafe_allow_html=True)

st.title("📊 LGU Voter Dashboard")

# =========================
# CLEANING
# =========================
def remove_flags(text):
    return re.sub(r'^[\*\s]*[A-Z]{0,2}\s+', '', text).strip()

# =========================
# ENCODING ENGINE (SAFE)
# =========================
def is_broken_encoding(text):
    return any(x in text for x in ["Ã", "�", "Â"])

def try_fix_latin1_utf8(text):
    try:
        return text.encode("latin1").decode("utf-8"), 0.9
    except:
        return text, 0.0

def manual_replacements(text):
    replacements = {
        "Ã‘": "Ñ","Ã±": "ñ",
        "Ã¡": "á","Ã©": "é","Ã­": "í",
        "Ã³": "ó","Ãº": "ú",
        "Ã": "Á","Ã‰": "É","Ã": "Í",
        "Ã“": "Ó","Ãš": "Ú",
    }
    score = 0.5
    for k,v in replacements.items():
        text = text.replace(k,v)
    return text, score

def smart_fix_encoding(text):
    if not text:
        return text, 1.0

    # ✅ If already clean → DO NOTHING
    if not is_broken_encoding(text):
        return text, 1.0

    # Try latin1 → utf-8 fix ONLY if broken
    try:
        fixed = text.encode("latin1").decode("utf-8")

        # ✅ VALIDATION: only accept if it improves text
        if "Ã" not in fixed and len(fixed) >= len(text):
            return fixed, 0.9
    except:
        pass

    # Fallback: manual replacement ONLY
    fixed_manual, score = manual_replacements(text)

    return fixed_manual, score

# =========================
# NORMALIZATION
# =========================
def normalize_text(text):
    if not text:
        return ""
    fixed,_ = smart_fix_encoding(text)
    fixed = fixed.upper()
    fixed = re.sub(r'\s+', ' ', fixed)
    return fixed.strip()

def normalize(text):
    return normalize_text(text)

# =========================
# VALIDATION
# =========================
def validate_name(name):
    if not name:
        return ""
    name = re.sub(r'[^A-ZÑ\s,]', '', name)
    name = re.sub(r'\s+', ' ', name)
    return name.strip()

# =========================
# PUROK
# =========================
def normalize_purok(address):
    m = re.search(r"PUROK\s*([0-9]+)", address, re.IGNORECASE)
    return f"Purok {m.group(1)}" if m else ""

# =========================
# HASH
# =========================
def generate_hash(name, barangay, prec):
    return hashlib.md5(f"{name}_{barangay}_{prec}".encode()).hexdigest()

# =========================
# HEADER
# =========================
def extract_headers(lines):
    barangay = city = prec = province = ""

    for line in lines:
        line = line.strip()

        if line.startswith("BARANGAY"):
            barangay = normalize(line.split(":")[-1])

        elif "CITY / MUNICIPALITY" in line:
            city = normalize(line.split(":")[-1])

        elif line.startswith("PROVINCE"):
            province = normalize(line.split(":")[-1])

        elif line.startswith("Prec"):
            m = re.search(r'Prec\s*:\s*([A-Z0-9]+)', line)
            if m:
                prec = m.group(1)

    return barangay, city, prec, province

# =========================
# NAME SPLIT
# =========================
SUFFIXES = ["JR","SR","II","III","IV","V"]

def split_name(full_name):
    try:
        if "," not in full_name:
            return full_name, "", "", "", ""

        last, rest = full_name.split(",", 1)
        parts = rest.strip().replace(".", "").split()

        if not parts:
            return last, "", "", "", ""

        first = parts[0]
        suffix = ""

        if parts[-1].upper() in SUFFIXES:
            suffix = parts[-1]
            parts = parts[:-1]

        if len(parts) == 1:
            return last, first, "", suffix, ""

        middle = parts[-1]
        extra = " ".join(parts[1:-1])
        first_full = f"{first} {extra}".strip()

        return last.strip(), first_full.strip(), middle.strip(), suffix.strip(), ""

    except:
        return full_name, "", "", "", ""

# =========================
# PARSER
# =========================
def parse_line(line):
    m = re.match(r"^(\d+)\s+(.*)", line)
    if not m:
        return None

    number = m.group(1)
    rest = remove_flags(m.group(2))

    addr = re.search(r"(PUROK\s*\d+)", rest, re.IGNORECASE)
    address = normalize_purok(addr.group(0)) if addr else ""
    name = rest[:addr.start()] if addr else rest

    clean_name = validate_name(normalize(name))
    clean_address = normalize(address)

    return number, clean_name, clean_address

# =========================
# PROCESS PDF
# =========================
def process_pdf(file):
    rows = []

    with pdfplumber.open(file) as pdf:
        for i, page in enumerate(pdf.pages):
            text = page.extract_text()
            if not text:
                continue

            lines = text.split("\n")
            barangay, city, prec, province = extract_headers(lines)

            for line in lines:
                if not re.match(r"^\d+", line):
                    continue

                parsed = parse_line(line)
                if not parsed:
                    continue

                no, name, addr = parsed

                rows.append({
                    "voter_no": no,
                    "voters_name": name,
                    "voters_address": addr,
                    "barangay": barangay,
                    "city": city,
                    "province": province,
                    "prec": prec,
                    "page": i+1,
                    "source_file": file.name
                })

    return pd.DataFrame(rows)

# =========================
# EXCEL
# =========================
def generate_excel(df, split_df):
    output = BytesIO()

    # Try xlsxwriter
    try:
        with pd.ExcelWriter(output, engine="xlsxwriter") as writer:
            df.to_excel(writer, sheet_name="Raw", index=False)
            split_df.to_excel(writer, sheet_name="Split", index=False)
        return output.getvalue()
    except Exception as e:
        pass

    # Fallback to openpyxl
    try:
        with pd.ExcelWriter(output, engine="openpyxl") as writer:
            df.to_excel(writer, sheet_name="Raw", index=False)
            split_df.to_excel(writer, sheet_name="Split", index=False)
        return output.getvalue()
    except Exception as e:
        return None

# =========================
# SQL SCRIPT
# =========================
def generate_sql():
    return """
BULK INSERT voters
FROM 'C:\\import\\voters.csv'
WITH (
    FIRSTROW = 2,
    FIELDTERMINATOR = ',',
    ROWTERMINATOR = '\\n',
    CODEPAGE = '65001'
);
"""

# =========================
# UI
# =========================
uploaded = st.file_uploader(
    "Upload COMELEC PDFs",
    type="pdf",
    accept_multiple_files=True
)

if uploaded:

    progress = st.progress(0)
    total = len(uploaded)
    dfs = []

    for i, f in enumerate(uploaded):
        df_part = process_pdf(f)
        if not df_part.empty:
            dfs.append(df_part)
        progress.progress((i+1)/total)

    df = pd.concat(dfs, ignore_index=True)

    df["hash_key"] = df.apply(lambda r: generate_hash(r["voters_name"], r["barangay"], r["prec"]), axis=1)
    df = df.drop_duplicates("hash_key")

    # =========================
    # 🔍 SEARCH + FILTER
    # =========================
    st.subheader("🔍 Search & Filters")

    colf1, colf2, colf3, colf4 = st.columns(4)

    search_name = colf1.text_input("Search Name")

    barangay_filter = colf2.multiselect("Barangay", sorted(df["barangay"].unique()))
    prec_filter = colf3.multiselect("Precinct", sorted(df["prec"].unique()))
    purok_filter = colf4.multiselect("Purok", sorted(df["voters_address"].unique()))

    filtered_df = df.copy()

    if search_name:
        filtered_df = filtered_df[filtered_df["voters_name"].str.contains(search_name.upper(), na=False)]

    if barangay_filter:
        filtered_df = filtered_df[filtered_df["barangay"].isin(barangay_filter)]

    if prec_filter:
        filtered_df = filtered_df[filtered_df["prec"].isin(prec_filter)]

    if purok_filter:
        filtered_df = filtered_df[filtered_df["voters_address"].isin(purok_filter)]

    st.info(f"Showing {len(filtered_df)} of {len(df)} records")

    # =========================
    # SPLIT
    # =========================
    split = filtered_df.copy()

    split[["last_name","first_name","middle_name","suffix","_"]] = \
        split["voters_name"].apply(lambda x: pd.Series(split_name(x)))

    cols = list(split.columns)
    for c in ["last_name","first_name","middle_name","suffix","_"]:
        cols.remove(c)

    idx = cols.index("voters_name") + 1
    split = split[cols[:idx] + ["last_name","first_name","middle_name","suffix"] + cols[idx:]]

    # =========================
    # RAW
    # =========================
    st.subheader("📋 Raw Data")

    l,r = st.columns([4,1])

    with l:
        st.dataframe(filtered_df, use_container_width=True, height=400)

    with r:
        st.download_button("⬇ CSV", filtered_df.to_csv(index=False), "raw.csv", use_container_width=True)
        st.download_button("⬇ SQL Script", generate_sql(), "import.sql", use_container_width=True)

    st.markdown("---")

    # =========================
    # SPLIT
    # =========================
    st.subheader("📊 Split Data")

    l2,r2 = st.columns([4,1])

    with l2:
        st.dataframe(split, use_container_width=True, height=400)

    with r2:
        st.download_button("⬇ CSV Split", split.to_csv(index=False), "split.csv", use_container_width=True)
        excel_data = generate_excel(filtered_df, split)

if excel_data:
    st.download_button(
        "⬇ Excel",
        excel_data,
        "data.xlsx",
        use_container_width=True
    )
else:
    st.error("Excel export failed. Please install required dependencies.")