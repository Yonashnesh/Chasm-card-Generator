
import streamlit as st
import pandas as pd
import subprocess, sys, tempfile, re
from pathlib import Path
from urllib.parse import urlparse, parse_qs

GENERATOR_FILE = "chasm_card_generator_v11.py"
WORKSHEET_NAME = "Cards Data"

def extract_gid(url: str):
    parsed = urlparse(url)
    qs = parse_qs(parsed.query)
    if "gid" in qs and qs["gid"]:
        return qs["gid"][0]
    if parsed.fragment.startswith("gid="):
        return parsed.fragment.split("=", 1)[1]
    m = re.search(r"[?&#]gid=(\d+)", url)
    if m:
        return m.group(1)
    return None

def build_csv_url(sheet_url: str) -> str:
    sheet_id = sheet_url.split("/d/")[1].split("/")[0]
    gid = extract_gid(sheet_url)
    if not gid:
        raise ValueError("Could not find gid in URL")
    return f"https://docs.google.com/spreadsheets/d/{sheet_id}/export?format=csv&gid={gid}"

def normalize(s: str) -> str:
    return re.sub(r"\s+", " ", str(s).strip()).casefold()

def parse_list(text: str):
    lines = [l.strip() for l in text.splitlines() if l.strip()]
    out = []
    for l in lines:
        m = re.match(r"^\s*(\d+)\s*[xX]\s+(.+?)\s*$", l)
        if m:
            out.append((m.group(2), int(m.group(1))))
            continue
        m = re.match(r"^\s*(.+?)\s*[xX]\s*(\d+)\s*$", l)
        if m:
            out.append((m.group(1), int(m.group(2))))
            continue
        m = re.match(r"^\s*(.+?)\s*[,;:\t]\s*(\d+)\s*$", l)
        if m:
            out.append((m.group(1), int(m.group(2))))
            continue
        out.append((l, 1))
    return out

def generate_pdf_bytes(df: pd.DataFrame, selected_rows, generator_path: Path):
    with tempfile.TemporaryDirectory() as d:
        d = Path(d)
        excel = d / "data.xlsx"
        sel = d / "selection.csv"
        out = d / "out.pdf"

        with pd.ExcelWriter(excel, engine="openpyxl") as writer:
            df.to_excel(writer, sheet_name=WORKSHEET_NAME, index=False)

        pd.DataFrame(selected_rows).to_csv(sel, index=False)

        result = subprocess.run(
            [sys.executable, str(generator_path), "--excel", str(excel), "--selection", str(sel), "--output", str(out)],
            capture_output=True, text=True
        )
        if result.returncode != 0:
            raise RuntimeError(result.stderr or result.stdout or "Unknown generator error")
        if not out.exists():
            raise RuntimeError("Generator finished without creating a PDF")
        return out.read_bytes()

st.set_page_config(page_title="Chasm Builder", layout="wide")
st.title("Chasm Builder")

generator_path = Path(GENERATOR_FILE)
if not generator_path.exists():
    st.error(f"Missing {GENERATOR_FILE} in the same folder.")
    st.stop()

if "selected_cards" not in st.session_state:
    st.session_state["selected_cards"] = {}
if "final_pdf" not in st.session_state:
    st.session_state["final_pdf"] = None

sheet_url = st.text_input("Google Sheet URL")
if not sheet_url:
    st.info("Paste the URL of the Cards Data tab.")
    st.stop()

try:
    csv_url = build_csv_url(sheet_url)
    df = pd.read_csv(csv_url)
except Exception as e:
    st.error("Could not read Google Sheet.")
    st.code(str(e))
    st.stop()

if "Name" not in df.columns:
    st.error("Missing Name column.")
    st.stop()

df = df[df["Name"].notna()].copy()
for col in df.columns:
    df[col] = df[col].fillna("").astype(str).str.strip()

names = df["Name"].tolist()
lookup = {normalize(n): n for n in names}

for n in names:
    st.session_state["selected_cards"].setdefault(n, 0)

selected_rows = [
    {"Name": k, "Copies": int(v)}
    for k, v in st.session_state["selected_cards"].items()
    if int(v) > 0
]
total_copies = sum(x["Copies"] for x in selected_rows)

top_left, top_right = st.columns([1.4, 1])

with top_left:
    st.subheader("Add cards")

    selected_card = st.selectbox(
        "Search and choose a card",
        options=[""] + names,
        index=0,
        key="search_selectbox_v6",
        help="Click the box and start typing to search card names."
    )

    add_cols = st.columns([1, 1, 1.2])
    with add_cols[0]:
        add_qty = st.number_input("Qty to add", min_value=1, max_value=20, value=1, step=1, key="search_add_qty_v6")
    with add_cols[1]:
        if st.button("Add card", use_container_width=True):
            if selected_card:
                current = int(st.session_state["selected_cards"].get(selected_card, 0))
                st.session_state["selected_cards"][selected_card] = current + int(add_qty)
                st.session_state["final_pdf"] = None
                st.rerun()
    with add_cols[2]:
        if st.button("Clear all selected", use_container_width=True):
            for name in names:
                st.session_state["selected_cards"][name] = 0
            st.session_state["final_pdf"] = None
            st.rerun()

    with st.expander("Paste list with quantities", expanded=False):
        txt = st.text_area("Paste here", placeholder="3x Keeper of the Chasm\nWingfisher x2\nDeep-Sea Hoarder, 1")
        if st.button("Apply pasted list"):
            parsed = parse_list(txt)
            matched = 0
            missing = []
            for raw_name, qty in parsed:
                real_name = lookup.get(normalize(raw_name))
                if real_name:
                    st.session_state["selected_cards"][real_name] = int(qty)
                    matched += 1
                else:
                    missing.append(raw_name)
            st.session_state["final_pdf"] = None
            if matched:
                st.success(f"Updated {matched} cards.")
            if missing:
                st.warning("These names were not found:\n- " + "\n- ".join(missing))
            st.rerun()

with top_right:
    st.subheader("Selection")
    m1, m2 = st.columns(2)
    m1.metric("Unique cards", len(selected_rows))
    m2.metric("Total copies", total_copies)

st.divider()

left, right = st.columns([1.45, 1])

with left:
    st.subheader("Cards currently in your list")

    if not selected_rows:
        st.info("No cards selected yet.")
    else:
        header = st.columns([5, 2, 1.2])
        header[0].markdown("**Card**")
        header[1].markdown("**Copies**")
        header[2].markdown("**Remove**")

        for item in sorted(selected_rows, key=lambda x: x["Name"].lower()):
            name = item["Name"]
            row = st.columns([5, 2, 1.2])
            row[0].write(name)
            qty = row[1].number_input(
                f"copies_{name}",
                min_value=0,
                max_value=50,
                value=int(st.session_state["selected_cards"].get(name, 0)),
                step=1,
                label_visibility="collapsed",
                key=f"selected_qty_v6_{name}"
            )
            st.session_state["selected_cards"][name] = int(qty)
            if row[2].button("X", key=f"remove_v6_{name}", use_container_width=True):
                st.session_state["selected_cards"][name] = 0
                st.session_state["final_pdf"] = None
                st.rerun()

    with st.expander("Optional: add cards from full 120-card list", expanded=False):
        full_search = st.text_input("Filter full card list", key="full_search_v6")
        shown_names = [n for n in names if full_search.lower() in n.lower()] if full_search else names

        st.caption("Choose a card from the filtered full list and add copies.")
        full_pick_cols = st.columns([4, 1, 1.2])
        with full_pick_cols[0]:
            full_pick = st.selectbox(
                "Choose card from full list",
                options=[""] + shown_names,
                index=0,
                key="full_pick_v6"
            )
        with full_pick_cols[1]:
            full_qty = st.number_input("Qty", min_value=1, max_value=20, value=1, step=1, key="full_qty_add_v6")
        with full_pick_cols[2]:
            if st.button("Add from list", use_container_width=True):
                if full_pick:
                    current = int(st.session_state["selected_cards"].get(full_pick, 0))
                    st.session_state["selected_cards"][full_pick] = current + int(full_qty)
                    st.session_state["final_pdf"] = None
                    st.rerun()

with right:
    st.subheader("PDF")
    selected_rows = [
        {"Name": k, "Copies": int(v)}
        for k, v in st.session_state["selected_cards"].items()
        if int(v) > 0
    ]

    if st.button("Generate final PDF", type="primary", use_container_width=True):
        if not selected_rows:
            st.warning("No cards selected.")
        else:
            try:
                st.session_state["final_pdf"] = generate_pdf_bytes(df, selected_rows, generator_path)
                st.success("Final PDF generated.")
            except Exception as e:
                st.error("Final PDF generation failed.")
                st.code(str(e))

    if st.session_state["final_pdf"]:
        st.download_button(
            "Download final PDF",
            data=st.session_state["final_pdf"],
            file_name="chasm_cards.pdf",
            mime="application/pdf",
            use_container_width=True
        )

    st.caption("The PDF uses the cards currently shown in your list on the left.")
