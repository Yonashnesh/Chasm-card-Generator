import hashlib
import re
import subprocess
import sys
import tempfile
from pathlib import Path
from urllib.parse import parse_qs, urlparse
from urllib.request import Request, urlopen

import pandas as pd
import streamlit as st


GENERATOR_FILE = "chasm_card_generator_v12.py"
WORKSHEET_NAME = "Cards Data"
MAX_IMAGE_BYTES = 15 * 1024 * 1024

COLUMN_ALIASES = {
    "image": [
        "Image",
        "Image URL",
        "Card Image",
        "Card Image URL",
        "Artwork",
        "Art",
        "Picture",
        "תמונה",
        "קישור לתמונה",
    ],
    "type": ["Type", "Card Type", "סוג", "סוג קלף"],
    "depth": ["Depth", "Depths", "Depth level", "עומק"],
    "range": ["Range", "טווח"],
    "speed": ["Speed", "Reaction(Speed)", "Reaction Speed", "מהירות"],
    "equip_slots": [
        "Equip Slots",
        "Equip Slot",
        "Equipment Slots",
        "Equipment Slot",
        "Equip",
        "Slots",
        "מקומות ציוד",
    ],
    "rules": [
        "Rules Text",
        "Card Text",
        "Text",
        "Ability",
        "Effect",
        "Description",
        "תיאור",
    ],
}


def normalize(value: str) -> str:
    return re.sub(r"\s+", " ", str(value).strip()).casefold()


def parse_mythic_rules(value: str):
    rules_text = str(value or "").strip()
    lines = rules_text.splitlines()
    is_mythic = any(line.strip().casefold() == "mythic" for line in lines)
    if not is_mythic:
        return rules_text, False

    remaining_lines = [
        line for line in lines if line.strip().casefold() != "mythic"
    ]
    return "\n".join(remaining_lines).strip(), True


def stable_key(prefix: str, value: str) -> str:
    digest = hashlib.sha1(str(value).encode("utf-8")).hexdigest()[:12]
    return f"{prefix}_{digest}"


def find_column(df: pd.DataFrame, alias_group: str):
    by_normalized_name = {normalize(column): column for column in df.columns}
    for alias in COLUMN_ALIASES[alias_group]:
        match = by_normalized_name.get(normalize(alias))
        if match:
            return match
    return None


def extract_gid(url: str):
    parsed = urlparse(url)
    query = parse_qs(parsed.query)
    if query.get("gid"):
        return query["gid"][0]
    if parsed.fragment.startswith("gid="):
        return parsed.fragment.split("=", 1)[1]
    match = re.search(r"[?&#]gid=(\d+)", url)
    return match.group(1) if match else None


def build_csv_url(sheet_url: str) -> str:
    match = re.search(r"/spreadsheets/d/([^/]+)", sheet_url)
    if not match:
        raise ValueError("This does not look like a Google Sheets URL.")
    gid = extract_gid(sheet_url)
    if not gid:
        raise ValueError("Open the Cards Data tab and copy its URL so the URL includes a gid.")
    return (
        f"https://docs.google.com/spreadsheets/d/{match.group(1)}"
        f"/export?format=csv&gid={gid}"
    )


@st.cache_data(ttl=300, show_spinner=False)
def load_sheet(csv_url: str) -> pd.DataFrame:
    return pd.read_csv(csv_url)


def parse_list(text: str):
    lines = [line.strip() for line in text.splitlines() if line.strip()]
    parsed = []
    for line in lines:
        match = re.match(r"^\s*(\d+)\s*[xX]\s+(.+?)\s*$", line)
        if match:
            parsed.append((match.group(2), int(match.group(1))))
            continue
        match = re.match(r"^\s*(.+?)\s*[xX]\s*(\d+)\s*$", line)
        if match:
            parsed.append((match.group(1), int(match.group(2))))
            continue
        match = re.match(r"^\s*(.+?)\s*[,;:\t]\s*(\d+)\s*$", line)
        if match:
            parsed.append((match.group(1), int(match.group(2))))
            continue
        parsed.append((line, 1))
    return parsed


def extract_image_source(value: str) -> str:
    """Accept a plain URL, an IMAGE formula, Markdown, or a small HTML img tag."""
    value = str(value or "").strip()
    if not value:
        return ""

    formula = re.match(r'^=IMAGE\(\s*["\']([^"\']+)["\']', value, re.IGNORECASE)
    if formula:
        value = formula.group(1)

    markdown = re.match(r"^!\[[^\]]*\]\((https?://[^)]+)\)$", value, re.IGNORECASE)
    if markdown:
        value = markdown.group(1)

    html_image = re.search(r'<img[^>]+src=["\']([^"\']+)["\']', value, re.IGNORECASE)
    if html_image:
        value = html_image.group(1)

    value = value.strip()
    return value if urlparse(value).scheme in {"http", "https"} else ""


def google_drive_file_id(url: str):
    parsed = urlparse(url)
    if "drive.google.com" not in parsed.netloc and "docs.google.com" not in parsed.netloc:
        return None

    match = re.search(r"/file/d/([^/]+)", parsed.path)
    if match:
        return match.group(1)

    query = parse_qs(parsed.query)
    if query.get("id"):
        return query["id"][0]
    return None


def image_url(value: str) -> str:
    source = extract_image_source(value)
    drive_id = google_drive_file_id(source)
    if drive_id:
        return f"https://drive.google.com/thumbnail?id={drive_id}&sz=w1600"
    return source


def image_suffix(content_type: str, url: str) -> str:
    content_type = (content_type or "").split(";", 1)[0].lower()
    suffix_by_type = {
        "image/jpeg": ".jpg",
        "image/png": ".png",
        "image/webp": ".webp",
        "image/gif": ".gif",
    }
    if content_type in suffix_by_type:
        return suffix_by_type[content_type]
    suffix = Path(urlparse(url).path).suffix.lower()
    return suffix if suffix in {".jpg", ".jpeg", ".png", ".webp", ".gif"} else ".img"


def download_image(source_value: str, destination_without_suffix: Path) -> Path:
    url = image_url(source_value)
    if not url:
        raise ValueError("The image cell does not contain an http(s) URL.")

    request = Request(url, headers={"User-Agent": "Chasm-Builder/12"})
    with urlopen(request, timeout=20) as response:
        content_type = response.headers.get("Content-Type", "")
        data = response.read(MAX_IMAGE_BYTES + 1)

    if len(data) > MAX_IMAGE_BYTES:
        raise ValueError("The image is larger than 15 MB.")
    if not content_type.lower().startswith("image/"):
        raise ValueError("The link did not return an image. Check its sharing permissions.")

    destination = destination_without_suffix.with_suffix(image_suffix(content_type, url))
    destination.write_bytes(data)
    return destination


def prepare_images_for_generator(
    df: pd.DataFrame,
    selected_rows,
    image_column: str,
    image_directory: Path,
    include_images: bool,
):
    prepared = df.copy()
    if not image_column:
        return prepared, []
    if not include_images:
        prepared[image_column] = ""
        return prepared, []

    selected_names = {row["Name"] for row in selected_rows}
    warnings = []
    for index, row in prepared.iterrows():
        if row.get("Name") not in selected_names or not str(row.get(image_column, "")).strip():
            continue
        try:
            downloaded = download_image(
                row[image_column],
                image_directory / stable_key("card", f"{index}_{row.get('Name', '')}"),
            )
            # Replacing the original image column makes this compatible with generators
            # that already expect Image/Artwork to contain a local file path.
            prepared.at[index, image_column] = str(downloaded)
        except Exception as error:
            warnings.append(f"{row.get('Name', 'Unknown card')}: {error}")

    return prepared, warnings


def generate_pdf_bytes(
    df: pd.DataFrame,
    selected_rows,
    generator_path: Path,
    image_column: str,
    include_images: bool,
):
    with tempfile.TemporaryDirectory() as temporary_directory:
        temporary_directory = Path(temporary_directory)
        excel_path = temporary_directory / "data.xlsx"
        selection_path = temporary_directory / "selection.csv"
        output_path = temporary_directory / "out.pdf"
        image_directory = temporary_directory / "images"
        image_directory.mkdir()

        generator_df, image_warnings = prepare_images_for_generator(
            df,
            selected_rows,
            image_column,
            image_directory,
            include_images,
        )

        with pd.ExcelWriter(excel_path, engine="openpyxl") as writer:
            generator_df.to_excel(writer, sheet_name=WORKSHEET_NAME, index=False)
        pd.DataFrame(selected_rows).to_csv(selection_path, index=False, encoding="utf-8-sig")

        result = subprocess.run(
            [
                sys.executable,
                str(generator_path),
                "--excel",
                str(excel_path),
                "--selection",
                str(selection_path),
                "--output",
                str(output_path),
            ],
            capture_output=True,
            text=True,
            timeout=180,
        )
        if result.returncode != 0:
            raise RuntimeError(result.stderr or result.stdout or "Unknown generator error")
        if not output_path.exists():
            raise RuntimeError("Generator finished without creating a PDF")
        generator_warnings = [
            line.strip()
            for line in result.stderr.splitlines()
            if line.strip().lower().startswith("warning:")
        ]
        image_warnings.extend(generator_warnings)
        return output_path.read_bytes(), image_warnings


def selection_rows(selected_cards):
    return [
        {"Name": name, "Copies": int(copies)}
        for name, copies in selected_cards.items()
        if int(copies) > 0
    ]


def nonempty_values(df: pd.DataFrame, column: str):
    if not column:
        return []
    return sorted(
        {str(value).strip() for value in df[column] if str(value).strip()},
        key=lambda value: value.casefold(),
    )


def filter_by_values(df: pd.DataFrame, column: str, chosen_values):
    if not column or not chosen_values:
        return df
    chosen = {normalize(value) for value in chosen_values}
    return df[df[column].map(normalize).isin(chosen)]


def render_filter(df: pd.DataFrame, column: str, label: str, key: str, help_text=None):
    if not column:
        return []
    values = nonempty_values(df, column)
    if not values:
        return []
    return st.multiselect(label, values, key=key, help=help_text)


def metadata_for_card(row, columns):
    labels = [
        ("Type", columns["type"]),
        ("Depth", columns["depth"]),
        ("Range", columns["range"]),
        ("Speed", columns["speed"]),
        ("Equip slots", columns["equip_slots"]),
    ]
    parts = []
    for label, column in labels:
        if column and str(row.get(column, "")).strip():
            parts.append(f"{label}: {row[column]}")
    return " · ".join(parts)


def add_cards(name: str, amount: int = 1):
    if not name:
        return
    current = int(st.session_state["selected_cards"].get(name, 0))
    updated = current + int(amount)
    st.session_state["selected_cards"][name] = updated
    quantity_widget_key = stable_key("selected_qty_v12", name)
    if quantity_widget_key in st.session_state:
        st.session_state[quantity_widget_key] = updated
    st.session_state["final_pdf"] = None
    st.session_state["pdf_selection_signature"] = None


def remove_card(name: str):
    st.session_state["selected_cards"][name] = 0
    st.session_state.pop(stable_key("selected_qty_v12", name), None)
    st.session_state["final_pdf"] = None
    st.session_state["pdf_selection_signature"] = None


def clear_selected_cards(names_to_clear):
    st.session_state["selected_cards"] = {name: 0 for name in names_to_clear}
    for name in names_to_clear:
        st.session_state.pop(stable_key("selected_qty_v12", name), None)
    st.session_state["final_pdf"] = None
    st.session_state["pdf_selection_signature"] = None


st.set_page_config(page_title="Chasm Builder", page_icon="🃏", layout="wide")
st.title("Chasm Builder")

generator_path = Path(GENERATOR_FILE)
if not generator_path.exists():
    st.error(f"Missing {GENERATOR_FILE} in the same folder as this app.")
    st.stop()

for key, default in {
    "selected_cards": {},
    "final_pdf": None,
    "pdf_selection_signature": None,
    "image_warnings": [],
}.items():
    if key not in st.session_state:
        st.session_state[key] = default

sheet_url = st.text_input("Google Sheet URL", help="Open the Cards Data tab, then copy its full URL.")
if not sheet_url:
    st.info("Paste the URL of the Cards Data tab to load the card database.")
    st.stop()

try:
    dataframe = load_sheet(build_csv_url(sheet_url))
except Exception as error:
    st.error("Could not read Google Sheet.")
    st.code(str(error))
    st.stop()

if "Name" not in dataframe.columns:
    st.error("The Cards Data tab is missing a Name column.")
    st.stop()

dataframe = dataframe[dataframe["Name"].notna()].copy()
for dataframe_column in dataframe.columns:
    dataframe[dataframe_column] = dataframe[dataframe_column].fillna("").astype(str).str.strip()

names = dataframe["Name"].tolist()
lookup = {normalize(name): name for name in names}

# Drop cards left over from a different sheet, and initialize new cards.
st.session_state["selected_cards"] = {
    name: int(st.session_state["selected_cards"].get(name, 0)) for name in names
}

columns = {group: find_column(dataframe, group) for group in COLUMN_ALIASES}
image_column = columns["image"]
cards_with_images = (
    int(dataframe[image_column].map(lambda value: bool(extract_image_source(value))).sum())
    if image_column
    else 0
)

tabs = st.tabs(["Print Builder", "Card Library"])

with tabs[0]:
    selected_rows = selection_rows(st.session_state["selected_cards"])
    total_copies = sum(row["Copies"] for row in selected_rows)

    metrics = st.columns(3)
    metrics[0].metric("Unique cards", len(selected_rows))
    metrics[1].metric("Total copies", total_copies)
    metrics[2].metric("Cards with images", cards_with_images)

    if image_column:
        st.caption(
            f'Images are read from the “{image_column}” column. Use a direct image URL or '
            "a Google Drive file link shared with anyone who has the link."
        )
    else:
        st.warning(
            'No image column was found. Add a column named “Image” or “Image URL” to Cards Data.'
        )

    builder_left, builder_right = st.columns([1.4, 1])

    with builder_left:
        st.subheader("Add cards")
        selected_card = st.selectbox(
            "Search and choose a card",
            options=[""] + names,
            key="builder_card_search_v12",
            help="Open the list and start typing a card name.",
        )
        add_columns = st.columns([1, 1, 1.2])
        with add_columns[0]:
            add_quantity = st.number_input(
                "Qty to add", min_value=1, max_value=20, value=1, step=1, key="add_qty_v12"
            )
        with add_columns[1]:
            st.button(
                "Add card",
                use_container_width=True,
                disabled=not selected_card,
                on_click=add_cards,
                args=(selected_card, int(add_quantity)),
            )
        with add_columns[2]:
            st.button(
                "Clear all selected",
                use_container_width=True,
                on_click=clear_selected_cards,
                args=(names,),
            )

        with st.expander("Paste list with quantities"):
            pasted_list = st.text_area(
                "Paste here",
                placeholder="3x Keeper of the Chasm\nWingfisher x2\nDeep-Sea Hoarder, 1",
            )
            if st.button("Apply pasted list"):
                matched = 0
                missing = []
                for raw_name, quantity in parse_list(pasted_list):
                    real_name = lookup.get(normalize(raw_name))
                    if real_name:
                        st.session_state["selected_cards"][real_name] = int(quantity)
                        quantity_widget_key = stable_key("selected_qty_v12", real_name)
                        if quantity_widget_key in st.session_state:
                            st.session_state[quantity_widget_key] = int(quantity)
                        matched += 1
                    else:
                        missing.append(raw_name)
                st.session_state["final_pdf"] = None
                st.session_state["pdf_selection_signature"] = None
                if matched:
                    st.success(f"Updated {matched} cards.")
                if missing:
                    st.warning("These names were not found:\n- " + "\n- ".join(missing))
                st.rerun()

        st.subheader("Cards currently in your list")
        if not selected_rows:
            st.info("No cards selected yet. You can also add cards from the Card Library tab.")
        else:
            header = st.columns([0.7, 4.3, 1.4, 1.1])
            header[1].markdown("**Card**")
            header[2].markdown("**Copies**")
            header[3].markdown("**Remove**")

            dataframe_by_name = dataframe.drop_duplicates("Name").set_index("Name")
            for item in sorted(selected_rows, key=lambda row: row["Name"].casefold()):
                name = item["Name"]
                row_columns = st.columns([0.7, 4.3, 1.4, 1.1])
                if image_column and name in dataframe_by_name.index:
                    thumbnail = image_url(dataframe_by_name.at[name, image_column])
                    if thumbnail:
                        row_columns[0].image(thumbnail, width=48)
                row_columns[1].write(name)
                quantity = row_columns[2].number_input(
                    f"Copies of {name}",
                    min_value=0,
                    max_value=50,
                    value=int(st.session_state["selected_cards"].get(name, 0)),
                    step=1,
                    label_visibility="collapsed",
                    key=stable_key("selected_qty_v12", name),
                )
                if quantity != st.session_state["selected_cards"][name]:
                    st.session_state["selected_cards"][name] = int(quantity)
                    st.session_state["final_pdf"] = None
                    st.session_state["pdf_selection_signature"] = None
                row_columns[3].button(
                    "Remove",
                    key=stable_key("remove_v12", name),
                    use_container_width=True,
                    on_click=remove_card,
                    args=(name,),
                )

    with builder_right:
        st.subheader("PDF")
        include_images = st.checkbox(
            "Include card images",
            value=True,
            disabled=not image_column,
            help="Images are downloaded temporarily and passed to the PDF generator as local files.",
        )

        # Recalculate because quantity inputs above can change selection during this run.
        selected_rows = selection_rows(st.session_state["selected_cards"])
        selection_signature = (
            tuple(sorted((row["Name"], row["Copies"]) for row in selected_rows)),
            bool(include_images),
        )

        if st.button("Generate final PDF", type="primary", use_container_width=True):
            if not selected_rows:
                st.warning("No cards selected.")
            else:
                try:
                    with st.spinner("Preparing cards and images…"):
                        pdf_bytes, warnings = generate_pdf_bytes(
                            dataframe,
                            selected_rows,
                            generator_path,
                            image_column,
                            include_images,
                        )
                    st.session_state["final_pdf"] = pdf_bytes
                    st.session_state["pdf_selection_signature"] = selection_signature
                    st.session_state["image_warnings"] = warnings
                    st.success("Final PDF generated.")
                except Exception as error:
                    st.error("Final PDF generation failed.")
                    st.code(str(error))

        if st.session_state["image_warnings"]:
            with st.expander(
                f'{len(st.session_state["image_warnings"])} image(s) could not be downloaded'
            ):
                for warning in st.session_state["image_warnings"]:
                    st.write(f"- {warning}")

        pdf_is_current = (
            st.session_state["final_pdf"]
            and st.session_state["pdf_selection_signature"] == selection_signature
        )
        if pdf_is_current:
            st.download_button(
                "Download final PDF",
                data=st.session_state["final_pdf"],
                file_name="chasm_cards.pdf",
                mime="application/pdf",
                use_container_width=True,
            )
        elif st.session_state["final_pdf"]:
            st.info("The selection changed. Generate the PDF again to update it.")

        st.caption(
            "The app passes local image paths in the detected image column. The PDF generator "
            "must place that column in the artwork area of its card template."
        )

with tabs[1]:
    st.subheader("Card Library")
    st.caption("Browse the full game, search cards, apply filters, and add cards to your print list.")

    search_column, type_filter_column = st.columns([2, 1])
    with search_column:
        search_text = st.text_input(
            "Search cards",
            placeholder="Search by name or card text…",
            key="library_search_v12",
        )
    with type_filter_column:
        type_values = render_filter(
            dataframe, columns["type"], "Card type", "type_filter_v12"
        )

    filter_columns = st.columns(4)
    with filter_columns[0]:
        depth_values = render_filter(
            dataframe, columns["depth"], "Depth", "depth_filter_v12"
        )
    with filter_columns[1]:
        range_values = render_filter(
            dataframe, columns["range"], "Range", "range_filter_v12"
        )
    with filter_columns[2]:
        speed_values = render_filter(
            dataframe,
            columns["speed"],
            "Event speed",
            "speed_filter_v12",
            "Relevant to Event cards.",
        )
    with filter_columns[3]:
        equip_values = render_filter(
            dataframe,
            columns["equip_slots"],
            "Item equip slots",
            "equip_filter_v12",
            "Relevant to Item cards.",
        )

    filtered = dataframe.copy()
    filtered = filter_by_values(filtered, columns["type"], type_values)
    filtered = filter_by_values(filtered, columns["depth"], depth_values)
    filtered = filter_by_values(filtered, columns["range"], range_values)
    filtered = filter_by_values(filtered, columns["speed"], speed_values)
    filtered = filter_by_values(filtered, columns["equip_slots"], equip_values)

    if search_text.strip():
        searchable_columns = ["Name"]
        if columns["rules"]:
            searchable_columns.append(columns["rules"])
        search_blob = filtered[searchable_columns].agg(" ".join, axis=1).map(normalize)
        filtered = filtered[search_blob.str.contains(normalize(search_text), regex=False)]

    result_controls = st.columns([1, 1, 2])
    result_controls[0].metric("Matching cards", len(filtered))
    with result_controls[1]:
        page_size = st.selectbox(
            "Cards per page", [12, 24, 48], index=1, key="page_size_v12"
        )

    page_count = max(1, (len(filtered) + page_size - 1) // page_size)
    if int(st.session_state.get("page_v12", 1)) > page_count:
        st.session_state["page_v12"] = page_count
    with result_controls[2]:
        page_number = st.number_input(
            "Page", min_value=1, max_value=page_count, value=1, step=1, key="page_v12"
        )

    start = (int(page_number) - 1) * page_size
    page = filtered.iloc[start : start + page_size]

    if page.empty:
        st.info("No cards match the current search and filters.")
    else:
        for group_start in range(0, len(page), 4):
            card_columns = st.columns(4)
            for card_column, (_, card) in zip(
                card_columns, page.iloc[group_start : group_start + 4].iterrows()
            ):
                name = card["Name"]
                with card_column:
                    with st.container(border=True):
                        source = image_url(card.get(image_column, "")) if image_column else ""
                        if source:
                            st.image(source, use_container_width=True)
                        else:
                            st.markdown("### No image")
                            st.caption("Add an image URL in Cards Data.")

                        st.markdown(f"**{name}**")
                        metadata = metadata_for_card(card, columns)
                        if metadata:
                            st.caption(metadata)
                        rules_text = ""
                        is_mythic = False
                        if columns["rules"]:
                            rules_text, is_mythic = parse_mythic_rules(
                                card.get(columns["rules"], "")
                            )
                        if is_mythic:
                            st.markdown("🟨 **MYTHIC**")
                        if rules_text:
                            if len(rules_text) > 180:
                                rules_text = rules_text[:177].rstrip() + "…"
                            st.write(rules_text)

                        copies = int(st.session_state["selected_cards"].get(name, 0))
                        if copies:
                            st.caption(f"In print list: {copies}")
                        st.button(
                            "Add to print list",
                            key=stable_key("gallery_add_v12", name),
                            use_container_width=True,
                            on_click=add_cards,
                            args=(name,),
                        )
