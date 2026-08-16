from __future__ import annotations

import argparse
import re
import sys
from functools import lru_cache
from io import BytesIO
from pathlib import Path
from typing import Dict, List, Optional, Tuple
from urllib.parse import parse_qs, urlparse
from urllib.request import Request, urlopen

import pandas as pd
from reportlab.lib.colors import Color, black, red
from reportlab.lib.pagesizes import A4
from reportlab.lib.utils import ImageReader, simpleSplit
from reportlab.pdfbase.pdfmetrics import stringWidth
from reportlab.pdfgen import canvas


CONFIG = {
    "excel_path": "Playtesting.xlsx",
    "sheet_name": "Cards Data",
    "selection_file": None,
    "output_pdf": "chasm_cards_v12.pdf",
    "card_width_mm": 63.0,
    "card_height_mm": 88.0,
    "margin_mm": 5.0,
    "gap_x_mm": 2.0,
    "gap_y_mm": 2.0,
    "crop_marks": True,
    "max_image_bytes": 15 * 1024 * 1024,
    "mythic_type_fill_rgb": (0.93, 0.70, 0.20),
    "type_styles": {
        "Dweller": {"fill_rgb": (0.25, 0.50, 0.85)},
        "Voyager": {"fill_rgb": (0.55, 0.55, 0.58)},
        "Relic": {"fill_rgb": (0.50, 0.28, 0.62)},
        "Terrain": {"fill_rgb": (0.90, 0.76, 0.18)},
        "Stash": {"fill_rgb": (0.57, 0.39, 0.24)},
        "Event": {"fill_rgb": (0.75, 0.20, 0.18)},
    },
}

TYPE_LABELS = {
    "Dweller": "DWELLER",
    "Voyager": "VOYAGER",
    "Relic": "RELIC",
    "Terrain": "TERRAIN",
    "Stash": "STASH ITEM",
    "Event": "EVENT",
}

IMAGE_COLUMN_ALIASES = (
    "Image",
    "Image URL",
    "Card Image",
    "Card Image URL",
    "Artwork",
    "Art",
    "Picture",
    "תמונה",
    "קישור לתמונה",
)

MYTHIC_WORD_PATTERN = re.compile(r"\bmythic\b", re.IGNORECASE)
MYTHIC_TOKEN_PATTERN = re.compile(
    r"(?:[ \t]*[,;:|/\\-][ \t]*)?\bmythic\b"
    r"(?:[ \t]*[,;:|/\\.\-][ \t]*)?",
    re.IGNORECASE,
)
ZERO_WIDTH_TRANSLATION = str.maketrans("", "", "\u200b\u200c\u200d\ufeff")

def mm(value: float) -> float:
    return value * 72.0 / 25.4


def normalize_text(value) -> str:
    if value is None:
        return ""
    try:
        if pd.isna(value):
            return ""
    except Exception:
        pass
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    text = str(value).strip()
    whole_number = re.fullmatch(r"([+-]?\d+)\.0+", text)
    return whole_number.group(1) if whole_number else text


def normalize_column_name(value: str) -> str:
    return re.sub(r"\s+", " ", normalize_text(value)).casefold()


def normalize_whole_number(value) -> str:
    text = normalize_text(value)
    whole_number = re.fullmatch(r"([+-]?\d+)\.0+", text)
    return whole_number.group(1) if whole_number else text


def parse_mythic_ability(value) -> Tuple[str, bool]:
    ability = normalize_text(value).translate(ZERO_WIDTH_TRANSLATION)
    is_mythic = bool(MYTHIC_WORD_PATTERN.search(ability))
    if not is_mythic:
        return ability, False

    remaining_lines = []
    for line in ability.splitlines():
        cleaned_line = MYTHIC_TOKEN_PATTERN.sub("", line)
        cleaned_line = re.sub(r"[ \t]{2,}", " ", cleaned_line).strip()
        if cleaned_line:
            remaining_lines.append(cleaned_line)
    return "\n".join(remaining_lines).strip(), True


def load_card_data(excel_path: str, sheet_name: str) -> pd.DataFrame:
    df = pd.read_excel(excel_path, sheet_name=sheet_name)
    df = df[df["Name"].notna()].copy()
    for column in df.columns:
        df[column] = df[column].apply(normalize_text)
    return df


def load_selection(selection_file: Optional[str]) -> Optional[pd.DataFrame]:
    if not selection_file:
        return None
    path = Path(selection_file)
    if not path.exists():
        raise FileNotFoundError(f"Selection file not found: {selection_file}")

    if path.suffix.lower() == ".txt":
        names = [
            line.strip()
            for line in path.read_text(encoding="utf-8").splitlines()
            if line.strip()
        ]
        return pd.DataFrame({"Name": names, "Copies": [1] * len(names)})

    if path.suffix.lower() == ".csv":
        selection = pd.read_csv(path)
        if "Name" not in selection.columns:
            raise ValueError("Selection CSV must contain a 'Name' column.")
        if "Copies" not in selection.columns:
            selection["Copies"] = 1
        selection["Copies"] = selection["Copies"].fillna(1).astype(int)
        return selection[["Name", "Copies"]]

    raise ValueError("selection_file must be .txt or .csv")


def expand_selected_cards(
    df: pd.DataFrame, selection: Optional[pd.DataFrame]
) -> pd.DataFrame:
    if selection is None:
        return df.copy()

    merged = selection.merge(df, on="Name", how="left", indicator=True)
    missing = merged.loc[merged["_merge"] == "left_only", "Name"].tolist()
    if missing:
        raise ValueError(
            "These selected card names were not found in the Excel sheet:\n- "
            + "\n- ".join(missing)
        )

    merged = merged[merged["_merge"] == "both"].copy()
    expanded_rows = []
    for _, row in merged.iterrows():
        copies = int(row["Copies"])
        row_dict = row.drop(labels=["Copies", "_merge"]).to_dict()
        for _ in range(max(copies, 0)):
            expanded_rows.append(row_dict)
    return pd.DataFrame(expanded_rows)


def draw_crop_marks(c, x, y, w, h, mark_len=5):
    c.setStrokeColor(black)
    c.setLineWidth(0.5)
    c.line(x - mark_len, y, x - 1, y)
    c.line(x, y - mark_len, x, y - 1)
    c.line(x + w + 1, y, x + w + mark_len, y)
    c.line(x + w, y - mark_len, x + w, y - 1)
    c.line(x - mark_len, y + h, x - 1, y + h)
    c.line(x, y + h + 1, x, y + h + mark_len)
    c.line(x + w + 1, y + h, x + w + mark_len, y + h)
    c.line(x + w, y + h + 1, x + w, y + h + mark_len)


def split_lines(text: str, font_name: str, font_size: float, width: float) -> List[str]:
    lines: List[str] = []
    for paragraph in (text.splitlines() if text else [""]):
        wrapped = simpleSplit(paragraph, font_name, font_size, width)
        lines.extend(wrapped if wrapped else [""])
    return lines


def fit_text_to_box(
    text: str,
    width: float,
    height: float,
    font_name: str = "Helvetica",
    max_font: float = 7.2,
    min_font: float = 3.4,
    leading_ratio: float = 1.12,
) -> Tuple[float, float, List[str]]:
    size = max_font
    while size >= min_font:
        leading = size * leading_ratio
        lines = split_lines(text, font_name, size, width)
        if len(lines) * leading <= height:
            return size, leading, lines
        size -= 0.2
    size = min_font
    leading = size * leading_ratio
    return size, leading, split_lines(text, font_name, size, width)


def fit_single_line(
    text: str,
    width: float,
    font_name: str = "Helvetica-Bold",
    max_font: float = 11.0,
    min_font: float = 5.0,
) -> float:
    size = max_font
    while size >= min_font:
        if stringWidth(text, font_name, size) <= width:
            return size
        size -= 0.2
    return min_font


def parse_depth_values(depth_text: str) -> set[int]:
    depth_text = normalize_text(depth_text)
    found = set()
    for first, last in re.findall(r"(\d)\s*-\s*(\d)", depth_text):
        low, high = sorted((int(first), int(last)))
        found.update(range(low, high + 1))
    if not found:
        for depth in re.findall(r"\d", depth_text):
            found.add(int(depth))
    return {number for number in found if 0 <= number <= 9}


def bottom_value(row: Dict) -> str:
    card_type = normalize_text(row.get("Card Type"))
    if card_type in {"Dweller", "Voyager"}:
        return normalize_whole_number(row.get("Survival/Oxygen"))
    if card_type == "Event":
        speed_value = normalize_whole_number(row.get("Reaction(Speed)"))
        return f"Speed = {speed_value}" if speed_value else ""
    if card_type == "Stash":
        return normalize_text(row.get("Equip"))
    return ""


def draw_depth_strip(c, x: float, y: float, w: float, h: float, depth_text: str):
    active = parse_depth_values(depth_text)
    c.setFillColor(Color(1, 1, 1, alpha=0.94))
    c.roundRect(x, y, w, h, 6, stroke=0, fill=1)

    top_pad = 7
    bottom_pad = 7
    usable_h = max(1, h - top_pad - bottom_pad)
    step = usable_h / 9.0

    for number in range(10):
        yy = y + h - top_pad - (number * step)
        c.setFillColor(red if number in active else black)
        c.setFont("Helvetica-Bold", 7.8)
        c.drawCentredString(x + w / 2, yy - 2.8, str(number))


def image_source_from_row(row: Dict) -> str:
    columns_by_name = {
        normalize_column_name(column): column for column in row.keys()
    }
    for alias in IMAGE_COLUMN_ALIASES:
        actual_column = columns_by_name.get(normalize_column_name(alias))
        if actual_column:
            source = normalize_text(row.get(actual_column))
            if source:
                return downloadable_image_url(extract_image_source(source))
    return ""


def extract_image_source(value: str) -> str:
    value = normalize_text(value)
    if not value:
        return ""

    formula = re.match(r'^=IMAGE\(\s*["\']([^"\']+)["\']', value, re.IGNORECASE)
    if formula:
        value = formula.group(1)

    markdown = re.match(
        r"^!\[[^\]]*\]\((https?://[^)]+)\)$", value, re.IGNORECASE
    )
    if markdown:
        value = markdown.group(1)

    html_image = re.search(
        r'<img[^>]+src=["\']([^"\']+)["\']', value, re.IGNORECASE
    )
    if html_image:
        value = html_image.group(1)
    return value.strip()


def google_drive_file_id(url: str):
    parsed = urlparse(url)
    if "drive.google.com" not in parsed.netloc and "docs.google.com" not in parsed.netloc:
        return None
    match = re.search(r"/file/d/([^/]+)", parsed.path)
    if match:
        return match.group(1)
    query = parse_qs(parsed.query)
    return query.get("id", [None])[0]


def downloadable_image_url(url: str) -> str:
    drive_id = google_drive_file_id(url)
    if drive_id:
        return f"https://drive.google.com/thumbnail?id={drive_id}&sz=w2000"
    return url


@lru_cache(maxsize=256)
def load_image_reader(source: str) -> ImageReader:
    parsed = urlparse(source)
    if parsed.scheme in {"http", "https"}:
        request = Request(
            downloadable_image_url(source),
            headers={"User-Agent": "Chasm-Card-Generator/12"},
        )
        with urlopen(request, timeout=20) as response:
            data = response.read(CONFIG["max_image_bytes"] + 1)
        if len(data) > CONFIG["max_image_bytes"]:
            raise ValueError("image is larger than 15 MB")
        return ImageReader(BytesIO(data))

    path = Path(source).expanduser()
    if not path.exists():
        raise FileNotFoundError(f"image file not found: {source}")
    return ImageReader(str(path))


def draw_card_art(c, row: Dict, x: float, y: float, w: float, h: float) -> bool:
    source = image_source_from_row(row)
    if not source:
        return False

    try:
        image = load_image_reader(source)
        image_width, image_height = image.getSize()
        if image_width <= 0 or image_height <= 0:
            raise ValueError("image has invalid dimensions")

        # Cover the artwork box while retaining aspect ratio; excess is clipped.
        scale = max(w / image_width, h / image_height)
        draw_width = image_width * scale
        draw_height = image_height * scale
        draw_x = x + (w - draw_width) / 2
        draw_y = y + (h - draw_height) / 2

        c.saveState()
        c.setFillAlpha(1.0)
        c.setStrokeAlpha(1.0)
        clipping_path = c.beginPath()
        clipping_path.roundRect(x, y, w, h, 5)
        c.clipPath(clipping_path, stroke=0, fill=0)
        c.drawImage(
            image,
            draw_x,
            draw_y,
            width=draw_width,
            height=draw_height,
            mask="auto",
        )
        c.restoreState()

        c.setStrokeColor(Color(1, 1, 1, alpha=0.35))
        c.setLineWidth(0.5)
        c.roundRect(x, y, w, h, 5, stroke=1, fill=0)
        return True
    except Exception as error:
        card_name = normalize_text(row.get("Name")) or "Unknown card"
        print(
            f"Warning: could not render image for {card_name}: {error}",
            file=sys.stderr,
        )
        return False


def draw_card(c, row: Dict, x: float, y: float, cw: float, ch: float):
    card_type = normalize_text(row.get("Card Type"))
    ability, is_mythic = parse_mythic_ability(row.get("Ability"))
    fill_rgb = CONFIG["type_styles"].get(
        card_type, {"fill_rgb": (0.2, 0.2, 0.2)}
    )["fill_rgb"]

    c.setFillColor(Color(*fill_rgb))
    c.setStrokeColor(black)
    c.setLineWidth(1.0)
    c.roundRect(x, y, cw, ch, 8, stroke=1, fill=1)

    pad = 6
    gap = 3
    inner_x = x + pad
    inner_y = y + pad
    inner_w = cw - 2 * pad
    inner_h = ch - 2 * pad

    has_depth_strip = card_type not in {"Event", "Stash"}
    strip_w = 16 if has_depth_strip else 0
    strip_gap = 4 if has_depth_strip else 0

    content_x = inner_x
    content_w = inner_w - strip_w - strip_gap if has_depth_strip else inner_w
    strip_x = content_x + content_w + strip_gap if has_depth_strip else None

    title_h = mm(8)
    art_h = mm(36)
    type_h = mm(6)
    text_h = mm(24)
    bottom_h = mm(8)

    title_y = y + ch - pad - title_h
    art_y = title_y - gap - art_h
    type_y = art_y - gap - type_h
    text_y = type_y - gap - text_h
    bottom_y = inner_y

    c.setFillColor(Color(1, 1, 1, alpha=0.92))
    c.roundRect(content_x, title_y, content_w, title_h, 5, stroke=0, fill=1)
    title = normalize_text(row.get("Name"))
    title_font = fit_single_line(title, content_w - 8, "Helvetica-Bold", 10.2, 5.0)
    c.setFillColor(black)
    c.setFont("Helvetica-Bold", title_font)
    c.drawCentredString(
        content_x + content_w / 2,
        title_y + (title_h - title_font) / 2 + 2.0,
        title,
    )

    c.setFillColor(Color(1, 1, 1, alpha=0.18))
    c.roundRect(content_x, art_y, content_w, art_h, 5, stroke=0, fill=1)
    draw_card_art(c, row, content_x, art_y, content_w, art_h)

    type_text = TYPE_LABELS.get(card_type, card_type.upper())
    if is_mythic:
        c.setFillColor(Color(*CONFIG["mythic_type_fill_rgb"]))
    else:
        c.setFillColor(Color(1, 1, 1, alpha=0.92))
    c.roundRect(content_x, type_y, content_w, type_h, 4, stroke=0, fill=1)
    type_font = fit_single_line(type_text, content_w - 8, "Helvetica-Bold", 7.0, 4.6)
    c.setFillColor(black)
    c.setFont("Helvetica-Bold", type_font)
    c.drawCentredString(
        content_x + content_w / 2,
        type_y + (type_h - type_font) / 2 + 1.6,
        type_text,
    )

    c.setFillColor(Color(1, 1, 1, alpha=0.92))
    c.roundRect(content_x, text_y, content_w, text_h, 5, stroke=0, fill=1)

    text_padding_x = 4.2
    text_padding_y = 3.8
    max_font = 7.2 if card_type == "Stash" else 7.0
    font, leading, lines = fit_text_to_box(
        ability,
        width=content_w - 2 * text_padding_x,
        height=text_h - 2 * text_padding_y,
        font_name="Helvetica",
        max_font=max_font,
        min_font=3.4,
    )
    c.setFillColor(black)
    c.setFont("Helvetica", font)
    y_top = text_y + text_h - text_padding_y - font
    for line in lines:
        c.drawString(content_x + text_padding_x, y_top, line)
        y_top -= leading

    needs_bottom_box = card_type in {"Dweller", "Voyager", "Event", "Stash"}
    if needs_bottom_box:
        value = bottom_value(row)
        box_h = min(bottom_h, 14)

        if card_type == "Event":
            box_w = min(
                content_w,
                max(24, stringWidth(value or "Speed = 0", "Helvetica-Bold", 7.0) + 10),
            )
        elif card_type == "Stash":
            box_w = min(
                content_w,
                max(24, stringWidth(value or "0", "Helvetica-Bold", 7.0) + 10),
            )
        else:
            box_w = box_h

        box_x = content_x + (content_w - box_w) / 2
        box_y = bottom_y + (bottom_h - box_h) / 2

        c.setFillColor(Color(1, 1, 1, alpha=0.92))
        c.roundRect(box_x, box_y, box_w, box_h, 4, stroke=0, fill=1)

        if value:
            size = fit_single_line(value, box_w - 3, "Helvetica-Bold", 9.0, 5.8)
            c.setFillColor(black)
            c.setFont("Helvetica-Bold", size)
            c.drawCentredString(
                box_x + box_w / 2,
                box_y + (box_h - size) / 2 + 1.8,
                value,
            )

    if has_depth_strip and strip_x is not None:
        draw_depth_strip(
            c,
            strip_x,
            inner_y,
            strip_w,
            inner_h,
            normalize_text(row.get("Depth level")),
        )


def render_card_preview_png(row: Dict, scale: float = 2.2) -> bytes:
    """Render one card to PNG through the same ReportLab drawing path as the PDF."""
    try:
        import pypdfium2 as pdfium
    except ImportError as error:
        raise RuntimeError(
            "Card Library previews require pypdfium2. Add it to requirements.txt."
        ) from error

    card_width = mm(CONFIG["card_width_mm"])
    card_height = mm(CONFIG["card_height_mm"])
    preview_margin = 1.0
    pdf_buffer = BytesIO()
    preview_canvas = canvas.Canvas(
        pdf_buffer,
        pagesize=(card_width + 2 * preview_margin, card_height + 2 * preview_margin),
        pageCompression=1,
    )
    draw_card(
        preview_canvas,
        row,
        preview_margin,
        preview_margin,
        card_width,
        card_height,
    )
    preview_canvas.showPage()
    preview_canvas.save()

    document = pdfium.PdfDocument(pdf_buffer.getvalue())
    page = document[0]
    bitmap = page.render(scale=scale)
    preview_image = bitmap.to_pil()
    png_buffer = BytesIO()
    try:
        preview_image.save(png_buffer, format="PNG", optimize=True)
        return png_buffer.getvalue()
    finally:
        preview_image.close()
        bitmap.close()
        page.close()
        document.close()


def build_pdf(df: pd.DataFrame):
    page_width, page_height = A4
    margin = mm(CONFIG["margin_mm"])
    gap_x = mm(CONFIG["gap_x_mm"])
    gap_y = mm(CONFIG["gap_y_mm"])
    card_width = mm(CONFIG["card_width_mm"])
    card_height = mm(CONFIG["card_height_mm"])

    columns = 3
    rows = 3
    pdf = canvas.Canvas(CONFIG["output_pdf"], pagesize=A4)
    per_page = columns * rows

    for index, (_, row) in enumerate(df.iterrows()):
        slot = index % per_page
        if index > 0 and slot == 0:
            pdf.showPage()

        row_number = slot // columns
        column_number = slot % columns
        x = margin + column_number * (card_width + gap_x)
        y = page_height - margin - (row_number + 1) * card_height - row_number * gap_y

        draw_card(pdf, row.to_dict(), x, y, card_width, card_height)
        if CONFIG["crop_marks"]:
            draw_crop_marks(pdf, x, y, card_width, card_height)

    pdf.save()
    print(f"Created {CONFIG['output_pdf']} with {len(df)} cards.")


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--excel", default=None)
    parser.add_argument("--selection", default=None)
    parser.add_argument("--output", default=None)
    arguments = parser.parse_args()

    excel_path = arguments.excel or CONFIG["excel_path"]
    selection_file = (
        arguments.selection
        if arguments.selection is not None
        else CONFIG["selection_file"]
    )
    CONFIG["output_pdf"] = arguments.output or CONFIG["output_pdf"]

    dataframe = load_card_data(excel_path, CONFIG["sheet_name"])
    selection = load_selection(selection_file)
    dataframe = expand_selected_cards(dataframe, selection)
    build_pdf(dataframe)


if __name__ == "__main__":
    main()
