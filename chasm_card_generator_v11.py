
from __future__ import annotations
import argparse
import re
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import pandas as pd
from reportlab.lib.colors import Color, black, red
from reportlab.lib.pagesizes import A4
from reportlab.pdfbase.pdfmetrics import stringWidth
from reportlab.lib.utils import simpleSplit
from reportlab.pdfgen import canvas

CONFIG = {
    "excel_path": "Playtesting.xlsx",
    "sheet_name": "Cards Data",
    "selection_file": None,
    "output_pdf": "chasm_cards_v9.pdf",

    "card_width_mm": 63.0,
    "card_height_mm": 88.0,

    "margin_mm": 5.0,
    "gap_x_mm": 2.0,
    "gap_y_mm": 2.0,
    "crop_marks": True,

    "type_styles": {
        "Dweller": {"fill_rgb": (0.25, 0.50, 0.85)},
        "Voyager": {"fill_rgb": (0.55, 0.55, 0.58)},
        "Relic":   {"fill_rgb": (0.50, 0.28, 0.62)},
        "Terrain": {"fill_rgb": (0.90, 0.76, 0.18)},
        "Stash":   {"fill_rgb": (0.57, 0.39, 0.24)},
        "Event":   {"fill_rgb": (0.75, 0.20, 0.18)},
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


def mm(v: float) -> float:
    return v * 72.0 / 25.4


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
    return str(value).strip()


def load_card_data(excel_path: str, sheet_name: str) -> pd.DataFrame:
    df = pd.read_excel(excel_path, sheet_name=sheet_name)
    df = df[df["Name"].notna()].copy()
    for col in df.columns:
        df[col] = df[col].apply(normalize_text)
    return df


def load_selection(selection_file: Optional[str]) -> Optional[pd.DataFrame]:
    if not selection_file:
        return None
    path = Path(selection_file)
    if not path.exists():
        raise FileNotFoundError(f"Selection file not found: {selection_file}")

    if path.suffix.lower() == ".txt":
        names = [line.strip() for line in path.read_text(encoding="utf-8").splitlines() if line.strip()]
        return pd.DataFrame({"Name": names, "Copies": [1] * len(names)})

    if path.suffix.lower() == ".csv":
        sel = pd.read_csv(path)
        if "Name" not in sel.columns:
            raise ValueError("Selection CSV must contain a 'Name' column.")
        if "Copies" not in sel.columns:
            sel["Copies"] = 1
        sel["Copies"] = sel["Copies"].fillna(1).astype(int)
        return sel[["Name", "Copies"]]

    raise ValueError("selection_file must be .txt or .csv")


def expand_selected_cards(df: pd.DataFrame, selection: Optional[pd.DataFrame]) -> pd.DataFrame:
    if selection is None:
        return df.copy()

    merged = selection.merge(df, on="Name", how="left", indicator=True)
    missing = merged.loc[merged["_merge"] == "left_only", "Name"].tolist()
    if missing:
        raise ValueError("These selected card names were not found in the Excel sheet:\n- " + "\n- ".join(missing))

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
    for para in (text.splitlines() if text else [""]):
        wrapped = simpleSplit(para, font_name, font_size, width)
        lines.extend(wrapped if wrapped else [""])
    return lines


def fit_text_to_box(text: str, width: float, height: float, font_name: str = "Helvetica",
                    max_font: float = 7.2, min_font: float = 3.4, leading_ratio: float = 1.12) -> Tuple[float, float, List[str]]:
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


def fit_single_line(text: str, width: float, font_name: str = "Helvetica-Bold",
                    max_font: float = 11.0, min_font: float = 5.0) -> float:
    size = max_font
    while size >= min_font:
        if stringWidth(text, font_name, size) <= width:
            return size
        size -= 0.2
    return min_font


def parse_depth_values(depth_text: str) -> set[int]:
    depth_text = normalize_text(depth_text)
    found = set()
    for a, b in re.findall(r'(\d)\s*-\s*(\d)', depth_text):
        lo, hi = sorted((int(a), int(b)))
        found.update(range(lo, hi + 1))
    if not found:
        for d in re.findall(r'\d', depth_text):
            found.add(int(d))
    return {n for n in found if 0 <= n <= 9}


def bottom_value(row: Dict) -> str:
    card_type = normalize_text(row.get("Card Type"))
    if card_type in {"Dweller", "Voyager"}:
        return normalize_text(row.get("Survival/Oxygen"))
    if card_type == "Event":
        speed_val = normalize_text(row.get("Reaction(Speed)"))
        return f"Speed = {speed_val}" if speed_val else ""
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

    for n in range(10):
        yy = y + h - top_pad - (n * step)
        c.setFillColor(red if n in active else black)
        c.setFont("Helvetica-Bold", 7.8)
        c.drawCentredString(x + w / 2, yy - 2.8, str(n))


def draw_card(c, row: Dict, x: float, y: float, cw: float, ch: float):
    card_type = normalize_text(row.get("Card Type"))
    fill_rgb = CONFIG["type_styles"].get(card_type, {"fill_rgb": (0.2, 0.2, 0.2)})["fill_rgb"]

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
    strip_w = 16 if has_depth_strip else 0  # keep v4-like width reference
    strip_gap = 4 if has_depth_strip else 0

    # Shrink all other boxes horizontally by the same amount, preserving vertical proportions
    content_x = inner_x
    content_w = inner_w - strip_w - strip_gap if has_depth_strip else inner_w
    strip_x = content_x + content_w + strip_gap if has_depth_strip else None

    # fixed heights requested by user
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

    # title box
    c.setFillColor(Color(1, 1, 1, alpha=0.92))
    c.roundRect(content_x, title_y, content_w, title_h, 5, stroke=0, fill=1)
    title = normalize_text(row.get("Name"))
    title_font = fit_single_line(title, content_w - 8, "Helvetica-Bold", 10.2, 5.0)
    c.setFillColor(black)
    c.setFont("Helvetica-Bold", title_font)
    c.drawCentredString(content_x + content_w / 2, title_y + (title_h - title_font) / 2 + 2.0, title)

    # art box
    c.setFillColor(Color(1, 1, 1, alpha=0.18))
    c.roundRect(content_x, art_y, content_w, art_h, 5, stroke=0, fill=1)

    # type box
    type_text = TYPE_LABELS.get(card_type, card_type.upper())
    c.setFillColor(Color(1, 1, 1, alpha=0.92))
    c.roundRect(content_x, type_y, content_w, type_h, 4, stroke=0, fill=1)
    type_font = fit_single_line(type_text, content_w - 8, "Helvetica-Bold", 7.0, 4.6)
    c.setFillColor(black)
    c.setFont("Helvetica-Bold", type_font)
    c.drawCentredString(content_x + content_w / 2, type_y + (type_h - type_font) / 2 + 1.6, type_text)

    # rules text box
    c.setFillColor(Color(1, 1, 1, alpha=0.92))
    c.roundRect(content_x, text_y, content_w, text_h, 5, stroke=0, fill=1)

    ability = normalize_text(row.get("Ability"))
    tpad_x = 4.2
    tpad_y = 3.8
    max_font = 7.2 if card_type == "Stash" else 7.0
    font, leading, lines = fit_text_to_box(
        ability,
        width=content_w - 2 * tpad_x,
        height=text_h - 2 * tpad_y,
        font_name="Helvetica",
        max_font=max_font,
        min_font=3.4,
    )
    c.setFillColor(black)
    c.setFont("Helvetica", font)
    y_top = text_y + text_h - tpad_y - font
    for line in lines:
        c.drawString(content_x + tpad_x, y_top, line)
        y_top -= leading

    # bottom value box
    needs_bottom_box = card_type in {"Dweller", "Voyager", "Event", "Stash"}
    if needs_bottom_box:
        value = bottom_value(row)
        box_h = min(bottom_h, 14)

        if card_type == "Event":
            box_w = min(content_w, max(24, stringWidth(value or "Speed = 0", "Helvetica-Bold", 7.0) + 10))
        elif card_type == "Stash":
            box_w = min(content_w, max(24, stringWidth(value or "0", "Helvetica-Bold", 7.0) + 10))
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
            c.drawCentredString(box_x + box_w / 2, box_y + (box_h - size) / 2 + 1.8, value)

    # full-height depth strip, using nearly the full inner card height
    if has_depth_strip and strip_x is not None:
        draw_depth_strip(c, strip_x, inner_y, strip_w, inner_h, normalize_text(row.get("Depth level")))


def build_pdf(df: pd.DataFrame):
    page_w, page_h = A4
    margin = mm(CONFIG["margin_mm"])
    gap_x = mm(CONFIG["gap_x_mm"])
    gap_y = mm(CONFIG["gap_y_mm"])
    cw = mm(CONFIG["card_width_mm"])
    ch = mm(CONFIG["card_height_mm"])

    cols = 3
    rows = 3
    c = canvas.Canvas(CONFIG["output_pdf"], pagesize=A4)
    per_page = cols * rows

    for idx, (_, row) in enumerate(df.iterrows()):
        slot = idx % per_page
        if idx > 0 and slot == 0:
            c.showPage()

        r = slot // cols
        col = slot % cols
        x = margin + col * (cw + gap_x)
        y = page_h - margin - (r + 1) * ch - r * gap_y

        draw_card(c, row.to_dict(), x, y, cw, ch)
        if CONFIG["crop_marks"]:
            draw_crop_marks(c, x, y, cw, ch)

    c.save()
    print(f"Created {CONFIG['output_pdf']} with {len(df)} cards.")


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--excel", default=None)
    parser.add_argument("--selection", default=None)
    parser.add_argument("--output", default=None)
    args = parser.parse_args()

    excel_path = args.excel or CONFIG["excel_path"]
    selection_file = args.selection if args.selection is not None else CONFIG["selection_file"]
    output_pdf = args.output or CONFIG["output_pdf"]
    CONFIG["output_pdf"] = output_pdf

    df = load_card_data(excel_path, CONFIG["sheet_name"])
    selection = load_selection(selection_file)
    df = expand_selected_cards(df, selection)
    build_pdf(df)


if __name__ == "__main__":
    main()
