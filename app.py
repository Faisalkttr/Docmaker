"""
Streamlit app: upload photos + text, generate a clean photo-report .docx.

Run locally:   streamlit run doc_maker.py
Deploy:        push to GitHub -> connect repo at share.streamlit.io

requirements.txt
    streamlit>=1.30
    python-docx
    pillow
    pillow-heif      # optional: lets you upload iPhone .HEIC photos
"""

import base64
import io
import math
import re
from dataclasses import dataclass, field

from PIL import Image, ImageOps
from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_ROW_HEIGHT_RULE, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Inches, Pt

try:  # optional HEIC support (iPhone photos)
    from pillow_heif import register_heif_opener

    register_heif_opener()
    HEIC_OK = True
except ImportError:
    HEIC_OK = False


# ======================================================================
# Configuration
# ======================================================================

PAGE_SIZES = {
    "Letter (8.5 × 11 in)": (8.5, 11.0),
    "A4 (210 × 297 mm)": (8.27, 11.69),
    "Legal (8.5 × 14 in)": (8.5, 14.0),
}

# photos per page -> (rows, cols) on a PORTRAIT page.
# On a landscape page rows/cols are swapped, so e.g. 2 per page sits side by side.
LAYOUTS = {
    1: (1, 1),
    2: (2, 1),
    3: (3, 1),
    4: (2, 2),
    6: (3, 2),
    8: (4, 2),
    9: (3, 3),
    12: (4, 3),
    16: (4, 4),
    20: (5, 4),
}

QUALITY_PRESETS = {  # label -> dpi of embedded pixels
    "Email-friendly (small file)": 110,
    "Standard": 150,
    "Print quality (large file)": 220,
}

# Vertical space used per grid row besides the picture itself:
# cell top/bottom padding + inline-picture line slack + paragraph spacing.
ROW_OVERHEAD_IN = 0.16
CELL_PAD_TB_IN = 0.02
SAFETY_IN = 0.12  # whole-page slack so rounding never pushes a row onto a new page


@dataclass
class Options:
    page_size: tuple = (8.5, 11.0)
    landscape: bool = False
    margin_in: float = 0.4
    rows: int = 2
    cols: int = 2
    gutter_in: float = 0.1
    fit: str = "contain"  # "contain" = whole photo, "fill" = crop to fill the cell uniformly
    show_title: bool = True
    title_own_page: bool = False
    page_numbers: bool = False
    dpi: int = 150
    caption_pt: int = 9
    font: str = "Calibri"
    title: str = ""
    intro: str = ""
    extra: dict = field(default_factory=dict)


# ======================================================================
# Image handling
# ======================================================================

def _open_image(data: bytes) -> Image.Image:
    """Open, apply EXIF rotation, flatten transparency onto white."""
    img = Image.open(io.BytesIO(data))
    # Phone photos store rotation as an EXIF tag; bake it into the pixels
    # before measuring, or portrait shots end up sideways.
    img = ImageOps.exif_transpose(img)
    if img.mode in ("RGBA", "LA") or (img.mode == "P" and "transparency" in img.info):
        img = img.convert("RGBA")
        bg = Image.new("RGB", img.size, "white")  # plain convert() would make transparent areas black
        bg.paste(img, mask=img.split()[-1])
        return bg
    return img.convert("RGB")


def prepare_image(data: bytes, box_w: float, box_h: float, fit: str, dpi: int):
    """Return (jpeg BytesIO, width_in, height_in) fitted into a box_w x box_h cell."""
    img = _open_image(data)
    w_px, h_px = img.size

    if fit == "fill":
        # Center-crop to the cell's aspect ratio so every photo is the same size.
        box_aspect = box_h / box_w
        if h_px / w_px > box_aspect:
            new_h = max(1, int(w_px * box_aspect))
            top = (h_px - new_h) // 2
            img = img.crop((0, top, w_px, top + new_h))
        else:
            new_w = max(1, int(h_px / box_aspect))
            left = (w_px - new_w) // 2
            img = img.crop((left, 0, left + new_w, h_px))
        width_in, height_in = box_w, box_h
    else:
        # Contain: whole photo visible, aspect ratio preserved.
        aspect = h_px / w_px
        width_in, height_in = box_w, box_w * aspect
        if height_in > box_h:
            height_in = box_h
            width_in = box_h / aspect

    # Downscale to roughly the placed size at `dpi` so a 6000 px photo
    # doesn't bloat the file for a 3-inch cell. Never upscale.
    max_px = max(1, int(width_in * dpi))
    if img.width > max_px:
        img = img.resize((max_px, max(1, round(img.height * max_px / img.width))), Image.LANCZOS)

    buf = io.BytesIO()
    img.save(buf, format="JPEG", quality=85, optimize=True)
    buf.seek(0)
    return buf, width_in, height_in


def make_thumbnail_uri(data: bytes, size: int = 120) -> str:
    img = _open_image(data)
    img.thumbnail((size, size))
    buf = io.BytesIO()
    img.save(buf, format="JPEG", quality=70)
    return "data:image/jpeg;base64," + base64.b64encode(buf.getvalue()).decode()


# ======================================================================
# Layout maths
# ======================================================================

def effective_grid(opts: Options):
    """Rows/cols after accounting for orientation."""
    return (opts.cols, opts.rows) if opts.landscape else (opts.rows, opts.cols)


def page_dims(opts: Options):
    w, h = opts.page_size
    return (h, w) if opts.landscape else (w, h)


def footer_reserve(opts: Options) -> float:
    if not opts.page_numbers:
        return 0.0
    # Footer sits 0.2in from the bottom edge and is ~0.18in tall; if that
    # pokes above the bottom margin, Word pushes the body up by the overlap.
    return max(0.0, 0.2 + 0.2 - opts.margin_in) + 0.04


def estimate_header_height(opts: Options, usable_w: float) -> float:
    """Rough height (in) of the title + intro block on page 1."""
    h = 0.0
    if opts.show_title and opts.title.strip():
        chars_per_line = max(10, int(usable_w * 72 / (16 * 0.55)))
        lines = math.ceil(len(opts.title.strip()) / chars_per_line)
        h += lines * 0.32 + 0.08
    if opts.intro.strip():
        chars_per_line = max(10, int(usable_w * 72 / (11 * 0.5)))
        lines = sum(max(1, math.ceil(len(p) / chars_per_line)) for p in opts.intro.strip().splitlines())
        h += lines * 0.2 + 0.1
    return h


def caption_height(captions, cell_w: float, pt: int) -> float:
    """Height reserved for captions in each row (sized for the longest caption, max 3 lines)."""
    texts = [c for c in captions if c]
    if not texts:
        return 0.0
    chars_per_line = max(8, int(cell_w * 72 / (pt * 0.5)))
    lines = min(3, max(math.ceil(len(t) / chars_per_line) for t in texts))
    return lines * pt * 1.22 / 72 + 0.04


def cell_box(opts: Options, captions, reserve_top: float = 0.0):
    """Max (width, height) in inches a photo may take in one grid cell."""
    rows, cols = effective_grid(opts)
    page_w, page_h = page_dims(opts)
    usable_w = page_w - 2 * opts.margin_in
    usable_h = page_h - 2 * opts.margin_in - footer_reserve(opts) - reserve_top - SAFETY_IN
    col_w = usable_w / cols
    box_w = col_w - opts.gutter_in
    row_h = usable_h / rows
    box_h = row_h - ROW_OVERHEAD_IN - caption_height(captions, box_w, opts.caption_pt) - opts.gutter_in
    return max(box_w, 0.3), max(box_h, 0.3), col_w, row_h


# ======================================================================
# docx helpers
# ======================================================================

def _setup_section(doc, opts: Options):
    section = doc.sections[0]
    page_w, page_h = page_dims(opts)
    section.orientation = WD_ORIENT.LANDSCAPE if opts.landscape else WD_ORIENT.PORTRAIT
    section.page_width = Inches(page_w)
    section.page_height = Inches(page_h)
    for side in ("top_margin", "bottom_margin", "left_margin", "right_margin"):
        setattr(section, side, Inches(opts.margin_in))
    section.header_distance = Inches(0.2)
    section.footer_distance = Inches(0.2)
    if opts.page_numbers:
        _add_page_number_footer(section)


def _add_page_number_footer(section):
    p = section.footer.paragraphs[0]
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    fld = OxmlElement("w:fldSimple")
    fld.set(qn("w:instr"), "PAGE")
    run = OxmlElement("w:r")
    rpr = OxmlElement("w:rPr")
    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), "16")  # 8pt
    rpr.append(sz)
    run.append(rpr)
    t = OxmlElement("w:t")
    t.text = "1"
    run.append(t)
    fld.append(run)
    p._p.append(fld)


def _tight(paragraph):
    pf = paragraph.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing = 1.0


def _spacer(doc, page_break=False):
    """A ~1pt-tall paragraph. Used between tables (Word merges adjacent tables)
    and to start a new page without wasting a full blank line."""
    p = doc.add_paragraph()
    _tight(p)
    p.paragraph_format.page_break_before = page_break
    p.paragraph_format.line_spacing = Pt(1)
    run = p.add_run()
    run.font.size = Pt(1)
    return p


def _strip_table_borders(table):
    tbl_pr = table._tbl.tblPr
    borders = OxmlElement("w:tblBorders")
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:val"), "none")
        borders.append(el)
    tbl_pr.append(borders)


def _set_cell_margins(table, lr_in: float, tb_in: float):
    tbl_pr = table._tbl.tblPr
    mar = OxmlElement("w:tblCellMar")
    for edge, val in (("top", tb_in), ("bottom", tb_in), ("left", lr_in), ("right", lr_in)):
        el = OxmlElement(f"w:{edge}")
        el.set(qn("w:w"), str(int(val * 1440)))
        el.set(qn("w:type"), "dxa")
        mar.append(el)
    tbl_pr.append(mar)


def _prevent_row_split(row):
    tr_pr = row._tr.get_or_add_trPr()
    tr_pr.append(OxmlElement("w:cantSplit"))


def _fill_cell(cell, img_stream, w_in, h_in, caption, caption_pt):
    cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    p = cell.paragraphs[0]
    _tight(p)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.add_run().add_picture(img_stream, width=Inches(w_in), height=Inches(h_in))
    if caption:
        cap = cell.add_paragraph()
        _tight(cap)
        cap.paragraph_format.space_before = Pt(2)
        cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = cap.add_run(caption)
        r.italic = True
        r.font.size = Pt(caption_pt)


# ======================================================================
# Document builder
# ======================================================================

def build_docx(items, opts: Options) -> io.BytesIO:
    """
    items: list of (image_bytes, caption) in final order.
    Returns a BytesIO containing the .docx.
    """
    doc = Document()
    _setup_section(doc, opts)

    normal = doc.styles["Normal"]
    normal.font.name = opts.font
    normal.font.size = Pt(11)
    normal.element.rPr.rFonts.set(qn("w:eastAsia"), opts.font)

    page_w, _ = page_dims(opts)
    usable_w = page_w - 2 * opts.margin_in

    # ---- Title / intro block ----
    has_header = (opts.show_title and opts.title.strip()) or opts.intro.strip()
    if opts.show_title and opts.title.strip():
        h = doc.add_heading(opts.title.strip(), level=1)
        h.alignment = WD_ALIGN_PARAGRAPH.CENTER
        h.paragraph_format.space_before = Pt(0)
        h.paragraph_format.space_after = Pt(4)
    if opts.intro.strip():
        for para in opts.intro.strip().splitlines():
            p = doc.add_paragraph(para)
            p.paragraph_format.space_before = Pt(0)
            p.paragraph_format.space_after = Pt(4)

    if not items:
        doc.save(out := io.BytesIO())
        out.seek(0)
        return out

    rows, cols = effective_grid(opts)
    per_page = rows * cols
    pages = [items[i:i + per_page] for i in range(0, len(items), per_page)]
    all_caps = [c for _, c in items]

    # If the title/intro would leave less than ~55% of the page for photos,
    # give it its own page instead of squashing the first page of photos.
    header_h = estimate_header_height(opts, usable_w) if has_header else 0.0
    _, full_box_h, _, _ = cell_box(opts, all_caps)
    _, first_box_h, _, _ = cell_box(opts, all_caps, reserve_top=header_h)
    title_own_page = has_header and (opts.title_own_page or first_box_h < 0.55 * full_box_h)

    for page_idx, group in enumerate(pages):
        share_with_header = page_idx == 0 and has_header and not title_own_page
        if page_idx > 0 or (has_header and title_own_page):
            _spacer(doc, page_break=True)
        elif share_with_header:
            _spacer(doc)  # small gap after the intro

        reserve = header_h if share_with_header else 0.0
        box_w, box_h, col_w, row_h = cell_box(opts, all_caps, reserve_top=reserve)

        table = doc.add_table(rows=rows, cols=cols)
        table.alignment = WD_TABLE_ALIGNMENT.CENTER
        table.autofit = False
        _strip_table_borders(table)
        _set_cell_margins(table, opts.gutter_in / 2, CELL_PAD_TB_IN)
        for col in table.columns:
            col.width = Inches(col_w)
        for row in table.rows:
            _prevent_row_split(row)
            # Even row heights keep partial pages (e.g. 3 photos on a 4-grid)
            # laid out on the same grid as full pages.
            row.height = Inches(row_h - 0.02)
            row.height_rule = WD_ROW_HEIGHT_RULE.AT_LEAST
            for cell in row.cells:
                cell.width = Inches(col_w)

        for i, (data, caption) in enumerate(group):
            r, c = divmod(i, cols)
            stream, w, h = prepare_image(data, box_w, box_h, opts.fit, opts.dpi)
            _fill_cell(table.cell(r, c), stream, w, h, caption, opts.caption_pt)

        # Drop unused trailing rows on the last page so it doesn't reserve space.
        used_rows = math.ceil(len(group) / cols)
        for row in list(table.rows)[used_rows:]:
            row._tr.getparent().remove(row._tr)

    _spacer(doc)  # Word needs a paragraph after the last table

    out = io.BytesIO()
    doc.save(out)
    out.seek(0)
    return out


def safe_filename(name: str) -> str:
    name = re.sub(r"[^\w\s.-]", "", name).strip()
    return (name or "document")[:80]


# ======================================================================
# Streamlit UI
# ======================================================================

def main():
    import pandas as pd
    import streamlit as st

    st.set_page_config(page_title="Photo Doc Builder", page_icon="📄", layout="wide")
    st.title("📄 Photo Document Builder")
    st.caption("Upload photos, arrange and caption them, download a Word document.")

    @st.cache_data(show_spinner=False)
    def thumb(data: bytes) -> str:
        try:
            return make_thumbnail_uri(data)
        except Exception:
            return ""

    # ---------- Sidebar: page & layout ----------
    with st.sidebar:
        st.header("Layout")
        layout_choice = st.selectbox(
            "Photos per page",
            [str(n) for n in LAYOUTS] + ["Custom grid"],
            index=list(LAYOUTS).index(4),
        )
        if layout_choice == "Custom grid":
            c1, c2 = st.columns(2)
            rows = c1.number_input("Rows", 1, 8, 2)
            cols = c2.number_input("Columns", 1, 6, 2)
        else:
            rows, cols = LAYOUTS[int(layout_choice)]

        orientation = st.radio("Orientation", ["Portrait", "Landscape"], horizontal=True)
        fit_label = st.radio(
            "Photo fit",
            ["Show whole photo", "Crop to fill (uniform tiles)"],
            help="Crop to fill gives every photo the same size by trimming edges.",
        )

        st.header("Page")
        page_label = st.selectbox("Paper size", list(PAGE_SIZES))
        margin = st.slider("Margins (in)", 0.2, 1.0, 0.4, 0.05)
        gutter = st.slider("Space between photos (in)", 0.0, 0.4, 0.1, 0.02)
        page_numbers = st.checkbox("Page numbers in footer")

        st.header("Output")
        quality_label = st.selectbox("Image quality", list(QUALITY_PRESETS), index=1)
        caption_pt = st.slider("Caption font size", 7, 14, 9)
        font = st.selectbox("Font", ["Calibri", "Arial", "Times New Roman", "Georgia", "Segoe UI"])

    # ---------- Title & intro ----------
    st.subheader("Header")
    show_title = st.toggle("Include title", value=True)
    title = st.text_input("Document title", "My Report", disabled=not show_title)
    intro = st.text_area("Intro / summary (optional)", "", height=80)
    title_own_page = st.checkbox(
        "Put title/intro on its own cover page",
        value=False,
        disabled=not (show_title or intro.strip()),
        help="Otherwise it sits above the first page of photos (photos on that page shrink slightly).",
    )

    # ---------- Photos ----------
    st.subheader("Photos")
    types = ["png", "jpg", "jpeg", "webp", "bmp", "tif", "tiff"] + (["heic", "heif"] if HEIC_OK else [])
    uploaded = st.file_uploader("Upload photos", type=types, accept_multiple_files=True)

    items, opts = [], None
    if uploaded:
        c1, c2, c3 = st.columns(3)
        sort_by = c1.selectbox("Initial order", ["Upload order", "File name A→Z", "File name Z→A"])
        caption_mode = c2.selectbox("Captions", ["None", "File name", "Custom (type below)"])
        numbered = c3.checkbox("Number photos (1, 2, 3…)")

        files = list(uploaded)
        if sort_by == "File name A→Z":
            files.sort(key=lambda f: f.name.lower())
        elif sort_by == "File name Z→A":
            files.sort(key=lambda f: f.name.lower(), reverse=True)

        datas = [f.getvalue() for f in files]
        df = pd.DataFrame({
            "Order": range(1, len(files) + 1),
            "Include": True,
            "Preview": [thumb(d) for d in datas],
            "File": [f.name for f in files],
            "Caption": [f.name.rsplit(".", 1)[0] if caption_mode == "File name" else "" for f in files],
        })
        sig = "|".join(f"{f.name}:{f.size}" for f in files) + sort_by + caption_mode
        st.caption("Edit captions, untick photos to skip them, or change Order numbers to rearrange.")
        edited = st.data_editor(
            df,
            key=f"editor_{hash(sig)}",
            hide_index=True,
            use_container_width=True,
            disabled=["Preview", "File"],
            column_config={
                "Order": st.column_config.NumberColumn(min_value=1, step=1, width="small"),
                "Include": st.column_config.CheckboxColumn(width="small"),
                "Preview": st.column_config.ImageColumn(width="small"),
                "Caption": st.column_config.TextColumn(
                    disabled=caption_mode == "None", width="large"
                ),
            },
        )

        chosen = edited[edited["Include"]].sort_values("Order", kind="stable")
        for n, (idx, row) in enumerate(chosen.iterrows(), start=1):
            cap = "" if caption_mode == "None" else str(row["Caption"] or "").strip()
            if numbered:
                cap = f"{n}. {cap}" if cap else f"Photo {n}"
            items.append((datas[idx], cap))

    opts = Options(
        page_size=PAGE_SIZES[page_label],
        landscape=orientation == "Landscape",
        margin_in=margin,
        rows=int(rows),
        cols=int(cols),
        gutter_in=gutter,
        fit="fill" if fit_label.startswith("Crop") else "contain",
        show_title=show_title,
        title_own_page=title_own_page,
        page_numbers=page_numbers,
        dpi=QUALITY_PRESETS[quality_label],
        caption_pt=caption_pt,
        font=font,
        title=title if show_title else "",
        intro=intro,
    )

    if items:
        r, c = effective_grid(opts)
        bw, bh, _, _ = cell_box(opts, [cap for _, cap in items])
        n_pages = math.ceil(len(items) / (r * c))
        st.info(
            f"**{len(items)} photos → {n_pages} page{'s' if n_pages != 1 else ''}** "
            f"of {r}×{c}; each photo up to {bw:.1f} × {bh:.1f} in."
        )

    # ---------- Generate ----------
    if st.button("Generate document", type="primary"):
        if not items and not intro.strip() and not (show_title and title.strip()):
            st.warning("Add a title, some text or at least one photo first.")
        else:
            with st.spinner("Building document…"):
                try:
                    st.session_state["docx"] = build_docx(items, opts).getvalue()
                    st.session_state["docx_name"] = safe_filename(title if show_title else "photos") + ".docx"
                except Exception as e:  # e.g. a corrupt image
                    st.session_state.pop("docx", None)
                    st.error(f"Couldn't build the document: {e}")

    if "docx" in st.session_state:
        size_mb = len(st.session_state["docx"]) / 1e6
        st.success(f"Document ready ({size_mb:.1f} MB).")
        st.download_button(
            "⬇️ Download .docx",
            data=st.session_state["docx"],
            file_name=st.session_state["docx_name"],
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        )


if __name__ == "__main__":
    main()
