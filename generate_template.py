from pathlib import Path
import re
import sys
from datetime import datetime


PROJECT_DIR = Path(__file__).resolve().parent

# Optional local dependency folders. Normal use is still:
#     python -m pip install -r requirements.txt
for deps_dir in (PROJECT_DIR / ".pptx_deps", PROJECT_DIR.parent / ".pptx_deps"):
    if deps_dir.exists():
        sys.path.insert(0, str(deps_dir))

try:
    from pptx import Presentation
    from pptx.enum.shapes import MSO_SHAPE
    from pptx.enum.text import MSO_AUTO_SIZE, MSO_ANCHOR, PP_ALIGN
    from pptx.util import Inches, Pt
    from pptx.dml.color import RGBColor
    from PIL import Image, ImageDraw, ImageFont
except ImportError as exc:
    raise SystemExit(
        "Missing dependency. Run this inside the template folder first:\n"
        "    python -m pip install -r requirements.txt"
    ) from exc


# ---------------------------------------------------------------------------
# Generic example text
# ---------------------------------------------------------------------------

DECK_TITLE = "Presentation Title"
DECK_SHORT_TITLE = "Short Title"
SUBTITLE = "Short descriptive subtitle for the talk"
UNIVERSITY_NAME = "Friedrich-Alexander-Universität Erlangen-Nürnberg"
PRESENTER = "Presenter Name"
INSTITUTE_LINES = [
    "Department or Team",
    "Research Group or Unit",
    "Institution Name",
]
PRESENTATION_DATE = "Presentation Date"

CONTENTS_MARKDOWN = PROJECT_DIR / "content.md"

GENERAL_SLIDE_TITLE = "General Slide Title"
GENERAL_SLIDE_SUBTITLE = "Optional frame subtitle"
GENERAL_BODY_TITLE = "Main message"
GENERAL_BULLETS = [
    "Use this area for the central claim or idea.",
    "Keep each slide focused on one job.",
    "Replace these bullets with your own content.",
]

THANK_YOU_TITLE = "Thank you"
THANK_YOU_SUBTITLE = "Questions and discussion"
THANK_YOU_NOTE = "Contact or project link placeholder"


# ---------------------------------------------------------------------------
# File paths
# ---------------------------------------------------------------------------

ASSET_DIR = PROJECT_DIR / "assets"
OUTPUT_DIR = PROJECT_DIR / "output"

TITLE_IMAGE = ASSET_DIR / "FAUTitle.jpg"
RIGHT_WORDMARK_WHITE = ASSET_DIR / "FAUWortmarkeWhite.png"
RIGHT_WORDMARK_BLUE = ASSET_DIR / "FAUWortmarkeBlue.png"

OUTPUT_PPTX = OUTPUT_DIR / "fau_template_deck.pptx"
PREVIEW_DIR = OUTPUT_DIR / "previews"


# ---------------------------------------------------------------------------
# FAU Beamer geometry and colors
# ---------------------------------------------------------------------------

SLIDE_WIDTH_IN = 16.0
SLIDE_HEIGHT_IN = 9.0
PDF_WIDTH = 960.093994140625
PDF_HEIGHT = 540.0
SX = SLIDE_WIDTH_IN / PDF_WIDTH
SY = SLIDE_HEIGHT_IN / PDF_HEIGHT

FAU_BLUE = "002F6C"
FAU_DARK_BLUE = "041E42"
FAU_SEPARATOR = "607DA3"
WHITE = "FFFFFF"
BLACK = "000000"
BODY_BLUE = "123165"
LIGHT_BLUE = "EAF0F7"
GRAY = "4E5661"

FONT = "Arial"  # PowerPoint-safe Helvetica substitute
FONT_BOLD = "Arial"
UNIVERSITY_NAME_SIZE = 29.0
NORMAL_HEADER_SHIFT = 14.17
NORMAL_TITLE_EXTRA_SHIFT = 7.0
FAU_LOGO_X = 771.02
FAU_LOGO_Y = 14.17
FAU_LOGO_W = 156.48
FAU_LOGO_H = 59.74


def px(value):
    return Inches(value * SX)


def py(value):
    return Inches(value * SY)


def rgb(hex_color):
    value = hex_color.strip("#")
    return RGBColor(int(value[0:2], 16), int(value[2:4], 16), int(value[4:6], 16))


def rgb_tuple(hex_color):
    value = hex_color.strip("#")
    return tuple(int(value[i : i + 2], 16) for i in (0, 2, 4))


def require_assets():
    required = [
        TITLE_IMAGE,
        RIGHT_WORDMARK_WHITE,
        RIGHT_WORDMARK_BLUE,
        CONTENTS_MARKDOWN,
    ]
    missing = [path for path in required if not path.exists()]
    if missing:
        message = "\n".join(f"  - {path}" for path in missing)
        raise FileNotFoundError(f"Missing template file(s):\n{message}")


def set_solid_background(slide, color):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = rgb(color)


def add_rectangle(slide, x, y, w, h, color):
    shape = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, px(x), py(y), px(w), py(h))
    shape.fill.solid()
    shape.fill.fore_color.rgb = rgb(color)
    shape.line.fill.background()
    return shape


def add_text(
    slide,
    text,
    x,
    y,
    w,
    h,
    size,
    color=BLACK,
    bold=False,
    align=PP_ALIGN.LEFT,
    wrap=False,
):
    box = slide.shapes.add_textbox(px(x), py(y), px(w), py(h))
    frame = box.text_frame
    frame.clear()
    frame.margin_left = 0
    frame.margin_right = 0
    frame.margin_top = 0
    frame.margin_bottom = 0
    frame.word_wrap = wrap
    frame.auto_size = MSO_AUTO_SIZE.NONE
    frame.vertical_anchor = MSO_ANCHOR.TOP

    paragraph = frame.paragraphs[0]
    paragraph.text = text
    paragraph.alignment = align
    paragraph.space_after = Pt(0)
    paragraph.font.name = FONT_BOLD if bold else FONT
    paragraph.font.size = Pt(size)
    paragraph.font.bold = bold
    paragraph.font.color.rgb = rgb(color)
    return box


def add_multiline_text(slide, lines, x, y, w, line_height, size, color=BLACK, bold=False):
    for index, line in enumerate(lines):
        add_text(
            slide,
            line,
            x,
            y + index * line_height,
            w,
            line_height,
            size,
            color=color,
            bold=bold,
        )


def add_header_logos(slide, white=True):
    if white:
        slide.shapes.add_picture(
            str(RIGHT_WORDMARK_WHITE),
            px(FAU_LOGO_X),
            py(FAU_LOGO_Y),
            width=px(FAU_LOGO_W),
            height=py(FAU_LOGO_H),
        )
    else:
        slide.shapes.add_picture(
            str(RIGHT_WORDMARK_BLUE),
            px(FAU_LOGO_X),
            py(FAU_LOGO_Y),
            width=px(FAU_LOGO_W),
            height=py(FAU_LOGO_H),
        )


def add_cover_header(slide):
    set_solid_background(slide, FAU_BLUE)
    slide.shapes.add_picture(
        str(TITLE_IMAGE),
        px(0),
        py(0),
        width=px(960.09),
        height=py(540.0),
    )
    add_text(
        slide,
        UNIVERSITY_NAME,
        40.82,
        21.0,
        720,
        42,
        UNIVERSITY_NAME_SIZE,
        color=WHITE,
        bold=True,
    )
    slide.shapes.add_picture(
        str(RIGHT_WORDMARK_WHITE),
        px(FAU_LOGO_X),
        py(FAU_LOGO_Y),
        width=px(FAU_LOGO_W),
        height=py(FAU_LOGO_H),
    )
    add_rectangle(slide, 40.82, 93.54, 919.28, 5.67, FAU_SEPARATOR)


def add_section_header(slide):
    set_solid_background(slide, FAU_BLUE)
    add_text(
        slide,
        UNIVERSITY_NAME,
        40.82,
        21.0,
        720,
        42,
        UNIVERSITY_NAME_SIZE,
        color=WHITE,
        bold=True,
    )
    add_header_logos(slide, white=True)
    add_rectangle(slide, 40.82, 93.54, 919.28, 5.67, FAU_SEPARATOR)


def add_normal_header(slide, title, subtitle=None):
    set_solid_background(slide, WHITE)
    slide.shapes.add_picture(
        str(RIGHT_WORDMARK_BLUE),
        px(FAU_LOGO_X),
        py(FAU_LOGO_Y),
        width=px(FAU_LOGO_W),
        height=py(FAU_LOGO_H),
    )
    add_text(
        slide,
        title,
        40.82,
        27.23 - NORMAL_HEADER_SHIFT - NORMAL_TITLE_EXTRA_SHIFT,
        760,
        32,
        28.4,
        color=FAU_BLUE,
        bold=True,
    )
    if subtitle:
        add_text(
            slide,
            subtitle,
            40.82,
            69.58 - NORMAL_HEADER_SHIFT - NORMAL_TITLE_EXTRA_SHIFT,
            760,
            27,
            23.6,
            color=FAU_BLUE,
        )
    add_rectangle(
        slide,
        40.82,
        93.54 - NORMAL_HEADER_SHIFT,
        919.28,
        5.67,
        FAU_SEPARATOR,
    )


def add_footer(slide, page_number, total_pages):
    add_rectangle(slide, 40.82, 514.49, 919.28, 1.42, FAU_SEPARATOR)
    add_text(slide, "Institution", 40.82, 523.0, 80, 12, 9.5, color=BLACK)
    add_text(slide, PRESENTER, 106.0, 523.0, 160, 12, 9.5, color=BLACK)
    add_text(slide, DECK_SHORT_TITLE, 235.0, 523.0, 260, 12, 9.5, color=FAU_BLUE)
    add_text(slide, PRESENTATION_DATE, 770.0, 523.0, 115, 12, 9.5, color=BLACK)
    add_text(
        slide,
        f"{page_number}/{total_pages}",
        902.0,
        523.0,
        40,
        12,
        9.5,
        color=BLACK,
        align=PP_ALIGN.RIGHT,
    )


def parse_markdown_contents(path):
    title = "Contents"
    items = []

    for raw_line in path.read_text(encoding="utf-8").splitlines():
        line = raw_line.strip()
        if not line:
            continue
        if line.startswith("#"):
            title = line.lstrip("#").strip() or title
            continue

        match = re.match(r"^(?:[-*]|\d+[.)])\s+(.*)$", line)
        if match:
            items.append(match.group(1).strip())

    return title, items


def add_title_slide(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_cover_header(slide)

    add_text(slide, DECK_TITLE, 40.82, 161.47, 875, 38, 34.0, color=WHITE, bold=True)
    add_text(slide, SUBTITLE, 40.82, 214.26, 875, 33, 23.5, color=WHITE)
    add_text(slide, PRESENTER, 45.38, 279.13, 500, 22, 16.4, color=WHITE, bold=True)
    add_multiline_text(slide, INSTITUTE_LINES, 40.82, 319.71, 800, 37.9, 16.4, color=WHITE)
    add_text(slide, PRESENTATION_DATE, 40.82, 460.59, 350, 22, 16.4, color=WHITE)
    return slide


def add_contents_slide(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_section_header(slide)

    title, items = parse_markdown_contents(CONTENTS_MARKDOWN)
    add_text(slide, title, 40.82, 152.0, 800, 55, 38, color=WHITE, bold=True)

    y = 222
    for index, item in enumerate(items, start=1):
        add_text(slide, f"{index}.", 40.82, y, 70, 42, 30, color=WHITE, bold=True)
        add_text(slide, item, 105.0, y, 760, 42, 30, color=WHITE, bold=True)
        y += 64
    return slide


def add_general_slide(prs, page_number, total_pages):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_normal_header(slide, GENERAL_SLIDE_TITLE, GENERAL_SLIDE_SUBTITLE)

    add_text(
        slide,
        GENERAL_BODY_TITLE,
        40.82,
        128 - NORMAL_HEADER_SHIFT,
        820,
        30,
        20,
        color=BLACK,
        bold=True,
    )
    y = 176 - NORMAL_HEADER_SHIFT
    for bullet in GENERAL_BULLETS:
        add_text(slide, "\u2022", 58, y + 1, 30, 24, 18, color=FAU_BLUE, bold=True)
        add_text(slide, bullet, 86, y, 760, 28, 16.4, color=BLACK, wrap=True)
        y += 45

    # A simple editable callout block for figures, equations, or diagrams.
    add_rectangle(slide, 40.82, 335 - NORMAL_HEADER_SHIFT, 815, 92, LIGHT_BLUE)
    add_text(
        slide,
        "Editable content area",
        62,
        354 - NORMAL_HEADER_SHIFT,
        760,
        25,
        16.4,
        color=FAU_BLUE,
        bold=True,
    )
    add_text(
        slide,
        "Replace this block with a figure, equation, table, or short takeaway.",
        62,
        388 - NORMAL_HEADER_SHIFT,
        760,
        24,
        14,
        color=GRAY,
    )

    add_footer(slide, page_number, total_pages)
    return slide


def add_thank_you_slide(prs):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    add_cover_header(slide)
    add_text(slide, THANK_YOU_TITLE, 40.82, 178, 800, 64, 44, color=WHITE, bold=True)
    add_text(slide, THANK_YOU_SUBTITLE, 40.82, 256, 800, 42, 26, color=WHITE)
    add_text(slide, THANK_YOU_NOTE, 40.82, 350, 800, 28, 16.4, color=WHITE)
    return slide


def build_deck():
    require_assets()
    OUTPUT_DIR.mkdir(exist_ok=True)

    prs = Presentation()
    prs.slide_width = Inches(SLIDE_WIDTH_IN)
    prs.slide_height = Inches(SLIDE_HEIGHT_IN)

    total_pages = 4
    add_title_slide(prs)
    add_contents_slide(prs)
    add_general_slide(prs, page_number=3, total_pages=total_pages)
    add_thank_you_slide(prs)

    output_pptx = save_presentation(prs)
    make_previews()

    print(f"Saved PowerPoint: {output_pptx}")
    print(f"Saved previews:   {PREVIEW_DIR}")


def save_presentation(prs):
    try:
        prs.save(OUTPUT_PPTX)
        return OUTPUT_PPTX
    except PermissionError:
        timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        fallback = OUTPUT_DIR / f"fau_template_deck_{timestamp}.pptx"
        prs.save(fallback)
        return fallback


# ---------------------------------------------------------------------------
# Preview images for quick checking without opening PowerPoint
# ---------------------------------------------------------------------------

def font(size, bold=False):
    candidates = [
        "C:/Windows/Fonts/arialbd.ttf" if bold else "C:/Windows/Fonts/arial.ttf",
        "C:/Windows/Fonts/segoeuib.ttf" if bold else "C:/Windows/Fonts/segoeui.ttf",
    ]
    for candidate in candidates:
        try:
            return ImageFont.truetype(candidate, size=size)
        except OSError:
            continue
    return ImageFont.load_default()


def draw_text(draw, text, x, y, size, color=BLACK, bold=False):
    draw.text((round(x), round(y)), text, font=font(size, bold), fill=rgb_tuple(color))


def paste_resized(canvas, image_path, box):
    x, y, w, h = box
    image = Image.open(image_path).convert("RGBA").resize((round(w), round(h)), Image.Resampling.LANCZOS)
    canvas.paste(image, (round(x), round(y)), image)


def preview_cover_header(canvas):
    draw = ImageDraw.Draw(canvas)
    bg = Image.open(TITLE_IMAGE).convert("RGB").resize((1920, 1080), Image.Resampling.BICUBIC)
    canvas.paste(bg, (0, 0))
    draw_text(draw, UNIVERSITY_NAME, 82, 42, 58, WHITE, bold=True)
    draw.rectangle((82, 187, 1920, 198), fill=rgb_tuple(FAU_SEPARATOR))
    paste_resized(canvas, RIGHT_WORDMARK_WHITE, (1542, 28, 313, 119))


def preview_section_header(canvas):
    draw = ImageDraw.Draw(canvas)
    draw.rectangle((0, 0, 1920, 1080), fill=rgb_tuple(FAU_BLUE))
    draw_text(draw, UNIVERSITY_NAME, 82, 42, 58, WHITE, bold=True)
    draw.rectangle((82, 187, 1920, 198), fill=rgb_tuple(FAU_SEPARATOR))
    paste_resized(canvas, RIGHT_WORDMARK_WHITE, (1542, 28, 313, 119))


def preview_normal_header(canvas, title, subtitle):
    draw = ImageDraw.Draw(canvas)
    draw.rectangle((0, 0, 1920, 1080), fill=rgb_tuple(WHITE))
    shift = round(NORMAL_HEADER_SHIFT * 2)
    extra_shift = round(NORMAL_TITLE_EXTRA_SHIFT * 2)
    paste_resized(canvas, RIGHT_WORDMARK_BLUE, (1542, 28, 313, 119))
    draw_text(draw, title, 82, 54 - shift - extra_shift, 57, color=FAU_BLUE, bold=True)
    draw_text(draw, subtitle, 82, 139 - shift - extra_shift, 47, color=FAU_BLUE)
    draw.rectangle((82, 187 - shift, 1920, 198 - shift), fill=rgb_tuple(FAU_SEPARATOR))


def make_previews():
    PREVIEW_DIR.mkdir(parents=True, exist_ok=True)

    title = Image.new("RGB", (1920, 1080), rgb_tuple(FAU_BLUE))
    preview_cover_header(title)
    draw = ImageDraw.Draw(title)
    draw_text(draw, DECK_TITLE, 82, 323, 68, WHITE, bold=True)
    draw_text(draw, SUBTITLE, 82, 429, 47, WHITE)
    draw_text(draw, PRESENTER, 91, 558, 33, WHITE, bold=True)
    for i, line in enumerate(INSTITUTE_LINES):
        draw_text(draw, line, 82, 639 + i * 76, 33, WHITE)
    draw_text(draw, PRESENTATION_DATE, 82, 921, 33, WHITE)
    title.save(PREVIEW_DIR / "slide_01_title.png")

    contents = Image.new("RGB", (1920, 1080), rgb_tuple(FAU_BLUE))
    preview_section_header(contents)
    draw = ImageDraw.Draw(contents)
    heading, items = parse_markdown_contents(CONTENTS_MARKDOWN)
    draw_text(draw, heading, 82, 304, 76, WHITE, bold=True)
    y = 444
    for i, item in enumerate(items, start=1):
        draw_text(draw, f"{i}.", 82, y, 60, WHITE, bold=True)
        draw_text(draw, item, 210, y, 60, WHITE, bold=True)
        y += 128
    contents.save(PREVIEW_DIR / "slide_02_contents.png")

    general = Image.new("RGB", (1920, 1080), rgb_tuple(WHITE))
    preview_normal_header(general, GENERAL_SLIDE_TITLE, GENERAL_SLIDE_SUBTITLE)
    draw = ImageDraw.Draw(general)
    shift = round(NORMAL_HEADER_SHIFT * 2)
    draw_text(draw, GENERAL_BODY_TITLE, 82, 256 - shift, 40, BLACK, bold=True)
    y = 352 - shift
    for bullet in GENERAL_BULLETS:
        draw_text(draw, "\u2022", 116, y + 2, 36, FAU_BLUE, bold=True)
        draw_text(draw, bullet, 172, y, 33, BLACK)
        y += 90
    draw.rectangle((82, 670 - shift, 1712, 854 - shift), fill=rgb_tuple(LIGHT_BLUE))
    draw_text(draw, "Editable content area", 124, 708 - shift, 33, FAU_BLUE, bold=True)
    draw_text(
        draw,
        "Replace this block with a figure, equation, table, or short takeaway.",
        124,
        776 - shift,
        28,
        GRAY,
    )
    draw.rectangle((82, 1029, 1920, 1032), fill=rgb_tuple(FAU_SEPARATOR))
    draw_text(draw, "Institution", 82, 1046, 19, BLACK)
    draw_text(draw, PRESENTER, 212, 1046, 19, BLACK)
    draw_text(draw, DECK_SHORT_TITLE, 470, 1046, 19, FAU_BLUE)
    draw_text(draw, PRESENTATION_DATE, 1540, 1046, 19, BLACK)
    draw_text(draw, "3/4", 1804, 1046, 19, BLACK)
    general.save(PREVIEW_DIR / "slide_03_general.png")

    thanks = Image.new("RGB", (1920, 1080), rgb_tuple(FAU_BLUE))
    preview_cover_header(thanks)
    draw = ImageDraw.Draw(thanks)
    draw_text(draw, THANK_YOU_TITLE, 82, 356, 88, WHITE, bold=True)
    draw_text(draw, THANK_YOU_SUBTITLE, 82, 512, 52, WHITE)
    draw_text(draw, THANK_YOU_NOTE, 82, 700, 33, WHITE)
    thanks.save(PREVIEW_DIR / "slide_04_thank_you.png")


if __name__ == "__main__":
    build_deck()
