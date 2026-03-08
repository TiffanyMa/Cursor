from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt


BASE_WIDTH_PX = 876
BASE_HEIGHT_PX = 426
SLIDE_WIDTH_IN = 13.14
SLIDE_HEIGHT_IN = 6.39
SCALE = SLIDE_WIDTH_IN / BASE_WIDTH_PX


def px(value: float):
    return Inches(value * SCALE)


def style_run(run, size, bold=False, color=(0, 0, 0), name="Calibri"):
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = RGBColor(*color)
    run.font.name = name


def add_line(slide, x, y, w, h, color):
    line = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, px(x), px(y), px(w), px(h))
    line.fill.solid()
    line.fill.fore_color.rgb = RGBColor(*color)
    line.line.fill.background()
    return line


def add_border_tag(slide, x, y, w, h, text):
    tag = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, px(x), px(y), px(w), px(h))
    tag.fill.background()
    tag.line.color.rgb = RGBColor(210, 210, 210)
    tag.line.width = Pt(1)
    tf = tag.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    run = p.add_run()
    run.text = text
    style_run(run, size=13, color=(40, 40, 40))
    return tag


def add_header(slide):
    blue = (54, 95, 255)
    dark = (0, 0, 0)
    gray = (136, 136, 136)

    marker = slide.shapes.add_textbox(px(39), px(24), px(320), px(22))
    marker_tf = marker.text_frame
    marker_tf.clear()
    marker_p = marker_tf.paragraphs[0]
    marker_run = marker_p.add_run()
    marker_run.text = "C O M P E T I T I V E   I N T E L I G E N C E"
    style_run(marker_run, size=12, color=blue)

    title = slide.shapes.add_textbox(px(39), px(52), px(520), px(52))
    title_tf = title.text_frame
    title_tf.clear()
    title_p = title_tf.paragraphs[0]
    title_run = title_p.add_run()
    title_run.text = "Competitive Conclave"
    style_run(title_run, size=38, bold=True, color=dark)

    subtitle = slide.shapes.add_textbox(px(39), px(102), px(560), px(30))
    subtitle_tf = subtitle.text_frame
    subtitle_tf.clear()
    subtitle_p = subtitle_tf.paragraphs[0]
    subtitle_run = subtitle_p.add_run()
    subtitle_run.text = "Bringing intelligence from the field together"
    style_run(subtitle_run, size=18, color=gray)


def add_column(slide, x, color, idx, heading, bullets):
    text_color = (34, 34, 34)
    add_line(slide, x, 114, 4, 258, color)

    marker = slide.shapes.add_textbox(px(x + 10), px(116), px(40), px(20))
    marker_tf = marker.text_frame
    marker_tf.clear()
    marker_p = marker_tf.paragraphs[0]
    marker_run = marker_p.add_run()
    marker_run.text = f"\u00d8 {idx}"
    style_run(marker_run, size=11, color=color)

    heading_tb = slide.shapes.add_textbox(px(x + 10), px(148), px(230), px(42))
    heading_tf = heading_tb.text_frame
    heading_tf.clear()
    heading_p = heading_tf.paragraphs[0]
    heading_run = heading_p.add_run()
    heading_run.text = heading
    style_run(heading_run, size=24, bold=True, color=(0, 0, 0))

    add_line(slide, x + 10, 208, 230, 1.5, color)

    body = slide.shapes.add_textbox(px(x + 10), px(220), px(230), px(152))
    body_tf = body.text_frame
    body_tf.clear()
    body_tf.word_wrap = True

    for i, bullet in enumerate(bullets):
        p = body_tf.paragraphs[0] if i == 0 else body_tf.add_paragraph()
        p.text = bullet
        p.bullet = True
        p.level = 0
        p.space_after = Pt(8)
        p.line_spacing = 1.1
        for run in p.runs:
            style_run(run, size=16, color=text_color)


def add_teams_row(slide):
    add_line(slide, 39, 392, 798, 1, (215, 215, 215))

    teams = slide.shapes.add_textbox(px(39), px(408), px(70), px(20))
    tf = teams.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    run = p.add_run()
    run.text = "T E A M S"
    style_run(run, size=11, color=(140, 140, 140))

    y = 404
    x = 126
    specs = [
        (130, "Product Marketing"),
        (130, "Sales & Presales"),
        (130, "Delivery"),
        (130, "Value & BT"),
        (140, "Competitive Int"),
    ]
    for width, text in specs:
        add_border_tag(slide, x, y, width, 24, text)
        x += width + 10


def build():
    prs = Presentation()
    prs.slide_width = Inches(SLIDE_WIDTH_IN)
    prs.slide_height = Inches(SLIDE_HEIGHT_IN)
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    add_header(slide)

    add_column(
        slide,
        x=39,
        color=(54, 95, 255),
        idx=1,
        heading="OUR MISSION",
        bullets=[
            "Increase competitive visibility across the org",
            "Reduce duplication of effort across teams",
            "Translate collective intelligence into a clear advantage for Sales",
        ],
    )

    add_column(
        slide,
        x=323,
        color=(0, 159, 108),
        idx=2,
        heading="HOW IT WORKS",
        bullets=[
            "~7 minutes per team to share field insights",
            "Deeper topics \u2192 dedicated future sessions",
            "Greg Wilmot (CI) consolidates insights in Klue",
        ],
    )

    add_column(
        slide,
        x=609,
        color=(255, 138, 0),
        idx=3,
        heading="WHAT TO EXPECT",
        bullets=[
            "Collaborative \u2014 come ready with things to discuss",
            "Mix of structured & free-form sessions",
            "Tiffany or Om will reach out ~1 week in advance",
        ],
    )

    add_teams_row(slide)
    prs.save("competitive_conclave_slide.pptx")


if __name__ == "__main__":
    build()
