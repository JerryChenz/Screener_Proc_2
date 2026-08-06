import os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE


def build_report():
    # -------------------------------------------------------------------------
    # Presentation Setup (16:9 Widescreen)
    # -------------------------------------------------------------------------
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)

    blank_layout = prs.slide_layouts[6]  # Blank slide layout
    slide = prs.slides.add_slide(blank_layout)

    # -------------------------------------------------------------------------
    # Color Palette (Institutional / High-Tech Luxury)
    # Matching Theia Securities Aesthetic (Warm Gray / Cream / Accent Gold / Deep Slate)
    # -------------------------------------------------------------------------
    COLOR_BG = RGBColor(0xFA, 0xFA, 0xF8)  # Warm Cream / Off-white
    COLOR_TITLE = RGBColor(0x11, 0x1E, 0x2E)  # Deep Midnight Slate
    COLOR_SUBTITLE = RGBColor(0x5A, 0x65, 0x6B)  # Muted Cool Gray
    COLOR_ACCENT = RGBColor(0xB5, 0x8D, 0x3D)  # Premium Dull Gold
    COLOR_TEXT_MAIN = RGBColor(0x22, 0x2A, 0x30)  # Primary Body Dark Slate
    COLOR_TEXT_MUTED = RGBColor(0x60, 0x68, 0x70)  # Muted Text Gray

    # Layer Cards Background & Borders
    COLOR_CARD_BG = RGBColor(0xFF, 0xFF, 0xFF)  # Pure White
    COLOR_CARD_BORDER = RGBColor(0xE0, 0xE4, 0xE8)  # Soft Border Gray

    # Pillar Badge Colors
    COLOR_LLM_BADGE = RGBColor(0xE8, 0xF1, 0xF8)  # Light Blue Tint
    COLOR_LLM_TXT = RGBColor(0x1B, 0x4D, 0x7E)

    COLOR_INFRA_BADGE = RGBColor(0xFB, 0xF0, 0xE6)  # Light Orange/Gold Tint
    COLOR_INFRA_TXT = RGBColor(0x8C, 0x4A, 0x00)

    COLOR_APP_BADGE = RGBColor(0xE8, 0xF5, 0xE9)  # Light Green Tint
    COLOR_APP_TXT = RGBColor(0x1B, 0x5E, 0x20)

    # Key Takeaways Bottom Card
    COLOR_TAKEAWAY_BG = RGBColor(0x0F, 0x17, 0x2A)  # Dark Blue-Gray
    COLOR_TAKEAWAY_TXT = RGBColor(0xEE, 0xF2, 0xF6)

    # Set Background
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = COLOR_BG

    # -------------------------------------------------------------------------
    # Header Section
    # -------------------------------------------------------------------------
    # Category Tracker
    cat_box = slide.shapes.add_textbox(Inches(0.8), Inches(0.4), Inches(10), Inches(0.3))
    tf_cat = cat_box.text_frame
    tf_cat.word_wrap = True
    p_cat = tf_cat.paragraphs[0]
    p_cat.text = "PART 3 · INVESTMENT STRATEGY & CASE STUDIES"
    p_cat.font.name = "Georgia"
    p_cat.font.size = Pt(10)
    p_cat.font.bold = True
    p_cat.font.color.rgb = COLOR_ACCENT

    # Main Title
    title_box = slide.shapes.add_textbox(Inches(0.8), Inches(0.65), Inches(10), Inches(0.6))
    tf_title = title_box.text_frame
    tf_title.word_wrap = True
    p_title = tf_title.paragraphs[0]
    p_title.text = "Chapter 18C Case Studies: AI Value Chain Leaders"
    p_title.font.name = "Georgia"
    p_title.font.size = Pt(22)
    p_title.font.bold = True
    p_title.font.color.rgb = COLOR_TITLE

    # Top Subtitle / Executive Insight (Answering "Why it matters to investors")
    sub_box = slide.shapes.add_textbox(Inches(0.8), Inches(1.22), Inches(11.7), Inches(0.5))
    tf_sub = sub_box.text_frame
    tf_sub.word_wrap = True
    p_sub = tf_sub.paragraphs[0]
    p_sub.text = (
        "HKEX Chapter 18C has established a full-stack public entry point for frontier AI investments. "
        "From foundation models to hardware and commercial robotics, 18C listings deliver high institutional demand and immediate liquidity."
    )
    p_sub.font.name = "Arial"
    p_sub.font.size = Pt(11)
    p_sub.font.color.rgb = COLOR_SUBTITLE

    # Top Right Brand Logo / Text Placeholder
    logo_box = slide.shapes.add_textbox(Inches(11.3), Inches(0.4), Inches(1.2), Inches(0.5))
    tf_logo = logo_box.text_frame
    p_logo = tf_logo.paragraphs[0]
    p_logo.text = "THEIA"
    p_logo.alignment = PP_ALIGN.RIGHT
    p_logo.font.name = "Georgia"
    p_logo.font.size = Pt(16)
    p_logo.font.bold = True
    p_logo.font.color.rgb = COLOR_TITLE

    # -------------------------------------------------------------------------
    # Main Content Cards: 3 Columns for the 3 AI Value Chain Layers
    # -------------------------------------------------------------------------
    cards_data = [
        {
            "layer": "LAYER 1 · PLATFORMS & LLMs",
            "badge_bg": COLOR_LLM_BADGE,
            "badge_txt": COLOR_LLM_TXT,
            "title": "Foundation Models",
            "companies": [
                {
                    "name": "MiniMax",
                    "meta": "Listed Jan 2026 | Global First LLM Debut",
                    "bullets": [
                        "<b>37x Institutional Oversubscription:</b> Record-setting demand for global inaugural public LLM developer.",
                        "<b>Core Metric:</b> High API utilization & proprietary multimodal architecture."
                    ]
                },
                {
                    "name": "Zhipu AI",
                    "meta": "Listed Jan 2026 | Top Cornerstone Backing",
                    "bullets": [
                        "<b>Highest Cornerstone Ratio:</b> Backed heavily by sovereign wealth & tier-1 long-only funds.",
                        "<b>Ecosystem:</b> Enterprise generative AI rollout across Mainland tech stack."
                    ]
                }
            ]
        },
        {
            "layer": "LAYER 2 · INFRASTRUCTURE & CHIPS",
            "badge_bg": COLOR_INFRA_BADGE,
            "badge_txt": COLOR_INFRA_TXT,
            "title": "AI Hardware & Silicon",
            "companies": [
                {
                    "name": "Lightelligence (Shanghai Xizhi)",
                    "meta": "Listed Apr 2026 | US$323M Raised",
                    "bullets": [
                        "<b>World's 1st Public Optical Compute Firm:</b> Landmark deal in next-gen photonic AI hardware.",
                        "<b>Retail & Institutional Surge:</b> Top retail oversubscription YTD."
                    ]
                },
                {
                    "name": "Biren Tech & Iluvatar CoreX",
                    "meta": "Listed Jan 2026 | Domestic GPU Anchors",
                    "bullets": [
                        "<b>AI Chip Architecture:</b> Native high-performance data-center accelerators.",
                        "<b>Strategic Importance:</b> Driving domestic semiconductor self-sufficiency."
                    ]
                }
            ]
        },
        {
            "layer": "LAYER 3 · APPLIED AI & ROBOTICS",
            "badge_bg": COLOR_APP_BADGE,
            "badge_txt": COLOR_APP_TXT,
            "title": "Commercial Embodied AI",
            "companies": [
                {
                    "name": "OneRobotics",
                    "meta": "Public 18C Applicant | Industrial Embodied AI",
                    "bullets": [
                        "<b>Commercial Scale:</b> Industrial collaborative robots deployed across GBA smart factories.",
                        "<b>Revenue Trajectory:</b> Rapid pre-commercialization path under 18C."
                    ]
                },
                {
                    "name": "CiDi Inc.",
                    "meta": "Public 18C Applicant | L4 Autonomous Mobility",
                    "bullets": [
                        "<b>Autonomous Driving Commercialization:</b> Mining & heavy transport L4 vehicle tech.",
                        "<b>High Barriers:</b> Proprietary V2X software and deep fleet integration."
                    ]
                }
            ]
        }
    ]

    card_width = Inches(3.72)
    card_gap = Inches(0.27)
    start_x = Inches(0.8)
    start_y = Inches(1.8)
    card_height = Inches(4.3)

    for i, data in enumerate(cards_data):
        x_pos = start_x + i * (card_width + card_gap)

        # Draw Base Card Shape
        card = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE, x_pos, start_y, card_width, card_height
        )
        card.fill.solid()
        card.fill.fore_color.rgb = COLOR_CARD_BG
        card.line.color.rgb = COLOR_CARD_BORDER
        card.line.width = Pt(1)

        # Layer Badge (Header inside Card)
        badge = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            x_pos + Inches(0.2),
            start_y + Inches(0.2),
            card_width - Inches(0.4),
            Inches(0.35)
        )
        badge.fill.solid()
        badge.fill.fore_color.rgb = data["badge_bg"]
        badge.line.fill.background()

        tf_b = badge.text_frame
        p_b = tf_b.paragraphs[0]
        p_b.text = data["layer"]
        p_b.font.name = "Arial"
        p_b.font.size = Pt(9.5)
        p_b.font.bold = True
        p_b.font.color.rgb = data["badge_txt"]
        p_b.alignment = PP_ALIGN.CENTER

        # Sub-title for Pillar
        pillar_title_box = slide.shapes.add_textbox(
            x_pos + Inches(0.2), start_y + Inches(0.58), card_width - Inches(0.4), Inches(0.35)
        )
        tf_pt = pillar_title_box.text_frame
        p_pt = tf_pt.paragraphs[0]
        p_pt.text = data["title"]
        p_pt.font.name = "Georgia"
        p_pt.font.size = Pt(14)
        p_pt.font.bold = True
        p_pt.font.color.rgb = COLOR_TITLE
        p_pt.alignment = PP_ALIGN.CENTER

        # Company Blocks inside Card
        comp_y_start = start_y + Inches(0.95)
        for j, comp in enumerate(data["companies"]):
            comp_box_y = comp_y_start + j * Inches(1.6)

            # Company Container Box (Light Grey outline)
            c_box = slide.shapes.add_shape(
                MSO_SHAPE.ROUNDED_RECTANGLE,
                x_pos + Inches(0.15),
                comp_box_y,
                card_width - Inches(0.3),
                Inches(1.55)
            )
            c_box.fill.solid()
            c_box.fill.fore_color.rgb = RGBColor(0xF9, 0xFA, 0xFB)
            c_box.line.color.rgb = RGBColor(0xEA, 0xEE, 0xF2)

            # Company Text Box
            tb = slide.shapes.add_textbox(
                x_pos + Inches(0.25), comp_box_y + Inches(0.05), card_width - Inches(0.5), Inches(1.45)
            )
            tf = tb.text_frame
            tf.word_wrap = True
            tf.margin_top = Inches(0.05)
            tf.margin_bottom = Inches(0.05)
            tf.margin_left = Inches(0.05)
            tf.margin_right = Inches(0.05)

            # Company Name
            p_name = tf.paragraphs[0]
            p_name.text = comp["name"]
            p_name.font.name = "Georgia"
            p_name.font.size = Pt(12)
            p_name.font.bold = True
            p_name.font.color.rgb = COLOR_TITLE

            # Metadata (Listing Status)
            p_meta = tf.add_paragraph()
            p_meta.text = comp["meta"]
            p_meta.font.name = "Arial"
            p_meta.font.size = Pt(8.5)
            p_meta.font.bold = True
            p_meta.font.color.rgb = COLOR_ACCENT

            # Bullets
            for bullet_text in comp["bullets"]:
                p_b = tf.add_paragraph()
                p_b.font.name = "Arial"
                p_b.font.size = Pt(8.5)
                p_b.font.color.rgb = COLOR_TEXT_MAIN
                p_b.space_before = Pt(3)

                # Simple HTML bold parsing imitation for formatted text
                if "<b>" in bullet_text and "</b>" in bullet_text:
                    parts = bullet_text.split("<b>")[1].split("</b>")
                    bold_part = parts[0]
                    normal_part = parts[1]

                    run1 = p_b.add_run()
                    run1.text = "• " + bold_part
                    run1.font.bold = True
                    run1.font.color.rgb = COLOR_TITLE

                    run2 = p_b.add_run()
                    run2.text = normal_part
                    run2.font.bold = False
                else:
                    p_b.text = "• " + bullet_text

    # -------------------------------------------------------------------------
    # Bottom Strategic Takeaway Card (Deliver Value Message to LPs)
    # -------------------------------------------------------------------------
    takeaway_y = Inches(6.2)
    takeaway_card = slide.shapes.add_shape(
        MSO_SHAPE.ROUNDED_RECTANGLE,
        Inches(0.8),
        takeaway_y,
        Inches(11.733),
        Inches(0.85)
    )
    takeaway_card.fill.solid()
    takeaway_card.fill.fore_color.rgb = COLOR_TAKEAWAY_BG
    takeaway_card.line.fill.background()

    tf_tk = takeaway_card.text_frame
    tf_tk.word_wrap = True
    tf_tk.margin_left = Inches(0.3)
    tf_tk.margin_right = Inches(0.3)
    tf_tk.margin_top = Inches(0.12)

    p_tk_head = tf_tk.paragraphs[0]
    p_tk_head.text = "STRATEGIC IMPLICATION FOR THE HKD 700M MANDATE"
    p_tk_head.font.name = "Georgia"
    p_tk_head.font.size = Pt(10)
    p_tk_head.font.bold = True
    p_tk_head.font.color.rgb = COLOR_ACCENT

    p_tk_body = tf_tk.add_paragraph()
    p_tk_body.text = (
        "• High De-risking Window: Entering 18C candidates 6–12 months pre-IPO captures significant valuation upside prior to public repricing.\n"
        "• Superior Liquidity: Active institutional cornerstone demand ensures clear, accelerated post-listing exit paths for LP capital."
    )
    p_tk_body.font.name = "Arial"
    p_tk_body.font.size = Pt(9)
    p_tk_body.font.color.rgb = COLOR_TAKEAWAY_TXT
    p_tk_body.space_before = Pt(2)

    # -------------------------------------------------------------------------
    # Save Presentation
    # -------------------------------------------------------------------------
    output_filename = "Chapter_18C_AI_Case_Studies.pptx"
    prs.save(output_filename)
    print(f"Presentation successfully saved to {output_filename}")


if __name__ == '__main__':
    build_report()