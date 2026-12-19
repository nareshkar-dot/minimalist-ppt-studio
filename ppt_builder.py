import os
from PIL import Image
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from template_config import hex_to_rgb
from visuals import fetch_wikimedia_image, generate_chart_image, generate_concept_curve_image


def set_slide_bg(slide, hex_color: str):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = hex_to_rgb(hex_color)


def add_speaker_notes(slide, notes_text: str):
    if notes_text:
        slide.notes_slide.notes_text_frame.text = notes_text


def add_fitted_picture(slide, img_path: str, left: float, top: float, max_w: float, max_h: float):
    with Image.open(img_path) as im:
        img_w, img_h = im.size

    box_ratio = max_w / max_h
    img_ratio = img_w / img_h

    if img_ratio > box_ratio:
        final_w = max_w
        final_h = max_w / img_ratio
    else:
        final_h = max_h
        final_w = max_h * img_ratio

    x = left + (max_w - final_w) / 2
    y = top + (max_h - final_h) / 2
    slide.shapes.add_picture(img_path, Inches(x), Inches(y), Inches(final_w), Inches(final_h))


def add_slide_title(slide, text: str, theme: dict):
    box = slide.shapes.add_textbox(Inches(0.65), Inches(0.38), Inches(12.0), Inches(0.75))
    tf = box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.name = theme["font"]
    p.font.size = Pt(30)
    p.font.bold = True
    p.font.color.rgb = hex_to_rgb(theme["title"])

    line = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(0.65), Inches(1.16), Inches(12.0), Inches(0.025)
    )
    line.fill.solid()
    line.fill.fore_color.rgb = hex_to_rgb(theme["border"])
    line.line.fill.background()

    accent_bar = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(0.65), Inches(1.15), Inches(1.4), Inches(0.05)
    )
    accent_bar.fill.solid()
    accent_bar.fill.fore_color.rgb = hex_to_rgb(theme["accent"])
    accent_bar.line.fill.background()


def add_footer(slide, num: int, theme: dict, presenter: dict | None):
    if presenter and presenter.get("reg_no"):
        left_box = slide.shapes.add_textbox(Inches(0.65), Inches(6.95), Inches(4.5), Inches(0.35))
        pl = left_box.text_frame.paragraphs[0]
        pl.text = f"{presenter.get('name', '')}  |  {presenter.get('reg_no', '')}".strip(" |")
        pl.font.name = theme["font"]
        pl.font.size = Pt(11)
        pl.font.color.rgb = hex_to_rgb(theme["muted"])

    num_box = slide.shapes.add_textbox(Inches(12.0), Inches(6.95), Inches(0.65), Inches(0.35))
    p = num_box.text_frame.paragraphs[0]
    p.text = str(num)
    p.alignment = PP_ALIGN.RIGHT
    p.font.name = theme["font"]
    p.font.size = Pt(12)
    p.font.color.rgb = hex_to_rgb(theme["muted"])


def add_bullets(slide, bullets, theme: dict, left=0.65, top=1.5, width=12.0, height=5.1, font_size=19):
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = box.text_frame
    tf.word_wrap = True

    title_rgb = hex_to_rgb(theme["title"])
    text_rgb = hex_to_rgb(theme["text"])

    for i, text in enumerate(bullets):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = Pt(13)

        if ":" in text and text.index(":") < 42:
            term, rest = text.split(":", 1)
            r1 = p.add_run()
            r1.text = f"•  {term}:"
            r1.font.name = theme["font"]
            r1.font.size = Pt(font_size)
            r1.font.bold = True
            r1.font.color.rgb = title_rgb

            r2 = p.add_run()
            r2.text = rest
            r2.font.name = theme["font"]
            r2.font.size = Pt(font_size)
            r2.font.color.rgb = text_rgb
        else:
            r = p.add_run()
            r.text = f"•  {text}"
            r.font.name = theme["font"]
            r.font.size = Pt(font_size)
            r.font.color.rgb = text_rgb


def build_ppt(slide_data: dict, theme: dict, tracker, presenter: dict | None = None, sources: list | None = None) -> str:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank_layout = prs.slide_layouts[6]

    slides = slide_data.get("slides", [])
    for idx, s in enumerate(slides, start=1):
        slide = prs.slides.add_slide(blank_layout)
        set_slide_bg(slide, theme["bg"])
        add_speaker_notes(slide, s.get("notes", ""))
        stype = s.get("type", "bullets")

        if stype == "title":
            bar = slide.shapes.add_shape(
                MSO_SHAPE.RECTANGLE, Inches(0.85), Inches(1.85), Inches(1.4), Inches(0.09)
            )
            bar.fill.solid()
            bar.fill.fore_color.rgb = hex_to_rgb(theme["accent"])
            bar.line.fill.background()

            t_box = slide.shapes.add_textbox(Inches(0.85), Inches(2.1), Inches(11.6), Inches(1.6))
            tf = t_box.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            p.text = s.get("title", "")
            p.font.name = theme["font"]
            p.font.size = Pt(42)
            p.font.bold = True
            p.font.color.rgb = hex_to_rgb(theme["title"])

            sub_box = slide.shapes.add_textbox(Inches(0.85), Inches(3.8), Inches(11.6), Inches(0.9))
            tf2 = sub_box.text_frame
            tf2.word_wrap = True
            p2 = tf2.paragraphs[0]
            p2.text = s.get("subtitle", "")
            p2.font.name = theme["font"]
            p2.font.size = Pt(21)
            p2.font.color.rgb = hex_to_rgb(theme["muted"])

            # College seminar presenter block at bottom-left
            if presenter:
                meta_lines = [
                    f"Presented by: {presenter.get('name', '')} ({presenter.get('reg_no', '')})",
                    f"{presenter.get('department', '')}  |  {presenter.get('college', '')}",
                ]
                m_box = slide.shapes.add_textbox(Inches(0.85), Inches(5.75), Inches(11.6), Inches(1.1))
                mtf = m_box.text_frame
                mtf.word_wrap = True
                for i, line in enumerate(meta_lines):
                    mp = mtf.paragraphs[0] if i == 0 else mtf.add_paragraph()
                    mp.text = line
                    mp.font.name = theme["font"]
                    mp.font.size = Pt(15 if i == 0 else 13)
                    mp.font.bold = (i == 0)
                    mp.font.color.rgb = hex_to_rgb(theme["title"] if i == 0 else theme["muted"])
                    mp.space_after = Pt(4)

        elif stype == "toc":
            add_slide_title(slide, s.get("title", "Agenda"), theme)
            items = s.get("items", [])
            start_y = 1.65
            row_h = min(0.88, 5.0 / max(len(items), 1))

            for i, item in enumerate(items, start=1):
                y = start_y + (i - 1) * row_h
                num_box = slide.shapes.add_textbox(Inches(0.75), Inches(y), Inches(0.85), Inches(0.55))
                pn = num_box.text_frame.paragraphs[0]
                pn.text = f"{i:02d}"
                pn.font.name = theme["font"]
                pn.font.size = Pt(24)
                pn.font.bold = True
                pn.font.color.rgb = hex_to_rgb(theme["accent"])

                txt_box = slide.shapes.add_textbox(Inches(1.65), Inches(y + 0.04), Inches(10.8), Inches(0.55))
                pt = txt_box.text_frame.paragraphs[0]
                pt.text = str(item)
                pt.font.name = theme["font"]
                pt.font.size = Pt(21)
                pt.font.color.rgb = hex_to_rgb(theme["text"])

                if i < len(items):
                    div = slide.shapes.add_shape(
                        MSO_SHAPE.RECTANGLE, Inches(0.75), Inches(y + row_h - 0.12), Inches(11.8), Inches(0.015)
                    )
                    div.fill.solid()
                    div.fill.fore_color.rgb = hex_to_rgb(theme["border"])
                    div.line.fill.background()

            add_footer(slide, idx, theme, presenter)

        elif stype == "intuition":
            add_slide_title(slide, s.get("title", "Why This Matters"), theme)

            # Plain-English explanation
            exp_box = slide.shapes.add_textbox(Inches(0.65), Inches(1.55), Inches(12.0), Inches(1.7))
            etf = exp_box.text_frame
            etf.word_wrap = True
            ep = etf.paragraphs[0]
            ep.text = s.get("explanation", "")
            ep.font.name = theme["font"]
            ep.font.size = Pt(22)
            ep.font.color.rgb = hex_to_rgb(theme["text"])

            # Highlighted Everyday Analogy Card
            card = slide.shapes.add_shape(
                MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.65), Inches(3.45), Inches(12.0), Inches(1.55)
            )
            card.fill.solid()
            card.fill.fore_color.rgb = hex_to_rgb(theme["accent_soft"])
            card.line.color.rgb = hex_to_rgb(theme["accent"])
            card.line.width = Pt(1.5)

            atitle = slide.shapes.add_textbox(Inches(0.95), Inches(3.6), Inches(11.4), Inches(0.4))
            pa1 = atitle.text_frame.paragraphs[0]
            pa1.text = s.get("analogy_title", "Everyday Analogy").upper()
            pa1.font.name = theme["font"]
            pa1.font.size = Pt(13)
            pa1.font.bold = True
            pa1.font.color.rgb = hex_to_rgb(theme["accent"])

            abody = slide.shapes.add_textbox(Inches(0.95), Inches(4.02), Inches(11.4), Inches(0.9))
            atf = abody.text_frame
            atf.word_wrap = True
            pa2 = atf.paragraphs[0]
            pa2.text = s.get("analogy_text", "")
            pa2.font.name = theme["font"]
            pa2.font.size = Pt(19)
            pa2.font.italic = True
            pa2.font.color.rgb = hex_to_rgb(theme["title"])

            if s.get("key_points"):
                add_bullets(slide, s["key_points"], theme, top=5.25, height=1.5, font_size=17)

            add_footer(slide, idx, theme, presenter)

        elif stype == "compare_cards":
            add_slide_title(slide, s.get("title", "Comparison"), theme)
            cards_spec = [
                (0.65, s.get("left_title", "Option A"), s.get("left_points", []), theme["accent"]),
                (6.85, s.get("right_title", "Option B"), s.get("right_points", []), theme.get("accent_alt", theme["accent"])),
            ]
            for x_pos, c_title, c_points, hdr_color in cards_spec:
                bg_card = slide.shapes.add_shape(
                    MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x_pos), Inches(1.55), Inches(5.8), Inches(5.05)
                )
                bg_card.fill.solid()
                bg_card.fill.fore_color.rgb = hex_to_rgb(theme["accent_soft"])
                bg_card.line.color.rgb = hex_to_rgb(theme["border"])
                bg_card.line.width = Pt(1)

                hdr_bar = slide.shapes.add_shape(
                    MSO_SHAPE.RECTANGLE, Inches(x_pos), Inches(1.55), Inches(5.8), Inches(0.65)
                )
                hdr_bar.fill.solid()
                hdr_bar.fill.fore_color.rgb = hex_to_rgb(hdr_color)
                hdr_bar.line.fill.background()
                ph = hdr_bar.text_frame.paragraphs[0]
                ph.text = f"  {c_title}"
                ph.font.name = theme["font"]
                ph.font.size = Pt(19)
                ph.font.bold = True
                ph.font.color.rgb = hex_to_rgb(theme["white"])

                add_bullets(slide, c_points, theme, left=x_pos + 0.25, top=2.4, width=5.3, height=4.0, font_size=17)

            add_footer(slide, idx, theme, presenter)

        elif stype == "feedback_loop":
            add_slide_title(slide, s.get("title", "Feedback Architecture"), theme)
            fwd = s.get("forward_steps", [])
            fbk = s.get("feedback_steps", [])
            n = len(fwd)

            if n > 0:
                gap = 0.4
                total_w = 12.0
                box_w = min(2.4, (total_w - (n - 1) * gap) / n)
                start_x = 0.65
                fwd_centers = []

                # Top Row: Forward Path (Left -> Right)
                for i, step in enumerate(fwd):
                    x = start_x + i * (box_w + gap)
                    fwd_centers.append(x + box_w / 2)
                    rect = slide.shapes.add_shape(
                        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(1.55), Inches(box_w), Inches(0.82)
                    )
                    rect.fill.solid()
                    rect.fill.fore_color.rgb = hex_to_rgb(theme["accent_soft"])
                    rect.line.color.rgb = hex_to_rgb(theme["accent"])
                    rect.line.width = Pt(1.5)
                    p = rect.text_frame.paragraphs[0]
                    p.text = step
                    p.alignment = PP_ALIGN.CENTER
                    p.font.name = theme["font"]
                    p.font.size = Pt(14)
                    p.font.bold = True
                    p.font.color.rgb = hex_to_rgb(theme["title"])

                    if i < n - 1:
                        arr = slide.shapes.add_shape(
                            MSO_SHAPE.RIGHT_ARROW, Inches(x + box_w + 0.06), Inches(1.84), Inches(gap - 0.12), Inches(0.24)
                        )
                        arr.fill.solid()
                        arr.fill.fore_color.rgb = hex_to_rgb(theme["accent"])
                        arr.line.fill.background()

                # Bottom Row: Feedback Path (Right -> Left)
                m = len(fbk)
                if m > 0:
                    fb_box_w = min(2.4, box_w)
                    fb_total_w = m * fb_box_w + (m - 1) * gap
                    fb_start_x = (start_x + (n - 1) * (box_w + gap) + box_w) - fb_total_w

                    # Down arrow from last forward block to rightmost feedback block
                    down_x = fwd_centers[-1] - 0.12
                    d_arr = slide.shapes.add_shape(
                        MSO_SHAPE.DOWN_ARROW, Inches(down_x), Inches(2.48), Inches(0.24), Inches(0.75)
                    )
                    d_arr.fill.solid()
                    d_arr.fill.fore_color.rgb = hex_to_rgb(theme["accent"])
                    d_arr.line.fill.background()

                    for j, fb_step in enumerate(fbk):
                        x = fb_start_x + j * (fb_box_w + gap)
                        rect = slide.shapes.add_shape(
                            MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(3.32), Inches(fb_box_w), Inches(0.82)
                        )
                        rect.fill.solid()
                        rect.fill.fore_color.rgb = hex_to_rgb(theme["accent"])
                        rect.line.fill.background()
                        p = rect.text_frame.paragraphs[0]
                        p.text = fb_step
                        p.alignment = PP_ALIGN.CENTER
                        p.font.name = theme["font"]
                        p.font.size = Pt(14)
                        p.font.bold = True
                        p.font.color.rgb = hex_to_rgb(theme["white"])

                        if j < m - 1:
                            l_arr = slide.shapes.add_shape(
                                MSO_SHAPE.LEFT_ARROW, Inches(x + fb_box_w + 0.06), Inches(3.61), Inches(gap - 0.12), Inches(0.24)
                            )
                            l_arr.fill.solid()
                            l_arr.fill.fore_color.rgb = hex_to_rgb(theme["accent"])
                            l_arr.line.fill.background()

                    # Up arrow from leftmost feedback block back to forward path
                    up_x = fb_start_x + fb_box_w / 2 - 0.12
                    u_arr = slide.shapes.add_shape(
                        MSO_SHAPE.UP_ARROW, Inches(up_x), Inches(2.48), Inches(0.24), Inches(0.75)
                    )
                    u_arr.fill.solid()
                    u_arr.fill.fore_color.rgb = hex_to_rgb(theme["accent"])
                    u_arr.line.fill.background()

            add_bullets(slide, s.get("bullets", []), theme, top=4.5, height=2.2, font_size=17)
            add_footer(slide, idx, theme, presenter)

        elif stype == "concept_curve":
            add_slide_title(slide, s.get("title", "Key Principle"), theme)
            curve_path = os.path.join(tracker.charts_dir, f"slide_{idx}_curve.png")
            generated = generate_concept_curve_image(s, theme, curve_path)
            mode = s.get("mode", "ideal_vs_real").lower()

            if generated:
                tracker.log_event("concept_curve", "ok", {"slide": idx, "mode": mode, "path": generated})
                if mode == "three_panel":
                    add_fitted_picture(slide, generated, left=0.55, top=1.6, max_w=12.2, max_h=4.9)
                else:
                    bullets = s.get("bullets", [])
                    if bullets:
                        add_fitted_picture(slide, generated, left=0.6, top=1.55, max_w=7.5, max_h=5.0)
                        add_bullets(slide, bullets, theme, left=8.35, top=1.8, width=4.3, height=4.6, font_size=17)
                    else:
                        add_fitted_picture(slide, generated, left=1.2, top=1.55, max_w=10.9, max_h=5.0)
            else:
                tracker.log_event("concept_curve", "skipped", {"slide": idx})
                add_bullets(slide, s.get("bullets", []), theme)

            add_footer(slide, idx, theme, presenter)

        elif stype == "bullets":
            add_slide_title(slide, s.get("title", ""), theme)
            add_bullets(slide, s.get("bullets", []), theme)
            add_footer(slide, idx, theme, presenter)

        elif stype == "flowchart":
            add_slide_title(slide, s.get("title", ""), theme)
            steps = s.get("steps", [])
            n = len(steps)
            if n > 0:
                gap = 0.35
                total_w = 12.0
                box_w = min(2.1, (total_w - (n - 1) * gap) / n)
                start_x = 0.65

                for i, step in enumerate(steps):
                    x = start_x + i * (box_w + gap)
                    rect = slide.shapes.add_shape(
                        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(1.6), Inches(box_w), Inches(0.88)
                    )
                    rect.fill.solid()
                    rect.fill.fore_color.rgb = hex_to_rgb(theme["accent_soft"])
                    rect.line.color.rgb = hex_to_rgb(theme["accent"])
                    rect.line.width = Pt(1.5)
                    p = rect.text_frame.paragraphs[0]
                    p.text = step
                    p.alignment = PP_ALIGN.CENTER
                    p.font.name = theme["font"]
                    p.font.size = Pt(14)
                    p.font.bold = True
                    p.font.color.rgb = hex_to_rgb(theme["title"])

                    if i < n - 1:
                        arr = slide.shapes.add_shape(
                            MSO_SHAPE.RIGHT_ARROW, Inches(x + box_w + 0.06), Inches(1.92), Inches(gap - 0.12), Inches(0.24)
                        )
                        arr.fill.solid()
                        arr.fill.fore_color.rgb = hex_to_rgb(theme["accent"])
                        arr.line.fill.background()

            add_bullets(slide, s.get("bullets", []), theme, top=2.95, height=3.8, font_size=19)
            add_footer(slide, idx, theme, presenter)

        elif stype == "chart":
            add_slide_title(slide, s.get("title", ""), theme)
            chart_path = os.path.join(tracker.charts_dir, f"slide_{idx}_chart.png")
            generated = generate_chart_image(s, theme, chart_path)
            takeaways = s.get("takeaways", [])

            if generated:
                tracker.log_event("chart_render", "ok", {"slide": idx, "path": generated})
                if takeaways:
                    add_fitted_picture(slide, generated, left=0.6, top=1.55, max_w=7.8, max_h=5.1)
                    card = slide.shapes.add_shape(
                        MSO_SHAPE.ROUNDED_RECTANGLE, Inches(8.65), Inches(1.65), Inches(4.0), Inches(4.75)
                    )
                    card.fill.solid()
                    card.fill.fore_color.rgb = hex_to_rgb(theme["accent_soft"])
                    card.line.color.rgb = hex_to_rgb(theme["border"])
                    card.line.width = Pt(1)

                    hdr = slide.shapes.add_textbox(Inches(8.9), Inches(1.88), Inches(3.5), Inches(0.5))
                    ph = hdr.text_frame.paragraphs[0]
                    ph.text = "Key Takeaways"
                    ph.font.name = theme["font"]
                    ph.font.size = Pt(18)
                    ph.font.bold = True
                    ph.font.color.rgb = hex_to_rgb(theme["accent"])

                    add_bullets(slide, takeaways, theme, left=8.85, top=2.45, width=3.6, height=3.7, font_size=16)
                else:
                    add_fitted_picture(slide, generated, left=0.8, top=1.55, max_w=11.7, max_h=5.1)
            else:
                tracker.log_event("chart_render", "skipped", {"slide": idx})
                add_bullets(slide, takeaways or ["Chart data unavailable."], theme)

            add_footer(slide, idx, theme, presenter)

        elif stype == "table":
            add_slide_title(slide, s.get("title", ""), theme)
            headers = s.get("headers", [])
            rows = s.get("rows", [])
            if headers and rows:
                table_shape = slide.shapes.add_table(
                    len(rows) + 1, len(headers), Inches(0.65), Inches(1.6), Inches(12.0), Inches(4.75)
                )
                table = table_shape.table

                for c, h in enumerate(headers):
                    cell = table.cell(0, c)
                    cell.text = str(h)
                    cell.fill.solid()
                    cell.fill.fore_color.rgb = hex_to_rgb(theme["accent"])
                    p = cell.text_frame.paragraphs[0]
                    p.font.name = theme["font"]
                    p.font.size = Pt(17)
                    p.font.bold = True
                    p.font.color.rgb = hex_to_rgb(theme["white"])

                for r_idx, row in enumerate(rows, start=1):
                    row_bg = theme["bg"] if r_idx % 2 == 1 else theme["table_alt"]
                    for c_idx, val in enumerate(row):
                        cell = table.cell(r_idx, c_idx)
                        cell.text = str(val)
                        cell.fill.solid()
                        cell.fill.fore_color.rgb = hex_to_rgb(row_bg)
                        p = cell.text_frame.paragraphs[0]
                        p.font.name = theme["font"]
                        p.font.size = Pt(15)
                        p.font.bold = (c_idx == 0)
                        p.font.color.rgb = hex_to_rgb(theme["title"] if c_idx == 0 else theme["text"])

            add_footer(slide, idx, theme, presenter)

        elif stype in ("image_split", "image_placeholder"):
            add_slide_title(slide, s.get("title", ""), theme)
            add_bullets(slide, s.get("bullets", []), theme, left=0.65, top=1.55, width=6.0, font_size=18)

            local_img = s.get("local_image")
            img_query = s.get("image_query", "")
            img_path = None

            if local_img and os.path.exists(local_img):
                img_path = local_img
                tracker.log_event("image_fetch", "local_used", {"slide": idx, "path": local_img})
            elif img_query:
                save_img = os.path.join(tracker.images_dir, f"slide_{idx}_diagram.png")
                print(f"   Fetching diagram for: '{img_query}'...")
                img_path = fetch_wikimedia_image(img_query, save_img)
                tracker.log_event(
                    "image_fetch",
                    "ok" if img_path else "not_found",
                    {"slide": idx, "query": img_query, "path": img_path},
                )

            if img_path:
                add_fitted_picture(slide, img_path, left=6.95, top=1.55, max_w=5.7, max_h=5.05)
            else:
                img_box = slide.shapes.add_shape(
                    MSO_SHAPE.RECTANGLE, Inches(6.95), Inches(1.55), Inches(5.7), Inches(5.05)
                )
                img_box.fill.solid()
                img_box.fill.fore_color.rgb = hex_to_rgb(theme["accent_soft"])
                img_box.line.color.rgb = hex_to_rgb(theme["border"])
                img_box.line.width = Pt(1)
                p = img_box.text_frame.paragraphs[0]
                p.text = f"[Insert Diagram]\nSuggested search: {img_query}"
                p.alignment = PP_ALIGN.CENTER
                p.font.name = theme["font"]
                p.font.size = Pt(15)
                p.font.color.rgb = hex_to_rgb(theme["muted"])

            add_footer(slide, idx, theme, presenter)

    # Auto-append final "References & Thank You" slide
    final_num = len(slides) + 1
    end_slide = prs.slides.add_slide(blank_layout)
    set_slide_bg(end_slide, theme["bg"])
    add_slide_title(end_slide, "References", theme)
    add_speaker_notes(end_slide, "Thank you for listening. Here are the key references used for this presentation. I am happy to take any questions.")

    ref_lines = []
    for i, src in enumerate((sources or [])[:4], start=1):
        title = src.get("title", "Source").strip()
        url = src.get("url", "").strip()
        ref_lines.append(f"[{i}] {title} — {url}" if url else f"[{i}] {title}")

    if not ref_lines:
        ref_lines = ["References compiled from technical documentation and web research."]

    ref_box = end_slide.shapes.add_textbox(Inches(0.65), Inches(1.55), Inches(12.0), Inches(3.2))
    rtf = ref_box.text_frame
    rtf.word_wrap = True
    for i, line in enumerate(ref_lines):
        rp = rtf.paragraphs[0] if i == 0 else rtf.add_paragraph()
        rp.text = line
        rp.font.name = theme["font"]
        rp.font.size = Pt(14)
        rp.font.color.rgb = hex_to_rgb(theme["text"])
        rp.space_after = Pt(10)

    # Clean "Thank You" banner at bottom
    ty_box = end_slide.shapes.add_textbox(Inches(0.65), Inches(5.1), Inches(12.0), Inches(1.2))
    ty_tf = ty_box.text_frame
    p_ty = ty_tf.paragraphs[0]
    p_ty.text = "Thank You"
    p_ty.alignment = PP_ALIGN.CENTER
    p_ty.font.name = theme["font"]
    p_ty.font.size = Pt(40)
    p_ty.font.bold = True
    p_ty.font.color.rgb = hex_to_rgb(theme["accent"])

    p_q = ty_tf.add_paragraph()
    p_q.text = "Questions & Discussion"
    p_q.alignment = PP_ALIGN.CENTER
    p_q.font.name = theme["font"]
    p_q.font.size = Pt(16)
    p_q.font.color.rgb = hex_to_rgb(theme["muted"])

    add_footer(end_slide, final_num, theme, presenter)

    out_path = tracker.get_pptx_path()
    prs.save(out_path)
    tracker.log_event("ppt_build", "completed", {"output_pptx": out_path, "slide_count": final_num})
    return out_path