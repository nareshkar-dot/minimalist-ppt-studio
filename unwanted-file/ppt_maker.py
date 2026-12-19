import os
import re
import io
import json
import requests
from PIL import Image
from dotenv import load_dotenv
from google import genai
from google.genai import types
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN

load_dotenv()

# --- CONFIG ---
GEMINI_API_KEY = os.getenv("GEMINI_API_KEY")
YOU_API_KEY = os.getenv("YOU_API_KEY")
OUTPUT_DIR = "output"

# Strict Black & White Theme
FONT_NAME = "Calibri"
PURE_WHITE = RGBColor(255, 255, 255)
PURE_BLACK = RGBColor(0, 0, 0)
SOFT_BLACK = RGBColor(30, 30, 30)
MUTED_GREY = RGBColor(100, 100, 100)
LIGHT_GREY = RGBColor(242, 242, 242)
BORDER_GREY = RGBColor(180, 180, 180)


# --- HELPER: CLEAN FILENAME ---
def make_safe_filename(text: str) -> str:
    clean = re.sub(r"[^a-zA-Z0-9]+", "_", text.strip().lower()).strip("_")
    return clean[:50] or "presentation"


# --- STEP 1: WEB SEARCH (YOU.COM) ---
def search_you_com(topic: str) -> str:
    if not YOU_API_KEY:
        raise RuntimeError("YOU_API_KEY is missing in your .env file.")

    url = "https://ydc-index.io/v1/search"
    headers = {
        "X-API-Key": YOU_API_KEY.strip(),
        "Content-Type": "application/json",
    }
    payload = {
        "query": f"{topic} technical overview specifications architecture working",
        "count": 5,
    }

    resp = requests.post(url, headers=headers, json=payload, timeout=15)
    if resp.status_code != 200:
        print("You.com response:", resp.status_code, resp.text)
    resp.raise_for_status()
    data = resp.json()

    snippets = []
    web_results = data.get("results", {}).get("web", [])
    for hit in web_results[:5]:
        title = hit.get("title", "")
        desc = hit.get("description", "")
        extra = " ".join(hit.get("snippets", []))
        snippets.append(f"- {title}: {desc} {extra}".strip())

    return "\n".join(snippets)


# --- STEP 2: BRAIN (GEMINI API) ---
def generate_slide_json(topic: str, research_context: str, num_slides: int, style: str) -> dict:
    if not GEMINI_API_KEY:
        raise RuntimeError("GEMINI_API_KEY is missing in your .env file.")

    client = genai.Client(api_key=GEMINI_API_KEY.strip())

    prompt = f"""
    Create a minimalist, professional {num_slides}-slide presentation about: "{topic}".
    Presentation style: {style}.
    Use this web research for accurate facts, ranges, and terminology:
    {research_context}

    STRICT RULES:
    - Zero fluff, zero buzzwords, zero marketing hype.
    - Keep every bullet ultra-short (max 10-12 words).
    - Use "Term: concise explanation" format wherever helpful.
    - Every slide MUST include a "notes" field with 2-3 natural sentences for the presenter to speak.
    - For "image_split" slides, make "image_query" a short, concrete Wikipedia/Wikimedia search term (2-4 words, e.g. "EEG 10-20 system", "Transformer architecture diagram", "Block diagram ADC").
    - Output ONLY valid JSON matching this exact schema:
    {{
      "slides": [
        {{"type": "title", "title": "...", "subtitle": "...", "notes": "..."}},
        {{"type": "bullets", "title": "...", "bullets": ["Term: explanation", "..."], "notes": "..."}},
        {{"type": "image_split", "title": "...", "bullets": ["...", "..."], "image_query": "...", "notes": "..."}},
        {{"type": "flowchart", "title": "...", "steps": ["Step 1", "Step 2", "Step 3", "Step 4"], "bullets": ["...", "..."], "notes": "..."}},
        {{"type": "table", "title": "...", "headers": ["Column 1", "Column 2"], "rows": [["...", "..."], ["...", "..."]], "notes": "..."}}
      ]
    }}
    Structure requirements:
    - Slide 1 must be "title".
    - Include at least 1 "flowchart" slide, 1 "table" slide, and 1-2 "image_split" slides.
    - Final slide must be a "bullets" slide titled "Summary".
    - Total slides must be exactly {num_slides}.
    """

    response = client.models.generate_content(
        model="gemini-3.5-flash-lite",
        contents=prompt,
        config=types.GenerateContentConfig(
            response_mime_type="application/json",
            temperature=0.3,
        ),
    )
    return json.loads(response.text)


# --- STEP 3: AUTO-FETCH DIAGRAM (WIKIMEDIA COMMONS) ---
def fetch_wikimedia_image(query: str) -> io.BytesIO | None:
    if not query:
        return None

    api_url = "https://commons.wikimedia.org/w/api.php"
    headers = {"User-Agent": "MinimalPPTMaker/1.0 (local-desktop-tool)"}
    params = {
        "action": "query",
        "generator": "search",
        "gsrsearch": query,
        "gsrnamespace": 6,  # File namespace
        "gsrlimit": 5,
        "prop": "imageinfo",
        "iiprop": "url|mime",
        "iiurlwidth": 1000,  # Wikimedia auto-renders SVGs to PNG thumbnails
        "format": "json",
    }

    try:
        resp = requests.get(api_url, params=params, headers=headers, timeout=12)
        resp.raise_for_status()
        pages = resp.json().get("query", {}).get("pages", {})
        if not pages:
            return None

        allowed_mimes = {"image/png", "image/jpeg", "image/svg+xml", "image/webp"}
        for page in pages.values():
            info_list = page.get("imageinfo", [])
            if not info_list:
                continue
            info = info_list[0]
            if info.get("mime") not in allowed_mimes:
                continue

            img_url = info.get("thumburl") or info.get("url")
            if not img_url:
                continue

            img_resp = requests.get(img_url, headers=headers, timeout=15)
            img_resp.raise_for_status()

            # Validate and convert to clean PNG on white background using Pillow
            with Image.open(io.BytesIO(img_resp.content)) as im:
                if im.mode in ("RGBA", "LA", "P"):
                    bg = Image.new("RGB", im.size, (255, 255, 255))
                    im_rgba = im.convert("RGBA")
                    bg.paste(im_rgba, mask=im_rgba.split()[-1])
                    im = bg
                else:
                    im = im.convert("RGB")

                buf = io.BytesIO()
                im.save(buf, format="PNG")
                buf.seek(0)
                return buf
    except Exception as e:
        print(f"   [Image skipped for '{query}': {e}]")
    return None


def add_fitted_picture(slide, image_stream_or_path, left, top, max_w, max_h):
    """Inserts an image centered inside the target box without stretching."""
    with Image.open(image_stream_or_path) as im:
        img_w, img_h = im.size

    if isinstance(image_stream_or_path, io.BytesIO):
        image_stream_or_path.seek(0)

    box_ratio = max_w / max_h
    img_ratio = img_w / img_h

    if img_ratio > box_ratio:
        final_w = max_w
        final_h = max_w / img_ratio
    else:
        final_h = max_h
        final_w = max_h * img_ratio

    offset_x = left + (max_w - final_w) / 2
    offset_y = top + (max_h - final_h) / 2
    slide.shapes.add_picture(
        image_stream_or_path, Inches(offset_x), Inches(offset_y), Inches(final_w), Inches(final_h)
    )


# --- STEP 4: B&W SLIDE BUILDER (PYTHON-PPTX) ---
def set_white_background(slide):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = PURE_WHITE


def add_speaker_notes(slide, notes_text: str):
    if notes_text:
        notes_slide = slide.notes_slide
        notes_slide.notes_text_frame.text = notes_text


def add_slide_title(slide, text: str):
    box = slide.shapes.add_textbox(Inches(0.6), Inches(0.4), Inches(12.1), Inches(0.75))
    tf = box.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = text
    p.font.name = FONT_NAME
    p.font.size = Pt(32)
    p.font.bold = True
    p.font.color.rgb = PURE_BLACK

    # Thin crisp black divider line under the title
    line = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(0.6), Inches(1.18), Inches(12.1), Inches(0.02)
    )
    line.fill.solid()
    line.fill.fore_color.rgb = PURE_BLACK
    line.line.fill.background()


def add_slide_number(slide, num: int):
    box = slide.shapes.add_textbox(Inches(12.2), Inches(6.95), Inches(0.6), Inches(0.35))
    p = box.text_frame.paragraphs[0]
    p.text = str(num)
    p.alignment = PP_ALIGN.RIGHT
    p.font.name = FONT_NAME
    p.font.size = Pt(12)
    p.font.color.rgb = MUTED_GREY


def add_bullets(slide, bullets, left=0.6, top=1.5, width=12.1, height=5.2, font_size=20):
    box = slide.shapes.add_textbox(Inches(left), Inches(top), Inches(width), Inches(height))
    tf = box.text_frame
    tf.word_wrap = True

    for i, text in enumerate(bullets):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.space_after = Pt(14)

        # Auto-bold "Term:" before the first colon
        if ":" in text and text.index(":") < 40:
            term, rest = text.split(":", 1)
            r1 = p.add_run()
            r1.text = f"•  {term}:"
            r1.font.name = FONT_NAME
            r1.font.size = Pt(font_size)
            r1.font.bold = True
            r1.font.color.rgb = PURE_BLACK

            r2 = p.add_run()
            r2.text = rest
            r2.font.name = FONT_NAME
            r2.font.size = Pt(font_size)
            r2.font.bold = False
            r2.font.color.rgb = SOFT_BLACK
        else:
            r = p.add_run()
            r.text = f"•  {text}"
            r.font.name = FONT_NAME
            r.font.size = Pt(font_size)
            r.font.color.rgb = SOFT_BLACK


def build_ppt(slide_data: dict, output_file: str):
    prs = Presentation()
    prs.slide_width = Inches(13.333)  # 16:9 widescreen
    prs.slide_height = Inches(7.5)
    blank_layout = prs.slide_layouts[6]

    for idx, s in enumerate(slide_data.get("slides", []), start=1):
        slide = prs.slides.add_slide(blank_layout)
        set_white_background(slide)
        add_speaker_notes(slide, s.get("notes", ""))
        stype = s.get("type", "bullets")

        if stype == "title":
            # Minimalist top accent bar
            bar = slide.shapes.add_shape(
                MSO_SHAPE.RECTANGLE, Inches(0.8), Inches(2.2), Inches(1.2), Inches(0.08)
            )
            bar.fill.solid()
            bar.fill.fore_color.rgb = PURE_BLACK
            bar.line.fill.background()

            t_box = slide.shapes.add_textbox(Inches(0.8), Inches(2.45), Inches(11.7), Inches(1.4))
            tf = t_box.text_frame
            tf.word_wrap = True
            p = tf.paragraphs[0]
            p.text = s.get("title", "")
            p.font.name = FONT_NAME
            p.font.size = Pt(44)
            p.font.bold = True
            p.font.color.rgb = PURE_BLACK

            sub_box = slide.shapes.add_textbox(Inches(0.8), Inches(3.95), Inches(11.7), Inches(0.9))
            tf2 = sub_box.text_frame
            tf2.word_wrap = True
            p2 = tf2.paragraphs[0]
            p2.text = s.get("subtitle", "")
            p2.font.name = FONT_NAME
            p2.font.size = Pt(22)
            p2.font.color.rgb = MUTED_GREY

        elif stype == "bullets":
            add_slide_title(slide, s.get("title", ""))
            add_bullets(slide, s.get("bullets", []))
            add_slide_number(slide, idx)

        elif stype == "flowchart":
            add_slide_title(slide, s.get("title", ""))
            steps = s.get("steps", [])
            n = len(steps)
            if n > 0:
                gap = 0.35
                total_w = 12.1
                box_w = min(2.1, (total_w - (n - 1) * gap) / n)
                start_x = 0.6

                for i, step in enumerate(steps):
                    x = start_x + i * (box_w + gap)
                    rect = slide.shapes.add_shape(
                        MSO_SHAPE.ROUNDED_RECTANGLE,
                        Inches(x),
                        Inches(1.6),
                        Inches(box_w),
                        Inches(0.85),
                    )
                    rect.fill.solid()
                    rect.fill.fore_color.rgb = PURE_WHITE
                    rect.line.color.rgb = PURE_BLACK
                    rect.line.width = Pt(1.5)

                    tf = rect.text_frame
                    tf.word_wrap = True
                    p = tf.paragraphs[0]
                    p.text = step
                    p.alignment = PP_ALIGN.CENTER
                    p.font.name = FONT_NAME
                    p.font.size = Pt(14)
                    p.font.bold = True
                    p.font.color.rgb = PURE_BLACK

                    if i < n - 1:
                        arr = slide.shapes.add_shape(
                            MSO_SHAPE.RIGHT_ARROW,
                            Inches(x + box_w + 0.06),
                            Inches(1.90),
                            Inches(gap - 0.12),
                            Inches(0.24),
                        )
                        arr.fill.solid()
                        arr.fill.fore_color.rgb = PURE_BLACK
                        arr.line.fill.background()

            add_bullets(slide, s.get("bullets", []), top=2.9, height=3.9, font_size=19)
            add_slide_number(slide, idx)

        elif stype == "table":
            add_slide_title(slide, s.get("title", ""))
            headers = s.get("headers", [])
            rows = s.get("rows", [])
            if headers and rows:
                table_shape = slide.shapes.add_table(
                    len(rows) + 1,
                    len(headers),
                    Inches(0.6),
                    Inches(1.6),
                    Inches(12.1),
                    Inches(4.8),
                )
                table = table_shape.table

                # Pure Black Header Row with White Bold Text
                for c, h in enumerate(headers):
                    cell = table.cell(0, c)
                    cell.text = str(h)
                    cell.fill.solid()
                    cell.fill.fore_color.rgb = PURE_BLACK
                    p = cell.text_frame.paragraphs[0]
                    p.font.name = FONT_NAME
                    p.font.size = Pt(18)
                    p.font.bold = True
                    p.font.color.rgb = PURE_WHITE

                # Alternating White & Light Grey Data Rows
                for r_idx, row in enumerate(rows, start=1):
                    row_bg = PURE_WHITE if r_idx % 2 == 1 else LIGHT_GREY
                    for c_idx, val in enumerate(row):
                        cell = table.cell(r_idx, c_idx)
                        cell.text = str(val)
                        cell.fill.solid()
                        cell.fill.fore_color.rgb = row_bg
                        p = cell.text_frame.paragraphs[0]
                        p.font.name = FONT_NAME
                        p.font.size = Pt(16)
                        p.font.bold = (c_idx == 0)
                        p.font.color.rgb = PURE_BLACK if c_idx == 0 else SOFT_BLACK

            add_slide_number(slide, idx)

        elif stype in ("image_split", "image_placeholder"):
            add_slide_title(slide, s.get("title", ""))
            add_bullets(slide, s.get("bullets", []), left=0.6, top=1.5, width=6.1, font_size=19)

            local_img = s.get("local_image")
            img_query = s.get("image_query", "")
            img_inserted = False

            # Priority 1: Use user's local image if specified in edited JSON
            if local_img and os.path.exists(local_img):
                add_fitted_picture(slide, local_img, left=7.0, top=1.5, max_w=5.7, max_h=5.1)
                img_inserted = True
            # Priority 2: Auto-fetch diagram from Wikimedia Commons
            elif img_query:
                print(f"   Fetching diagram for: '{img_query}'...")
                img_buf = fetch_wikimedia_image(img_query)
                if img_buf:
                    add_fitted_picture(slide, img_buf, left=7.0, top=1.5, max_w=5.7, max_h=5.1)
                    img_inserted = True

            # Fallback: Clean B&W placeholder box
            if not img_inserted:
                img_box = slide.shapes.add_shape(
                    MSO_SHAPE.RECTANGLE, Inches(7.0), Inches(1.5), Inches(5.7), Inches(5.1)
                )
                img_box.fill.solid()
                img_box.fill.fore_color.rgb = LIGHT_GREY
                img_box.line.color.rgb = BORDER_GREY
                img_box.line.width = Pt(1)
                p = img_box.text_frame.paragraphs[0]
                p.text = f"[Insert Diagram]\nSuggested search: {img_query}"
                p.alignment = PP_ALIGN.CENTER
                p.font.name = FONT_NAME
                p.font.size = Pt(15)
                p.font.color.rgb = MUTED_GREY

            add_slide_number(slide, idx)

    prs.save(output_file)
    print(f"\nDone! Saved presentation to: {output_file}")


# --- MAIN CLI ---
def main():
    os.makedirs(OUTPUT_DIR, exist_ok=True)

    print("\n=== Minimalist B&W PPT Creator ===")
    print("1. Generate new presentation")
    print("2. Rebuild presentation from an edited JSON file")
    choice = input("Choose (1 or 2): ").strip()

    if choice == "2":
        json_path = input("Enter JSON file path (e.g. output/my_topic.json): ").strip().strip('"')
        if not os.path.exists(json_path):
            print("File not found.")
            return
        with open(json_path, "r", encoding="utf-8") as f:
            slide_json = json.load(f)
        out_pptx = os.path.splitext(json_path)[0] + ".pptx"
        print("Rebuilding PPTX from JSON...")
        build_ppt(slide_json, out_pptx)
        return

    # Mode 1: New Presentation
    topic = input("\nEnter presentation topic: ").strip()
    if not topic:
        print("Topic cannot be empty.")
        return

    slides_input = input("Number of slides [default 7]: ").strip()
    num_slides = int(slides_input) if slides_input.isdigit() and int(slides_input) >= 4 else 7

    print("Style: 1 = Technical  |  2 = College Seminar  |  3 = Quick Overview")
    style_map = {"1": "Technical & Engineering", "2": "College Seminar", "3": "Quick Executive Overview"}
    style = style_map.get(input("Choose style [default 1]: ").strip(), "Technical & Engineering")

    base_name = make_safe_filename(topic)
    json_path = os.path.join(OUTPUT_DIR, f"{base_name}.json")
    pptx_path = os.path.join(OUTPUT_DIR, f"{base_name}.pptx")

    print("\n1. Searching You.com...")
    context = search_you_com(topic)

    print("2. Structuring slides with Gemini...")
    slide_json = generate_slide_json(topic, context, num_slides, style)

    with open(json_path, "w", encoding="utf-8") as f:
        json.dump(slide_json, f, indent=2, ensure_ascii=False)
    print(f"   Saved editable outline to: {json_path}")

    print("3. Building B&W PPTX...")
    build_ppt(slide_json, pptx_path)


if __name__ == "__main__":
    main()