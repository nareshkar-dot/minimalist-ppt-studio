import os
import json
import time
from google import genai
from google.genai import types
from google.genai.errors import APIError
from template_config import GEMINI_MODEL


def generate_slide_json(
    topic: str,
    research_context: str,
    num_slides: int,
    style: str,
    custom_notes: str = "",
) -> dict:
    api_key = os.getenv("GEMINI_API_KEY")
    if not api_key:
        raise RuntimeError("GEMINI_API_KEY is missing in your .env file.")

    client = genai.Client(api_key=api_key.strip())

    source_blocks = []
    if custom_notes.strip():
        source_blocks.append(f"USER'S PRIMARY NOTES / PDF MATERIAL (prioritize this):\n{custom_notes.strip()}")
    if research_context.strip():
        source_blocks.append(f"WEB RESEARCH CONTEXT:\n{research_context.strip()}")
    combined_context = "\n\n---\n\n".join(source_blocks) or "Use accurate, well-established technical facts."

    prompt = f"""
    Design a crisp, human-crafted {num_slides}-slide presentation about: "{topic}".
    Presentation style: {style}.

    SOURCE MATERIAL:
    {combined_context}

    STRICT WRITING RULES:
    - Write like a sharp engineering student or researcher presenting to peers, NOT like an AI chatbot.
    - Zero buzzwords, zero marketing hype, zero filler phrases.
    - If USER'S PRIMARY NOTES / PDF MATERIAL is provided, anchor the terminology, numbers, and flow closely to it.
    - Keep bullets ultra-short (max 10-12 words). Use "Term: concise explanation" where helpful.
    - Every slide MUST include a "notes" field (2-3 natural spoken sentences for the presenter).
    - Do NOT generate a References or Thank You slide—the system appends that automatically.
    - For "image_split" slides, give a short 2-4 word Wikimedia Commons search term in "image_query".
    - For "chart" slides, provide numeric values only (no % or units inside "values"—put units in "y_label").

    AVAILABLE SLIDE TYPES (output ONLY valid JSON matching this schema):
    {{
      "slides": [
        {{"type": "title", "title": "...", "subtitle": "...", "notes": "..."}},
        {{"type": "toc", "title": "Agenda", "items": ["Section 1", "Section 2", "Section 3", "Section 4"], "notes": "..."}},
        {{"type": "intuition", "title": "Why This Matters", "explanation": "2-3 crisp plain-English sentences explaining the core problem.", "analogy_title": "Everyday Analogy", "analogy_text": "One clear everyday analogy (1-2 sentences).", "key_points": ["Short takeaway 1", "Short takeaway 2"], "notes": "..."}},
        {{"type": "concept_curve", "title": "...", "mode": "ideal_vs_real", "curve_shape": "saturating", "x_label": "Input", "y_label": "Output", "ideal_label": "Ideal: linear response", "real_label": "Real: flattens at peaks", "callout_text": "Peaks get compressed", "bullets": ["Key insight 1", "Key insight 2"], "notes": "..."}},
        {{"type": "concept_curve", "title": "...", "mode": "three_panel", "panels": [{{"shape": "expanding", "title": "1. Stage A", "caption": "Short explanation"}}, {{"shape": "compressing", "title": "2. Stage B", "caption": "Short explanation"}}, {{"shape": "linear", "title": "3. Final Output", "caption": "Short explanation"}}], "notes": "..."}},
        {{"type": "feedback_loop", "title": "System Architecture", "forward_steps": ["Input", "Controller", "Plant", "Output"], "feedback_steps": ["Estimator", "Sensor"], "bullets": ["Forward path: ...", "Feedback loop: ..."], "notes": "..."}},
        {{"type": "compare_cards", "title": "...", "left_title": "Component / Model A", "left_points": ["Point 1", "Point 2", "Point 3"], "right_title": "Component / Model B", "right_points": ["Point 1", "Point 2", "Point 3"], "notes": "..."}},
        {{"type": "image_split", "title": "...", "bullets": ["...", "..."], "image_query": "...", "notes": "..."}},
        {{"type": "flowchart", "title": "...", "steps": ["Step 1", "Step 2", "Step 3", "Step 4"], "bullets": ["...", "..."], "notes": "..."}},
        {{"type": "chart", "title": "...", "chart_type": "bar", "x_label": "Category", "y_label": "Value (Units)", "labels": ["A", "B", "C", "D"], "values": [12, 28, 45, 60], "takeaways": ["Key insight 1", "Key insight 2"], "notes": "..."}},
        {{"type": "table", "title": "...", "headers": ["Column 1", "Column 2"], "rows": [["...", "..."], ["...", "..."]], "notes": "..."}},
        {{"type": "bullets", "title": "...", "bullets": ["Term: explanation", "..."], "notes": "..."}}
      ]
    }}

    REQUIRED DECK STRUCTURE:
    - Slide 1: "title"
    - Slide 2: "toc" (Agenda)
    - Slide 3: "intuition" (plain-English problem + everyday analogy)
    - Middle slides: Pick the best mix from "concept_curve", "feedback_loop" (or "flowchart"), "compare_cards", "chart", "table", and "image_split" so no two consecutive slides have the same layout.
    - Last slide of this JSON: "bullets" titled "Real-World Applications" or "Summary".
    - Total slides in this JSON must be exactly {num_slides}.
    - Allowed curve_shape values for ideal_vs_real: "saturating", "exponential", "threshold".
    - Allowed shape values for three_panel: "expanding", "compressing", "linear", "noisy", "filtered".
    """

    max_retries = 4
    wait_seconds = [4, 8, 12, 16]

    for attempt in range(max_retries):
        try:
            response = client.models.generate_content(
                model=GEMINI_MODEL,
                contents=prompt,
                config=types.GenerateContentConfig(
                    response_mime_type="application/json",
                    temperature=0.3,
                ),
            )
            return json.loads(response.text)
        except APIError as e:
            if e.code in (429, 503) and attempt < max_retries - 1:
                delay = wait_seconds[attempt]
                print(f"   Gemini server busy ({e.code}). Retrying in {delay}s... (Attempt {attempt + 1}/{max_retries})")
                time.sleep(delay)
            else:
                raise