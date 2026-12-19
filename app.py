import os
import json
import glob
import re
import streamlit as st
from dotenv import load_dotenv
from template_config import THEMES, PRESENTER_PROFILE, RUNS_DIR
from tracker import RunTracker
from web_search import search_you_com
from ai_brain import generate_slide_json
from ppt_builder import build_ppt
from doc_reader import extract_text_from_upload
from exporter import export_pptx_to_pdf_and_previews

load_dotenv()

st.set_page_config(page_title="Minimalist PPT Studio", layout="wide")


# --- SESSION STATE INIT ---
for key, default in {
    "slide_json": None,
    "run_dir": None,
    "sources": [],
    "pptx_path": None,
    "pdf_path": None,
    "preview_images": [],
    "topic": "",
}.items():
    if key not in st.session_state:
        st.session_state[key] = default


def _slide_sort_key(filepath: str) -> int:
    nums = re.findall(r"\d+", os.path.basename(filepath))
    return int(nums[-1]) if nums else 0


def list_past_runs() -> list[str]:
    if not os.path.exists(RUNS_DIR):
        return []
    folders = [
        d for d in os.listdir(RUNS_DIR)
        if os.path.isdir(os.path.join(RUNS_DIR, d))
        and os.path.exists(os.path.join(RUNS_DIR, d, "02_slides_blueprint.json"))
    ]
    return sorted(folders, reverse=True)


def load_run_into_state(folder_name: str):
    run_path = os.path.join(RUNS_DIR, folder_name)
    bp_path = os.path.join(run_path, "02_slides_blueprint.json")
    with open(bp_path, "r", encoding="utf-8") as f:
        st.session_state.slide_json = json.load(f)

    st.session_state.run_dir = run_path
    st.session_state.topic = folder_name

    search_path = os.path.join(run_path, "01_web_search.json")
    if os.path.exists(search_path):
        with open(search_path, "r", encoding="utf-8") as f:
            st.session_state.sources = json.load(f).get("sources", [])
    else:
        st.session_state.sources = []

    pptx_files = [f for f in os.listdir(run_path) if f.endswith(".pptx")]
    st.session_state.pptx_path = os.path.join(run_path, pptx_files[0]) if pptx_files else None

    pdf_files = [f for f in os.listdir(run_path) if f.endswith(".pdf")]
    st.session_state.pdf_path = os.path.join(run_path, pdf_files[0]) if pdf_files else None

    previews_dir = os.path.join(run_path, "previews")
    if os.path.exists(previews_dir):
        imgs = sorted(glob.glob(os.path.join(previews_dir, "*.png")) + glob.glob(os.path.join(previews_dir, "*.PNG")), key=_slide_sort_key)
        seen, unique = set(), []
        for im in imgs:
            if im.lower() not in seen:
                seen.add(im.lower())
                unique.append(im)
        st.session_state.preview_images = unique
    else:
        st.session_state.preview_images = []


def run_visual_export(pptx_path: str, run_dir: str, tracker: RunTracker | None = None):
    previews_dir = os.path.join(run_dir, "previews")
    res = export_pptx_to_pdf_and_previews(pptx_path, previews_dir)
    if res["ok"]:
        st.session_state.pdf_path = res["pdf_path"]
        st.session_state.preview_images = res["images"]
        if tracker:
            tracker.log_event("visual_export", "ok", {"pdf": res["pdf_path"], "previews": len(res["images"])})
    else:
        st.warning(res["error"])
        if tracker:
            tracker.log_event("visual_export", "failed", {"error": res["error"]})
    return res


# --- SIDEBAR: DESIGN & PROFILE CONTROLS ---
with st.sidebar:
    st.title("PPT Studio")
    st.caption("Human-style minimalist presentations")

    st.subheader("1. Color Template")
    theme_options = {t["name"]: k for k, t in THEMES.items()}
    selected_theme_name = st.selectbox("Choose palette", list(theme_options.keys()))
    theme = THEMES[theme_options[selected_theme_name]]

    st.markdown(
        f"""
        <div style="display:flex; gap:6px; margin-bottom:12px;">
          <div style="width:28px; height:20px; background:{theme['bg']}; border:1px solid #ccc; border-radius:4px;" title="Background"></div>
          <div style="width:28px; height:20px; background:{theme['title']}; border-radius:4px;" title="Title"></div>
          <div style="width:28px; height:20px; background:{theme['accent']}; border-radius:4px;" title="Accent"></div>
          <div style="width:28px; height:20px; background:{theme['accent_soft']}; border:1px solid #ccc; border-radius:4px;" title="Card"></div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    st.subheader("2. Presenter Profile")
    include_presenter = st.checkbox("Show Name & Reg. No. footer", value=True)
    presenter = None
    if include_presenter:
        p_name = st.text_input("Name", value=PRESENTER_PROFILE.get("name", ""))
        p_reg = st.text_input("Reg. No.", value=PRESENTER_PROFILE.get("reg_no", ""))
        p_dept = st.text_input("Dept / Year", value=PRESENTER_PROFILE.get("department", ""))
        p_col = st.text_input("College", value=PRESENTER_PROFILE.get("college", ""))
        presenter = {
            "name": p_name,
            "reg_no": p_reg,
            "department": p_dept,
            "college": p_col,
        }

    st.subheader("3. Visual Preview & PDF")
    auto_render_preview = st.checkbox("Auto-render Slide Previews & PDF", value=True, help="Uses Windows PowerPoint silently in the background.")

    st.divider()
    st.subheader("4. Load Past Run")
    past_runs = list_past_runs()
    if past_runs:
        chosen_run = st.selectbox("Select saved run", past_runs)
        if st.button("Load Selected Run", use_container_width=True):
            load_run_into_state(chosen_run)
            st.success(f"Loaded: {chosen_run}")
    else:
        st.caption("No past runs yet.")


# --- MAIN WORKSPACE TABS ---
tab_create, tab_preview, tab_edit, tab_backend = st.tabs(
    ["Create New Deck", "Visual Preview & PDF", "Live Slide Editor", "Backend Tracker"]
)

# ================= TAB 1: CREATE NEW DECK =================
with tab_create:
    col1, col2 = st.columns([2, 1])
    with col1:
        topic = st.text_input(
            "Presentation Topic",
            placeholder="e.g., Machine Learning based Digital Pre-Distortion for Power Amplifiers",
        )
    with col2:
        style = st.selectbox(
            "Presentation Style",
            ["College Seminar", "Technical & Engineering", "Executive Overview"],
        )

    col3, col4 = st.columns([1, 2])
    with col3:
        num_slides = st.slider("Content Slides (+1 auto References slide)", 5, 14, 8)
    with col4:
        source_mode = st.radio(
            "Research Source",
            ["Web Search + My Notes/PDF", "Web Search Only", "Only My Notes/PDF (No Web Search)"],
            horizontal=True,
        )

    uploaded_doc = None
    pasted_notes = ""
    if source_mode != "Web Search Only":
        st.markdown("**Add Your Own Material (Optional)**")
        uploaded_doc = st.file_uploader("Upload PDF, TXT, or Markdown notes", type=["pdf", "txt", "md"])
        pasted_notes = st.text_area(
            "Or paste syllabus / raw notes here",
            height=130,
            placeholder="Paste key points, syllabus units, or specs you want guaranteed in the slides...",
        )

    if st.button("Generate Presentation", type="primary", use_container_width=True):
        if not topic.strip():
            st.error("Please enter a presentation topic first.")
        else:
            with st.status("Building your presentation...", expanded=True) as status:
                try:
                    tracker = RunTracker(topic)
                    tracker.log_event(
                        "init",
                        "started",
                        {"num_slides": num_slides, "style": style, "theme": theme["name"], "source_mode": source_mode},
                    )

                    custom_notes = ""
                    if source_mode != "Web Search Only":
                        doc_text = extract_text_from_upload(uploaded_doc) if uploaded_doc else ""
                        parts = [p for p in [doc_text, pasted_notes.strip()] if p]
                        custom_notes = "\n\n".join(parts)
                        if custom_notes:
                            st.write(f"Loaded custom notes ({len(custom_notes):,} characters).")
                            tracker.save_json("00_custom_notes.json", {"chars": len(custom_notes), "file": uploaded_doc.name if uploaded_doc else "pasted"})

                    research_context = ""
                    sources = []
                    if source_mode != "Only My Notes/PDF (No Web Search)":
                        st.write("Searching You.com for technical facts & references...")
                        search_data = search_you_com(topic)
                        research_context = search_data["context_text"]
                        sources = search_data["sources"]
                        tracker.save_json("01_web_search.json", search_data)
                        tracker.log_event("web_search", "ok", {"result_count": search_data["result_count"]})
                    else:
                        if uploaded_doc:
                            sources = [{"title": f"Uploaded Document: {uploaded_doc.name}", "url": ""}]
                        tracker.save_json("01_web_search.json", {"mode": "custom_notes_only", "sources": sources})

                    st.write("Designing slide blueprint with Gemini...")
                    slide_json = generate_slide_json(
                        topic, research_context, num_slides, style, custom_notes=custom_notes
                    )
                    bp_path = tracker.save_json("02_slides_blueprint.json", slide_json)
                    tracker.log_event("ai_brain", "ok", {"blueprint": bp_path})

                    st.write(f"Building PPTX using '{theme['name']}'...")
                    out_pptx = build_ppt(slide_json, theme, tracker, presenter=presenter, sources=sources)

                    st.session_state.slide_json = slide_json
                    st.session_state.run_dir = tracker.run_dir
                    st.session_state.sources = sources
                    st.session_state.pptx_path = out_pptx
                    st.session_state.pdf_path = None
                    st.session_state.preview_images = []
                    st.session_state.topic = topic

                    if auto_render_preview:
                        st.write("Rendering slide previews & PDF via PowerPoint...")
                        run_visual_export(out_pptx, tracker.run_dir, tracker)

                    status.update(label="Presentation Ready!", state="complete", expanded=False)
                except Exception as e:
                    status.update(label="Generation failed", state="error")
                    st.error(f"Error: {e}")

    # Download buttons right after generation
    if st.session_state.pptx_path and os.path.exists(st.session_state.pptx_path):
        st.success(f"Saved to `{st.session_state.pptx_path}`. Open **Visual Preview & PDF** to inspect every slide.")
        dl1, dl2 = st.columns(2)
        with dl1:
            with open(st.session_state.pptx_path, "rb") as f:
                st.download_button(
                    label="Download PPTX",
                    data=f.read(),
                    file_name=os.path.basename(st.session_state.pptx_path),
                    mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
                    type="primary",
                    use_container_width=True,
                )
        with dl2:
            if st.session_state.pdf_path and os.path.exists(st.session_state.pdf_path):
                with open(st.session_state.pdf_path, "rb") as f:
                    st.download_button(
                        label="Download PDF",
                        data=f.read(),
                        file_name=os.path.basename(st.session_state.pdf_path),
                        mime="application/pdf",
                        use_container_width=True,
                    )


# ================= TAB 2: VISUAL PREVIEW & PDF =================
with tab_preview:
    if not st.session_state.pptx_path or not os.path.exists(st.session_state.pptx_path):
        st.info("Generate a presentation or load a past run to preview slides here.")
    else:
        p_c1, p_c2, p_c3 = st.columns([2, 1, 1])
        with p_c1:
            st.subheader("Visual Slide Preview")
            st.caption("Rendered directly by Microsoft PowerPoint so you see the exact final layout.")
        with p_c2:
            if st.button("Refresh Previews & PDF", use_container_width=True):
                with st.spinner("Rendering slides via PowerPoint..."):
                    run_visual_export(st.session_state.pptx_path, st.session_state.run_dir)
                st.rerun()
        with p_c3:
            if st.session_state.pdf_path and os.path.exists(st.session_state.pdf_path):
                with open(st.session_state.pdf_path, "rb") as f:
                    st.download_button(
                        label="Download PDF",
                        data=f.read(),
                        file_name=os.path.basename(st.session_state.pdf_path),
                        mime="application/pdf",
                        type="primary",
                        use_container_width=True,
                    )

        imgs = st.session_state.preview_images
        if not imgs:
            st.info("No preview images rendered yet. Click **Refresh Previews & PDF** above to render them.")
        else:
            view_mode = st.radio("View Mode", ["Grid View (2 per row)", "Single Slide View"], horizontal=True)
            if view_mode == "Single Slide View":
                slide_num = st.slider("Slide", 1, len(imgs), 1)
                st.image(imgs[slide_num - 1], caption=f"Slide {slide_num} of {len(imgs)}", use_container_width=True)
            else:
                for i in range(0, len(imgs), 2):
                    g1, g2 = st.columns(2)
                    with g1:
                        st.image(imgs[i], caption=f"Slide {i + 1}", use_container_width=True)
                    if i + 1 < len(imgs):
                        with g2:
                            st.image(imgs[i + 1], caption=f"Slide {i + 2}", use_container_width=True)


# ================= TAB 3: LIVE SLIDE EDITOR =================
with tab_edit:
    if not st.session_state.slide_json:
        st.info("Generate a presentation in Tab 1 or load a past run from the sidebar to edit slides here.")
    else:
        run_dir = st.session_state.run_dir
        run_id = os.path.basename(run_dir)
        slides = st.session_state.slide_json.get("slides", [])

        st.subheader(f"Editing {len(slides)} Content Slides (+ Auto References)")
        st.caption("Edit any text, chart values, or upload your own diagrams below, then click Save Edits & Rebuild.")

        for idx, s in enumerate(slides, start=1):
            stype = s.get("type", "bullets")
            title_preview = s.get("title", "Untitled")
            with st.expander(f"Slide {idx}  [{stype.upper()}]  —  {title_preview}", expanded=(idx <= 2)):
                s["title"] = st.text_input("Slide Title", value=s.get("title", ""), key=f"{run_id}_s{idx}_title")

                if stype == "title":
                    s["subtitle"] = st.text_input("Subtitle", value=s.get("subtitle", ""), key=f"{run_id}_s{idx}_sub")

                elif stype == "toc":
                    items_txt = st.text_area("Agenda Items (one per line)", value="\n".join(s.get("items", [])), height=110, key=f"{run_id}_s{idx}_toc")
                    s["items"] = [ln.strip() for ln in items_txt.splitlines() if ln.strip()]

                elif stype == "intuition":
                    s["explanation"] = st.text_area("Plain-English Explanation", value=s.get("explanation", ""), height=90, key=f"{run_id}_s{idx}_exp")
                    s["analogy_title"] = st.text_input("Analogy Box Title", value=s.get("analogy_title", "Everyday Analogy"), key=f"{run_id}_s{idx}_at")
                    s["analogy_text"] = st.text_area("Everyday Analogy", value=s.get("analogy_text", ""), height=75, key=f"{run_id}_s{idx}_ab")
                    kp_txt = st.text_area("Key Points (one per line)", value="\n".join(s.get("key_points", [])), height=80, key=f"{run_id}_s{idx}_kp")
                    s["key_points"] = [ln.strip() for ln in kp_txt.splitlines() if ln.strip()]

                elif stype == "compare_cards":
                    c1, c2 = st.columns(2)
                    with c1:
                        s["left_title"] = st.text_input("Left Card Title", value=s.get("left_title", ""), key=f"{run_id}_s{idx}_lt")
                        lp = st.text_area("Left Points (one per line)", value="\n".join(s.get("left_points", [])), height=110, key=f"{run_id}_s{idx}_lp")
                        s["left_points"] = [ln.strip() for ln in lp.splitlines() if ln.strip()]
                    with c2:
                        s["right_title"] = st.text_input("Right Card Title", value=s.get("right_title", ""), key=f"{run_id}_s{idx}_rt")
                        rp = st.text_area("Right Points (one per line)", value="\n".join(s.get("right_points", [])), height=110, key=f"{run_id}_s{idx}_rp")
                        s["right_points"] = [ln.strip() for ln in rp.splitlines() if ln.strip()]

                elif stype == "feedback_loop":
                    fwd_str = st.text_input("Forward Path (comma-separated)", value=", ".join(s.get("forward_steps", [])), key=f"{run_id}_s{idx}_fwd")
                    fbk_str = st.text_input("Feedback Path (comma-separated)", value=", ".join(s.get("feedback_steps", [])), key=f"{run_id}_s{idx}_fbk")
                    s["forward_steps"] = [x.strip() for x in fwd_str.split(",") if x.strip()]
                    s["feedback_steps"] = [x.strip() for x in fbk_str.split(",") if x.strip()]
                    b_txt = st.text_area("Bullets (one per line)", value="\n".join(s.get("bullets", [])), height=90, key=f"{run_id}_s{idx}_fb_b")
                    s["bullets"] = [ln.strip() for ln in b_txt.splitlines() if ln.strip()]

                elif stype == "flowchart":
                    steps_str = st.text_input("Steps (comma-separated)", value=", ".join(s.get("steps", [])), key=f"{run_id}_s{idx}_steps")
                    s["steps"] = [x.strip() for x in steps_str.split(",") if x.strip()]
                    b_txt = st.text_area("Bullets (one per line)", value="\n".join(s.get("bullets", [])), height=100, key=f"{run_id}_s{idx}_fc_b")
                    s["bullets"] = [ln.strip() for ln in b_txt.splitlines() if ln.strip()]

                elif stype == "chart":
                    cc1, cc2, cc3 = st.columns(3)
                    chart_types = ["bar", "barh", "line"]
                    cur_ct = s.get("chart_type", "bar").lower()
                    s["chart_type"] = cc1.selectbox("Chart Type", chart_types, index=chart_types.index(cur_ct) if cur_ct in chart_types else 0, key=f"{run_id}_s{idx}_ct")
                    s["x_label"] = cc2.text_input("X-Axis Label", value=s.get("x_label", ""), key=f"{run_id}_s{idx}_xl")
                    s["y_label"] = cc3.text_input("Y-Axis Label", value=s.get("y_label", ""), key=f"{run_id}_s{idx}_yl")

                    lbl_str = st.text_input("Labels (comma-separated)", value=", ".join(str(x) for x in s.get("labels", [])), key=f"{run_id}_s{idx}_lbl")
                    val_str = st.text_input("Numeric Values (comma-separated)", value=", ".join(str(x) for x in s.get("values", [])), key=f"{run_id}_s{idx}_val")
                    s["labels"] = [x.strip() for x in lbl_str.split(",") if x.strip()]
                    parsed_vals = []
                    for v in val_str.split(","):
                        try:
                            parsed_vals.append(float(v.strip()))
                        except ValueError:
                            pass
                    if len(parsed_vals) == len(s["labels"]):
                        s["values"] = parsed_vals

                    tk_txt = st.text_area("Key Takeaways (one per line)", value="\n".join(s.get("takeaways", [])), height=80, key=f"{run_id}_s{idx}_tk")
                    s["takeaways"] = [ln.strip() for ln in tk_txt.splitlines() if ln.strip()]

                    chart_preview = os.path.join(run_dir, "charts", f"slide_{idx}_chart.png")
                    if os.path.exists(chart_preview):
                        st.image(chart_preview, width=480)

                elif stype == "concept_curve":
                    curve_preview = os.path.join(run_dir, "charts", f"slide_{idx}_curve.png")
                    if os.path.exists(curve_preview):
                        st.image(curve_preview, width=520)
                    if s.get("mode", "ideal_vs_real") == "ideal_vs_real":
                        s["callout_text"] = st.text_input("Callout Annotation", value=s.get("callout_text", ""), key=f"{run_id}_s{idx}_co")
                        b_txt = st.text_area("Bullets (one per line)", value="\n".join(s.get("bullets", [])), height=85, key=f"{run_id}_s{idx}_cc_b")
                        s["bullets"] = [ln.strip() for ln in b_txt.splitlines() if ln.strip()]

                elif stype == "table":
                    hdr_str = st.text_input("Headers (comma-separated)", value=", ".join(s.get("headers", [])), key=f"{run_id}_s{idx}_th")
                    s["headers"] = [h.strip() for h in hdr_str.split(",") if h.strip()]
                    rows_default = "\n".join(" | ".join(str(cell) for cell in r) for r in s.get("rows", []))
                    rows_txt = st.text_area("Rows (separate columns with | , one row per line)", value=rows_default, height=120, key=f"{run_id}_s{idx}_tr")
                    s["rows"] = [[c.strip() for c in ln.split("|")] for ln in rows_txt.splitlines() if ln.strip()]

                elif stype in ("image_split", "image_placeholder"):
                    ic1, ic2 = st.columns([3, 2])
                    with ic1:
                        b_txt = st.text_area("Bullets (one per line)", value="\n".join(s.get("bullets", [])), height=130, key=f"{run_id}_s{idx}_ib")
                        s["bullets"] = [ln.strip() for ln in b_txt.splitlines() if ln.strip()]
                        s["image_query"] = st.text_input("Wikimedia Search Query", value=s.get("image_query", ""), key=f"{run_id}_s{idx}_iq")
                        custom_img = st.file_uploader("Upload your own diagram (overrides auto-fetch)", type=["png", "jpg", "jpeg"], key=f"{run_id}_s{idx}_up")
                        if custom_img is not None:
                            save_custom = os.path.join(run_dir, "images", f"slide_{idx}_custom.png")
                            os.makedirs(os.path.dirname(save_custom), exist_ok=True)
                            with open(save_custom, "wb") as img_f:
                                img_f.write(custom_img.getvalue())
                            s["local_image"] = save_custom
                            st.success("Custom diagram attached! Click 'Save Edits & Rebuild PPTX' below.")
                    with ic2:
                        cur_img = s.get("local_image") or os.path.join(run_dir, "images", f"slide_{idx}_diagram.png")
                        if cur_img and os.path.exists(cur_img):
                            st.image(cur_img, caption="Current Slide Visual", use_container_width=True)
                        else:
                            st.caption("No image fetched yet—upload one on the left or change the search query.")

                else:
                    b_txt = st.text_area("Bullets (one per line)", value="\n".join(s.get("bullets", [])), height=130, key=f"{run_id}_s{idx}_b")
                    s["bullets"] = [ln.strip() for ln in b_txt.splitlines() if ln.strip()]

                s["notes"] = st.text_area("Speaker Notes", value=s.get("notes", ""), height=70, key=f"{run_id}_s{idx}_notes")

        st.divider()
        if st.button("Save Edits & Rebuild PPTX (+ Update Previews & PDF)", type="primary", use_container_width=True):
            with st.spinner("Rebuilding presentation and updating previews..."):
                tracker = RunTracker(topic="rebuild", existing_dir=run_dir)
                tracker.save_json("02_slides_blueprint.json", st.session_state.slide_json)
                tracker.log_event("rebuild_ui", "started", {"theme": theme["name"]})
                out_pptx = build_ppt(
                    st.session_state.slide_json,
                    theme,
                    tracker,
                    presenter=presenter,
                    sources=st.session_state.sources,
                )
                st.session_state.pptx_path = out_pptx
                if auto_render_preview:
                    run_visual_export(out_pptx, run_dir, tracker)
            st.success(f"Rebuilt cleanly using '{theme['name']}'!")
            st.rerun()


# ================= TAB 4: BACKEND TRACKER =================
with tab_backend:
    if not st.session_state.run_dir:
        st.info("Run or load a presentation to inspect its backend logs and sources.")
    else:
        run_dir = st.session_state.run_dir
        st.subheader(f"Run Directory: `{run_dir}`")

        bc1, bc2 = st.columns(2)
        with bc1:
            st.markdown("**Backend Execution Log (`backend_log.json`)**")
            log_path = os.path.join(run_dir, "backend_log.json")
            if os.path.exists(log_path):
                with open(log_path, "r", encoding="utf-8") as f:
                    st.json(json.load(f))
        with bc2:
            st.markdown("**Web Search Sources (`01_web_search.json`)**")
            ws_path = os.path.join(run_dir, "01_web_search.json")
            if os.path.exists(ws_path):
                with open(ws_path, "r", encoding="utf-8") as f:
                    st.json(json.load(f))

        with st.expander("View Raw Slide Blueprint JSON (`02_slides_blueprint.json`)"):
            st.json(st.session_state.slide_json)