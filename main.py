import os
import json
from dotenv import load_dotenv
from template_config import THEMES, PRESENTER_PROFILE
from tracker import RunTracker
from web_search import search_you_com
from ai_brain import generate_slide_json
from ppt_builder import build_ppt

load_dotenv()


def choose_theme() -> dict:
    print("\nSelect a human-designed color template:")
    for key, t in THEMES.items():
        print(f"  {key}. {t['name']}")
    choice = input("Template [default 1]: ").strip()
    return THEMES.get(choice, THEMES["1"])


def ask_presenter_profile() -> dict | None:
    ans = input("Include presenter details & Reg. No. footer? (y/n) [default y]: ").strip().lower()
    if ans == "n":
        return None
    return PRESENTER_PROFILE


def open_pptx_file(path: str):
    try:
        os.startfile(os.path.abspath(path))
    except Exception:
        pass


def run_new_presentation():
    topic = input("\nEnter presentation topic: ").strip()
    if not topic:
        print("Topic cannot be empty.")
        return

    slides_in = input("Number of content slides (References slide is added automatically) [default 8]: ").strip()
    num_slides = int(slides_in) if slides_in.isdigit() and int(slides_in) >= 5 else 8

    print("Style: 1 = College Seminar  |  2 = Technical & Engineering  |  3 = Executive Overview")
    style_map = {"1": "College Seminar", "2": "Technical & Engineering", "3": "Executive Overview"}
    style = style_map.get(input("Choose style [default 1]: ").strip(), "College Seminar")

    theme = choose_theme()
    presenter = ask_presenter_profile()

    tracker = RunTracker(topic)
    tracker.log_event("init", "started", {"num_slides": num_slides, "style": style, "theme": theme["name"]})

    print("\n1. Searching You.com...")
    search_data = search_you_com(topic)
    tracker.save_json("01_web_search.json", search_data)
    tracker.log_event("web_search", "ok", {"result_count": search_data["result_count"]})

    print("2. Designing seminar blueprint with Gemini...")
    slide_json = generate_slide_json(topic, search_data["context_text"], num_slides, style)
    blueprint_path = tracker.save_json("02_slides_blueprint.json", slide_json)
    tracker.log_event("ai_brain", "ok", {"blueprint": blueprint_path})

    print(f"3. Building PPTX using '{theme['name']}'...")
    out_pptx = build_ppt(slide_json, theme, tracker, presenter=presenter, sources=search_data.get("sources", []))

    print("\n=== DONE ===")
    print(f"Presentation : {out_pptx}")
    print(f"Run Folder   : {tracker.run_dir}")
    open_pptx_file(out_pptx)


def rebuild_from_run():
    run_folder = input("\nEnter existing run folder path (e.g. runs\\20261219_...): ").strip().strip('"')
    blueprint_path = os.path.join(run_folder, "02_slides_blueprint.json")
    if not os.path.exists(blueprint_path):
        print(f"Could not find {blueprint_path}")
        return

    with open(blueprint_path, "r", encoding="utf-8") as f:
        slide_json = json.load(f)

    sources = []
    search_path = os.path.join(run_folder, "01_web_search.json")
    if os.path.exists(search_path):
        with open(search_path, "r", encoding="utf-8") as f:
            sources = json.load(f).get("sources", [])

    theme = choose_theme()
    presenter = ask_presenter_profile()

    tracker = RunTracker(topic="rebuild", existing_dir=run_folder)
    tracker.log_event("rebuild", "started", {"theme": theme["name"]})

    out_pptx = build_ppt(slide_json, theme, tracker, presenter=presenter, sources=sources)
    print(f"\nRebuilt PPTX saved to: {out_pptx}")
    open_pptx_file(out_pptx)


def main():
    print("\n=== Modular Seminar PPT Creator (v3) ===")
    print("1. Generate new presentation")
    print("2. Rebuild / change color theme from a past run folder")
    mode = input("Choose (1 or 2): ").strip()

    if mode == "2":
        rebuild_from_run()
    else:
        run_new_presentation()


if __name__ == "__main__":
    main()