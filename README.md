# Minimalist PPT Studio

A modular Python & Streamlit application that generates clean, human-crafted PowerPoint (`.pptx`) and PDF presentations—avoiding generic AI-slop templates, cluttered gradients, and walls of text.

It combines **You.com Web Search** (for real facts and citations), **Google Gemini** (for structured slide blueprints), **Wikimedia Commons & Matplotlib** (for real diagrams, data charts, and concept curves), and **Microsoft PowerPoint automation** (for live browser previews and PDF export).

---

## Key Features

- **Human-Designed Color Palettes:** 4 restrained templates (*Editorial Slate*, *Warm Studio*, *Forest Engineering*, and *Classic Minimalist B&W*) with automatic theme switching.
- **Seminar & Engineering Layouts:** Title slide with presenter profile, Agenda (Table of Contents), Plain-English Intuition + Everyday Analogy, Ideal-vs-Real & 3-Panel Concept Curves, Closed-Loop Feedback Diagrams, 2-Card Comparisons, Data Charts (Bar, Horizontal Bar, Line), Clean Tables, Split Diagram Slides, and Auto-References + Thank You.
- **Custom Notes & PDF Support:** Upload a `.pdf`, `.txt`, or `.md` file—or paste your syllabus/notes—so slides are built directly from your material (with or without web search).
- **Live Slide Editor:** Edit titles, bullets, table rows, chart values, and speaker notes directly in the browser, upload your own diagrams, and rebuild the `.pptx` with zero extra API calls.
- **Visual Preview & PDF Export:** Silently uses Windows PowerPoint in the background to render exact 1280×720 slide previews inside the browser and export a ready-to-share `.pdf`.
- **Full Backend Tracking:** Every run is saved in a timestamped folder inside `runs/` containing raw web search sources, the editable JSON blueprint, generated charts, downloaded diagrams, and an execution log.

---

## Project Architecture

```text
minimalist-ppt-studio/
├── app.py                # Main Streamlit web app (Create, Preview/PDF, Live Editor, Tracker)
├── main.py               # Terminal CLI version (generate or rebuild from a past run)
├── ai_brain.py           # Gemini API client with strict JSON schema & auto-retry (429/503)
├── web_search.py         # You.com Search API client (v1 endpoint)
├── doc_reader.py         # Extracts text from uploaded PDF, TXT, and Markdown notes
├── visuals.py            # Wikimedia Commons image fetcher + Matplotlib charts & concept curves
├── ppt_builder.py        # python-pptx rendering engine for all slide layouts & footers
├── exporter.py           # Silent Windows PowerPoint COM exporter (PNG previews + PDF)
├── template_config.py    # Color themes, model config, and presenter profile defaults
├── tracker.py            # Creates timestamped runs/ folders and writes backend_log.json
├── requirements.txt      # Python dependencies
├── .gitignore            # Keeps .env, .venv/, runs/, and output files off GitHub
└── .env                  # (Local only — never committed) Stores your API keys
```

---

## Prerequisites & Required Links

Before setting up the project on a computer, install these tools and grab your two API keys:

| Requirement | Purpose | Link |
| :--- | :--- | :--- |
| **Python 3.10+** | Runs the backend and Streamlit app | [Download Python](https://www.python.org/downloads/) |
| **Git** | Clone, version-control, and sync with GitHub | [Download Git](https://git-scm.com/downloads) |
| **VS Code** | Code editor and integrated terminal | [Download VS Code](https://code.visualstudio.com/) |
| **Google AI Studio Key** | Powers the Gemini slide architect (`GEMINI_API_KEY`) | [Get Gemini API Key](https://aistudio.google.com/apikey) |
| **You.com API Key** | Powers live web research & citations (`YOU_API_KEY`) | [Get You.com API Key](https://api.you.com/) |
| **Microsoft PowerPoint** | *(Optional, Windows only)* Needed for live browser previews & PDF export | Microsoft 365 / Office |

---

## Step-by-Step Setup Guide (Windows + VS Code)

### 1. Clone the Repository
Open PowerShell or VS Code Terminal and run:
```powershell
git clone [https://github.com/nareshkar-dot/minimalist-ppt-studio.git](https://github.com/nareshkar-dot/minimalist-ppt-studio.git)
cd minimalist-ppt-studio
```

### 2. Create and Activate a Virtual Environment (`.venv`)
```powershell
python -m venv .venv
.venv\Scripts\Activate.ps1
```
> **If PowerShell blocks script execution**, run this once and then re-run `.venv\Scripts\Activate.ps1`:
> ```powershell
> Set-ExecutionPolicy -ExecutionPolicy RemoteSigned -Scope CurrentUser
> ```

In VS Code, press `Ctrl + Shift + P` → type **Python: Select Interpreter** → select `.\.venv\Scripts\python.exe`.

### 3. Install All Dependencies
With `(.venv)` active in your terminal:
```powershell
pip install -r requirements.txt
```

### 4. Configure Your API Keys (`.env`)
Create a file named **`.env`** in the root project folder and add your keys (no quotes, no spaces around `=`):
```env
GEMINI_API_KEY=your_google_ai_studio_key_here
YOU_API_KEY=your_you_com_api_key_here
```
*(The `.env` file is listed in `.gitignore`, so it stays private on your machine.)*

### 5. Set Your Default Presenter Profile (Optional)
Open `template_config.py` and edit `PRESENTER_PROFILE` if you want your Name, Register Number, Department, and College auto-filled on Slide 1 and in slide footers:
```python
PRESENTER_PROFILE = {
    "name": "Your Name",
    "reg_no": "2025XXXXXX",
    "department": "B.E. ECE - II Year",
    "college": "Your College Name",
}
```
*(You can also edit or toggle this off directly in the web app sidebar before generating.)*

---

## How to Use the Tool (End-to-End Workflow)

### Option A: Web App (Recommended for Daily Use)
Start the browser app with:
```powershell
streamlit run app.py
```
Your browser will open at `http://localhost:8501`.

1. **Configure the Sidebar:**
   - Pick one of the 4 human-designed **Color Templates** (with live swatch preview).
   - Toggle **Show Name & Reg. No. footer** on/off and edit presenter details if needed.
   - Keep **Auto-render Slide Previews & PDF** checked if you have Microsoft PowerPoint installed.
2. **Tab 1 — Create New Deck:**
   - Enter your **Presentation Topic**, choose a **Style** (*College Seminar*, *Technical & Engineering*, or *Executive Overview*), and set the **Slide Count** (8–10 slides works best for technical seminars).
   - Choose your **Research Source**:
     - *Web Search + My Notes/PDF* (best overall accuracy)
     - *Web Search Only* (fastest)
     - *Only My Notes/PDF* (strictly sticks to your uploaded document or syllabus)
   - Click **Generate Presentation**.
3. **Tab 2 — Visual Preview & PDF:**
   - Inspect every rendered slide in **Grid View** or **Single Slide View**.
   - Click **Download PDF** or **Download PPTX** when satisfied.
4. **Tab 3 — Live Slide Editor:**
   - Expand any slide to tweak titles, bullet points, table cells, chart numbers, or speaker notes.
   - Upload your own high-res PNG/JPG diagram on any `image_split` slide to override the auto-fetched Wikimedia diagram.
   - Switch color palettes in the sidebar anytime and click **Save Edits & Rebuild PPTX**—this updates the deck, previews, and PDF locally without calling Gemini or You.com again.
5. **Tab 4 — Backend Tracker:**
   - View `backend_log.json`, `01_web_search.json`, and the raw `02_slides_blueprint.json` for the active run.
   - Use **Load Past Run** in the sidebar to reopen and edit any earlier presentation.

### Option B: Terminal CLI Mode
If you prefer a quick terminal workflow without opening a browser:
```powershell
python main.py
```
- Choose **`1`** to generate a new presentation (auto-opens in PowerPoint when done).
- Choose **`2`** to rebuild or change the color theme of any saved folder inside `runs/`.

---

## Understanding the `runs/` Folder

Every presentation you generate creates a self-contained folder so nothing is ever overwritten:

```text
runs/20261219_234500_your_topic/
├── 00_custom_notes.json       # Metadata about uploaded PDF/notes (if used)
├── 01_web_search.json         # Exact You.com query, snippets, and source URLs
├── 02_slides_blueprint.json   # Editable JSON structure of every slide & speaker note
├── backend_log.json           # Timestamped log of every pipeline step
├── images/                    # Auto-fetched Wikimedia diagrams & custom uploads
├── charts/                    # Rendered Matplotlib data charts & concept curves
├── previews/                  # 1280x720 slide PNGs rendered by PowerPoint
├── your_topic.pptx            # Final PowerPoint presentation
└── your_topic.pdf             # Exported PDF presentation
```

---

## Tips for Best Results

- **Use 8–10 content slides for technical topics:** This gives Gemini enough room to include an Agenda, Intuition + Analogy, Concept Curve, Feedback Loop/Flowchart, Data Chart, Table, and Applications cleanly.
- **Upload your syllabus or paper for college seminars:** Feeding a PDF or pasted notes in *Web Search + My Notes/PDF* mode anchors the exact equations, terms, and subtopics your professor expects.
- **Swap weak diagrams in Tab 3:** Wikimedia Commons is great for standard technical schematics, but for niche hardware blocks, drop in your own PNG in the Live Slide Editor and click Rebuild.
- **Check Speaker Notes:** Every slide includes 2–3 natural spoken sentences in PowerPoint's Presenter View (`Alt + F5`).

---

## Troubleshooting

| Issue | Fix |
| :--- | :--- |
| **`GEMINI_API_KEY` or `YOU_API_KEY` missing** | Confirm `.env` is in the root folder (`D:\ppt-creator\.env`) with exact variable names and no extra spaces. |
| **`503 UNAVAILABLE` or `429` from Gemini** | Free-tier traffic spikes are temporary. `ai_brain.py` automatically retries 4 times with backoff; wait a minute and retry if all 4 fail. |
| **PowerPoint preview/PDF export fails** | Ensure Microsoft PowerPoint is installed on Windows and `pywin32` is installed (`pip install pywin32`). Uncheck *Auto-render Slide Previews & PDF* in the sidebar if running without PowerPoint. |
| **PowerShell blocks `.venv` activation** | Run `Set-ExecutionPolicy -ExecutionPolicy RemoteSigned -Scope CurrentUser` once in PowerShell. |
| **Wikimedia diagram not found** | In **Live Slide Editor**, shorten the *Wikimedia Search Query* to 2–3 generic words or upload your own PNG/JPG directly. |

---

## Updating & Tracking Progress with Git (VS Code)

Whenever you modify code or add new features:
1. Open **Source Control** in VS Code (`Ctrl + Shift + G`).
2. Review your changed files and confirm `.env` is not listed.
3. Enter a short commit message (e.g., `Add new slide layout`), click **Commit**, and click **Sync Changes** to push to GitHub.