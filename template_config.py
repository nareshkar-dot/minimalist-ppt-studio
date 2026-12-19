from pptx.dml.color import RGBColor

GEMINI_MODEL = "gemini-3.5-flash-lite"
RUNS_DIR = "runs"

# Edit your details once for college seminars (you can toggle this on/off per run)
PRESENTER_PROFILE = {
    "name": "Your Name",
    "reg_no": "2025XXXXXX",
    "department": "B.E. ECE - II Year",
    "college": "MIT, Anna University, Chennai",
}

# Human-designed, restrained palettes (no AI-slop neon gradients)
THEMES = {
    "1": {
        "name": "Editorial Slate (Warm Paper & Deep Navy)",
        "font": "Calibri",
        "bg": "#FAF9F6",
        "title": "#14213D",
        "text": "#2B2D42",
        "muted": "#6C757D",
        "accent": "#1D4E89",
        "accent_alt": "#C85A32",
        "accent_soft": "#E9EFF6",
        "table_alt": "#F1F3F6",
        "border": "#D0D7DE",
        "white": "#FFFFFF",
    },
    "2": {
        "name": "Warm Studio (Cream & Terracotta)",
        "font": "Calibri",
        "bg": "#FBF8F3",
        "title": "#231F20",
        "text": "#332E2C",
        "muted": "#7A726D",
        "accent": "#B85042",
        "accent_alt": "#2B5B6C",
        "accent_soft": "#F4E6E2",
        "table_alt": "#F3EDE4",
        "border": "#DDD4C8",
        "white": "#FFFFFF",
    },
    "3": {
        "name": "Forest Engineering (Clean White & Deep Green)",
        "font": "Calibri",
        "bg": "#FFFFFF",
        "title": "#14281D",
        "text": "#24302A",
        "muted": "#5E6E66",
        "accent": "#1B5E4B",
        "accent_alt": "#C46D3B",
        "accent_soft": "#EBF3F0",
        "table_alt": "#F2F6F4",
        "border": "#CBD6D0",
        "white": "#FFFFFF",
    },
    "4": {
        "name": "Classic Minimalist (Black & White)",
        "font": "Calibri",
        "bg": "#FFFFFF",
        "title": "#000000",
        "text": "#1E1E1E",
        "muted": "#666666",
        "accent": "#000000",
        "accent_alt": "#555555",
        "accent_soft": "#F2F2F2",
        "table_alt": "#F2F2F2",
        "border": "#C8C8C8",
        "white": "#FFFFFF",
    },
}


def hex_to_rgb(hex_color: str) -> RGBColor:
    h = hex_color.lstrip("#")
    return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))