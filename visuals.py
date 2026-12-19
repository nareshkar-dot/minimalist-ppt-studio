import os
import io
import requests
import numpy as np
from PIL import Image
import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt


def fetch_wikimedia_image(query: str, save_path: str) -> str | None:
    if not query:
        return None

    api_url = "https://commons.wikimedia.org/w/api.php"
    headers = {"User-Agent": "MinimalPPTMaker/3.0 (local-desktop-tool)"}
    params = {
        "action": "query",
        "generator": "search",
        "gsrsearch": query,
        "gsrnamespace": 6,
        "gsrlimit": 5,
        "prop": "imageinfo",
        "iiprop": "url|mime",
        "iiurlwidth": 1000,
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

            with Image.open(io.BytesIO(img_resp.content)) as im:
                if im.mode in ("RGBA", "LA", "P"):
                    bg = Image.new("RGB", im.size, (255, 255, 255))
                    im_rgba = im.convert("RGBA")
                    bg.paste(im_rgba, mask=im_rgba.split()[-1])
                    im = bg
                else:
                    im = im.convert("RGB")
                im.save(save_path, format="PNG")
                return save_path
    except Exception:
        return None
    return None


def generate_chart_image(slide_spec: dict, theme: dict, save_path: str) -> str | None:
    labels = slide_spec.get("labels", [])
    raw_values = slide_spec.get("values", [])
    chart_type = slide_spec.get("chart_type", "bar").lower()
    x_label = slide_spec.get("x_label", "")
    y_label = slide_spec.get("y_label", "")

    if not labels or not raw_values or len(labels) != len(raw_values):
        return None

    values = []
    for v in raw_values:
        try:
            values.append(float(v))
        except (ValueError, TypeError):
            values.append(0.0)

    fig, ax = plt.subplots(figsize=(7.2, 4.4), dpi=220)
    fig.patch.set_facecolor(theme["bg"])
    ax.set_facecolor(theme["bg"])

    accent = theme["accent"]
    text_color = theme["text"]
    muted = theme["muted"]
    grid_color = theme["border"]

    if chart_type == "line":
        ax.plot(labels, values, color=accent, marker="o", linewidth=2.6, markersize=7)
        ax.fill_between(range(len(labels)), values, color=accent, alpha=0.10)
        for i, val in enumerate(values):
            ax.annotate(
                f"{val:g}",
                (i, val),
                textcoords="offset points",
                xytext=(0, 8),
                ha="center",
                fontsize=10,
                fontweight="bold",
                color=text_color,
            )
        ax.yaxis.grid(True, linestyle="--", alpha=0.5, color=grid_color)

    elif chart_type == "barh":
        bars = ax.barh(labels, values, color=accent, height=0.55)
        ax.invert_yaxis()
        for bar in bars:
            w = bar.get_width()
            ax.text(
                w + (max(values) * 0.02 if max(values) else 0.2),
                bar.get_y() + bar.get_height() / 2,
                f"{w:g}",
                va="center",
                fontsize=10,
                fontweight="bold",
                color=text_color,
            )
        ax.xaxis.grid(True, linestyle="--", alpha=0.5, color=grid_color)

    else:
        bars = ax.bar(labels, values, color=accent, width=0.55)
        for bar in bars:
            h = bar.get_height()
            ax.text(
                bar.get_x() + bar.get_width() / 2,
                h + (max(values) * 0.02 if max(values) else 0.2),
                f"{h:g}",
                ha="center",
                va="bottom",
                fontsize=10,
                fontweight="bold",
                color=text_color,
            )
        ax.yaxis.grid(True, linestyle="--", alpha=0.5, color=grid_color)

    ax.set_axisbelow(True)
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_color(grid_color)
    ax.spines["bottom"].set_color(grid_color)
    ax.tick_params(colors=text_color, labelsize=10)

    if len(labels) > 4 and chart_type != "barh":
        plt.xticks(rotation=18, ha="right")
    if x_label:
        ax.set_xlabel(x_label, fontsize=10, color=muted, labelpad=8)
    if y_label:
        ax.set_ylabel(y_label, fontsize=10, color=muted, labelpad=8)

    plt.tight_layout()
    plt.savefig(save_path, dpi=220, facecolor=theme["bg"])
    plt.close(fig)
    return save_path if os.path.exists(save_path) else None


def _get_curve_xy(shape: str):
    x = np.linspace(0, 1, 200)
    s = (shape or "linear").lower()
    if s in ("compressing", "saturating"):
        y = np.tanh(2.4 * x) / np.tanh(2.4)
    elif s in ("expanding", "exponential"):
        y = np.power(x, 2.0)
    elif s == "threshold":
        y = 1 / (1 + np.exp(-10 * (x - 0.5)))
    elif s == "noisy":
        rng = np.random.default_rng(42)
        y = 0.5 + 0.25 * np.sin(2 * np.pi * 2.5 * x) + 0.14 * rng.normal(size=len(x))
        y = np.clip(y, 0.05, 0.95)
    elif s == "filtered":
        y = 0.5 + 0.25 * np.sin(2 * np.pi * 2.5 * x)
    else:
        y = x
    return x, y


def generate_concept_curve_image(slide_spec: dict, theme: dict, save_path: str) -> str | None:
    mode = slide_spec.get("mode", "ideal_vs_real").lower()
    bg = theme["bg"]
    accent = theme["accent"]
    accent_alt = theme.get("accent_alt", accent)
    text_color = theme["text"]
    muted = theme["muted"]

    if mode == "three_panel":
        panels = slide_spec.get("panels", [])
        if len(panels) < 3:
            return None

        fig, axes = plt.subplots(1, 3, figsize=(11.5, 4.1), dpi=220)
        fig.patch.set_facecolor(bg)
        colors = [accent_alt, muted, accent]

        for i, ax in enumerate(axes):
            p = panels[i]
            x, y = _get_curve_xy(p.get("shape", "linear"))
            ax.set_facecolor(bg)
            ax.plot(x, y, color=colors[i], linewidth=3.2)
            ax.set_xlim(0, 1.05)
            ax.set_ylim(0, 1.1)
            ax.set_xticks([])
            ax.set_yticks([])
            ax.spines["top"].set_visible(False)
            ax.spines["right"].set_visible(False)
            ax.spines["left"].set_color(text_color)
            ax.spines["bottom"].set_color(text_color)
            ax.spines["left"].set_linewidth(1.4)
            ax.spines["bottom"].set_linewidth(1.4)

            title = p.get("title", f"Stage {i + 1}")
            caption = p.get("caption", "")
            ax.set_xlabel(f"{title}\n{caption}", fontsize=10.5, color=text_color, labelpad=12)

        plt.subplots_adjust(wspace=0.45, bottom=0.25, top=0.92, left=0.05, right=0.95)
        # Draw "+" and "=" between panels
        fig.text(0.355, 0.58, "+", fontsize=28, fontweight="bold", color=text_color, ha="center", va="center")
        fig.text(0.655, 0.58, "=", fontsize=28, fontweight="bold", color=text_color, ha="center", va="center")

        plt.savefig(save_path, dpi=220, facecolor=bg)
        plt.close(fig)
        return save_path if os.path.exists(save_path) else None

    # Default: "ideal_vs_real" annotated comparison curve
    x, y_real = _get_curve_xy(slide_spec.get("curve_shape", "saturating"))
    y_ideal = x

    fig, ax = plt.subplots(figsize=(7.4, 4.6), dpi=220)
    fig.patch.set_facecolor(bg)
    ax.set_facecolor(bg)

    ideal_lbl = slide_spec.get("ideal_label", "Ideal: straight line")
    real_lbl = slide_spec.get("real_label", "Real: nonlinear behavior")
    callout = slide_spec.get("callout_text", "Deviation from ideal")

    ax.plot(x, y_ideal, linestyle="--", color=muted, linewidth=2.4, label=ideal_lbl)
    ax.plot(x, y_real, color=accent, linewidth=3.4, label=real_lbl)

    # Point callout arrow to the region of largest difference
    diff_idx = int(np.argmax(np.abs(y_real - y_ideal)))
    if diff_idx < 30 or diff_idx > 175:
        diff_idx = 145
    tx, ty = x[diff_idx], y_real[diff_idx]
    text_y = max(0.22, ty - 0.30) if ty > 0.55 else min(0.85, ty + 0.28)
    text_x = max(0.30, tx - 0.22)

    ax.annotate(
        callout,
        xy=(tx, ty),
        xytext=(text_x, text_y),
        fontsize=11,
        fontweight="bold",
        color=accent,
        arrowprops=dict(arrowstyle="->", color=accent, lw=2.0),
    )

    ax.set_xlim(0, 1.05)
    ax.set_ylim(0, 1.1)
    ax.set_xticks([])
    ax.set_yticks([])
    ax.spines["top"].set_visible(False)
    ax.spines["right"].set_visible(False)
    ax.spines["left"].set_color(text_color)
    ax.spines["bottom"].set_color(text_color)
    ax.spines["left"].set_linewidth(1.5)
    ax.spines["bottom"].set_linewidth(1.5)

    ax.set_xlabel(slide_spec.get("x_label", "Input"), fontsize=12, color=text_color, labelpad=10)
    ax.set_ylabel(slide_spec.get("y_label", "Output"), fontsize=12, color=text_color, labelpad=10)
    ax.legend(frameon=False, loc="upper left", fontsize=11, labelcolor=text_color)

    plt.tight_layout()
    plt.savefig(save_path, dpi=220, facecolor=bg)
    plt.close(fig)
    return save_path if os.path.exists(save_path) else None