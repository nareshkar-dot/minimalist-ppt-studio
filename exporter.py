import os
import re
import glob


def _slide_sort_key(filepath: str) -> int:
    name = os.path.basename(filepath)
    nums = re.findall(r"\d+", name)
    return int(nums[-1]) if nums else 0


def export_pptx_to_pdf_and_previews(pptx_path: str, previews_dir: str) -> dict:
    """
    Uses Windows PowerPoint silently in the background to:
    1. Export a PDF next to the PPTX file.
    2. Export crisp 1280x720 PNG images of every slide for browser preview.
    """
    abs_pptx = os.path.abspath(pptx_path)
    abs_pdf = os.path.splitext(abs_pptx)[0] + ".pdf"
    abs_previews = os.path.abspath(previews_dir)
    os.makedirs(abs_previews, exist_ok=True)

    # Clear old preview images before re-exporting
    for old_img in glob.glob(os.path.join(abs_previews, "*.PNG")) + glob.glob(os.path.join(abs_previews, "*.png")):
        try:
            os.remove(old_img)
        except OSError:
            pass

    try:
        import pythoncom
        import win32com.client
    except ImportError:
        return {
            "ok": False,
            "error": "pywin32 is not installed. Run: pip install pywin32",
            "pdf_path": None,
            "images": [],
        }

    pythoncom.CoInitialize()
    powerpoint = None
    presentation = None

    try:
        powerpoint = win32com.client.DispatchEx("PowerPoint.Application")
        presentation = powerpoint.Presentations.Open(abs_pptx, ReadOnly=True, Untitled=False, WithWindow=False)

        # 32 = ppSaveAsPDF
        presentation.SaveAs(abs_pdf, 32)
        # Export all slides as 1280x720 PNGs
        presentation.Export(abs_previews, "PNG", 1280, 720)

        images = sorted(
            glob.glob(os.path.join(abs_previews, "*.PNG")) + glob.glob(os.path.join(abs_previews, "*.png")),
            key=_slide_sort_key,
        )
        # Deduplicate on Windows case-insensitive filesystem
        seen = set()
        unique_images = []
        for img in images:
            low = img.lower()
            if low not in seen:
                seen.add(low)
                unique_images.append(img)

        return {
            "ok": True,
            "error": None,
            "pdf_path": abs_pdf if os.path.exists(abs_pdf) else None,
            "images": unique_images,
        }
    except Exception as e:
        return {
            "ok": False,
            "error": f"PowerPoint export failed: {e}",
            "pdf_path": None,
            "images": [],
        }
    finally:
        if presentation is not None:
            try:
                presentation.Close()
            except Exception:
                pass
        if powerpoint is not None:
            try:
                powerpoint.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()