import io
from pypdf import PdfReader


def extract_text_from_upload(uploaded_file, max_chars: int = 18000) -> str:
    """Extracts clean text from an uploaded PDF, TXT, or MD file."""
    if uploaded_file is None:
        return ""

    name = uploaded_file.name.lower()
    raw_bytes = uploaded_file.getvalue()

    if name.endswith(".pdf"):
        reader = PdfReader(io.BytesIO(raw_bytes))
        pages_text = []
        for idx, page in enumerate(reader.pages, start=1):
            text = (page.extract_text() or "").strip()
            if text:
                pages_text.append(f"[Page {idx}]\n{text}")
        full_text = "\n\n".join(pages_text)
    else:
        full_text = raw_bytes.decode("utf-8", errors="ignore").strip()

    if len(full_text) > max_chars:
        full_text = full_text[:max_chars] + "\n...[truncated to fit context]"
    return full_text