import os
import requests


def search_you_com(topic: str) -> dict:
    api_key = os.getenv("YOU_API_KEY")
    if not api_key:
        raise RuntimeError("YOU_API_KEY is missing in your .env file.")

    query = f"{topic} technical overview specifications statistics metrics architecture"
    url = "https://ydc-index.io/v1/search"
    headers = {
        "X-API-Key": api_key.strip(),
        "Content-Type": "application/json",
    }
    payload = {
        "query": query,
        "count": 6,
    }

    resp = requests.post(url, headers=headers, json=payload, timeout=20)
    if resp.status_code != 200:
        raise RuntimeError(f"You.com API error {resp.status_code}: {resp.text}")

    raw_data = resp.json()
    web_results = raw_data.get("results", {}).get("web", [])

    sources = []
    context_lines = []
    for hit in web_results[:6]:
        title = hit.get("title", "")
        url_hit = hit.get("url", "")
        desc = hit.get("description", "")
        snippets = " ".join(hit.get("snippets", []))
        sources.append({"title": title, "url": url_hit, "description": desc})
        context_lines.append(f"- {title}: {desc} {snippets}".strip())

    return {
        "query": query,
        "result_count": len(sources),
        "sources": sources,
        "context_text": "\n".join(context_lines),
    }