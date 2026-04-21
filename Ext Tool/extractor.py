import requests
from bs4 import BeautifulSoup
import anthropic
import pandas as pd
import json
import re


def fetch_page_text(url: str) -> str:
    headers = {"User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36"}
    response = requests.get(url, headers=headers, timeout=15)
    response.raise_for_status()
    soup = BeautifulSoup(response.text, "html.parser")
    for tag in soup(["script", "style", "nav", "footer", "head"]):
        tag.decompose()
    text = soup.get_text(separator="\n")
    lines = [line.strip() for line in text.splitlines() if line.strip()]
    return "\n".join(lines)


def extract_data_with_ai(page_text: str) -> list[dict]:
    client = anthropic.Anthropic()

    prompt = f"""You are a data extraction expert. Below is the text content of a webpage.

Your job:
1. Identify the main repeating structured data (e.g. faculty, staff, products, events, etc.)
2. Extract ALL entries as a JSON array of objects
3. Each object should have consistent keys across all entries
4. Use clear, clean key names (e.g. "name", "title", "email", "department", "phone")
5. If a field is missing for an entry, use null
6. Return ONLY valid JSON — no explanation, no markdown, no code fences

Webpage content:
\"\"\"
{page_text[:12000]}
\"\"\"

Return only a JSON array like: [{{"key": "value"}}, ...]"""

    message = client.messages.create(
        model="claude-sonnet-4-20250514",
        max_tokens=4000,
        messages=[{"role": "user", "content": prompt}]
    )

    raw = message.content[0].text.strip()
    raw = re.sub(r"^```json|^```|```$", "", raw, flags=re.MULTILINE).strip()
    data = json.loads(raw)
    return data


def convert_to_excel(data: list[dict], output_path: str) -> str:
    df = pd.DataFrame(data)
    df.columns = [col.replace("_", " ").title() for col in df.columns]

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Extracted Data")
        ws = writer.sheets["Extracted Data"]

        from openpyxl.styles import Font, PatternFill, Alignment
        header_font = Font(name="Arial", bold=True, color="FFFFFF")
        header_fill = PatternFill("solid", start_color="2E4057")
        header_align = Alignment(horizontal="center", vertical="center")

        for cell in ws[1]:
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = header_align

        for col in ws.columns:
            max_len = max((len(str(c.value)) if c.value else 0) for c in col)
            ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 40)

    return output_path


if __name__ == "__main__":
    test_url = "https://quotes.toscrape.com/"
    print(f"Fetching: {test_url}")
    text = fetch_page_text(test_url)
    print(f"Page text extracted ({len(text)} chars)")
    print("--- Preview ---")
    print(text[:500])
    print("\nSending to AI for extraction...")
    data = extract_data_with_ai(text)
    print(f"Extracted {len(data)} records")
    print("--- Sample record ---")
    print(json.dumps(data[0], indent=2))
    out = convert_to_excel(data, "/mnt/user-data/outputs/test_output.xlsx")
    print(f"\nExcel saved to: {out}")
