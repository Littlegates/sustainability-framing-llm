"""
Screens a sustainability report for framing (business case or paradoxical).

Each sentence is sent to the model, and only flagged sentences are kept.
Output: an Excel file for manual coding, a second Excel file with the
model's labels and reasons, and a CSV of the flagged sentences.
"""

import os
import re
import json
import time
import pandas as pd

# Settings
OPENAI_API_KEY = os.environ.get("OPENAI_API_KEY")
MODEL = "gpt-5.6-terra"

INPUT_PATH = "reports/Company01.pdf"
COMPANY_NAME = "Company01"
REPORT_YEAR = 2023

PREVIEW_ONLY = False     # True = extract sentences only, no API calls

from openai import OpenAI
client = OpenAI(api_key=OPENAI_API_KEY, timeout=60.0, max_retries=5)


# Instructions for the model
SYSTEM_PROMPT = """You are an expert in corporate sustainability and paradox theory. You are screening sentences from a sustainability report to identify how the firm frames sustainability.

## WHAT TO FLAG

Flag a sentence if it does ANY of the following:

(A) Frames a tension between the firm's economic, environmental, or social goals
    - growth vs. emissions reduction
    - efficiency vs. resource constraints
    - product quality vs. recycled materials
    - sales vs. consumer health

(B) Justifies sustainability instrumentally, by reference to business value
    - sustainability described as producing competitive advantage, growth, profitability, reputation, brand strength, market position, resilience, or risk reduction
    - social or environmental goals presented as valuable because of what they deliver to the business
    - example: "diversity matters not only in ethical terms, but also for growth"
    - example: "our strong reputation is thanks to our commitment to sustainability"
    - example: "ESG is a catalyst for differentiation and competitive advantage"

(C) Presents economic, environmental and social goals as naturally aligned or mutually reinforcing
    - example: sustainability that "integrates" with the business
    - example: sustainability that "multiplies the positive effects on the Company and on the communities"
    - here a potential tension exists but is resolved implicitly: the firm assumes that its sustainability goals and its economic goals point in the same direction (a win-win view)

Categories B and C do NOT require an explicit conflict. The instrumental logic itself is what matters — this follows Hahn et al.'s definition of the business case frame, in which sustainability is valued as a means to economic ends.

## WHAT NOT TO FLAG

- purely descriptive statements of activities, programmes, statistics or results
- commitments and targets with no justification attached
- external conditions: market volatility, inflation, geopolitical instability, pandemics, climate change described as context
- external social problems described as background ("farmers face poverty")
- governance conflicts of interest
- standard terms: "work-life balance", "balanced diet", "balanced reporting"
- the mere presence of words like "tension", "challenge", "despite" or "both" without one of the three conditions above

## YOUR RESPONSE

If none of (A), (B) or (C) applies (the sentence is not_applicable for framing):
{"flag": false}

If one of them applies:
{"flag": true, "suggested_label": "business_case" or "paradoxical", "reason": "one short sentence", "confidence": 0-100}

## CHOOSING THE LABEL

"business_case": sustainability justified instrumentally by economic benefit, OR a tension presented as resolved, overcome, or win-win. This covers category A when the tension is resolved, and all of categories B and C.

"paradoxical": a genuine tension accepted as ONGOING, with competing goals pursued simultaneously and not resolved. All three must hold:
  1. Opposition — a specific conflict between goals is named
  2. Interdependence — the goals are presented as interconnected
  3. Persistence — the tension is presented as ongoing, NOT solved

If a tension is described as achieved, solved or overcome, it is business_case, not paradoxical.

When a sentence is borderline between business_case and paradoxical, choose business_case.

Respond with ONLY the JSON object, nothing else."""


# Reading and splitting the report
COMMON_WORDS = {
    'the', 'and', 'of', 'to', 'in', 'we', 'our', 'for', 'with', 'is',
    'that', 'this', 'are', 'as', 'by', 'on', 'at', 'from', 'has', 'have',
    'was', 'were', 'been', 'their', 'they', 'which', 'also', 'all', 'its'
}


def load_text(path):
    ext = os.path.splitext(path)[1].lower()
    if ext == ".txt":
        with open(path, "r", encoding="utf-8", errors="ignore") as f:
            return f.read()
    elif ext == ".pdf":
        import pymupdf
        doc = pymupdf.open(path)
        text = ""
        for i, page in enumerate(doc):
            print(f"   Reading page {i+1}/{len(doc)}", end="\r")
            text += page.get_text() + " "
        doc.close()
        print()
        return text
    raise ValueError(f"Unsupported file type: {ext}")


def clean_text(text):
    text = re.sub(r'(\w)-\s+(\w)', r'\1\2', text)
    text = re.sub(r'(\w)[\u00AD\u2010\u2011]\s*(\w)', r'\1\2', text)
    text = re.sub(r'[^\x00-\x7F\u00C0-\u017F]+', ' ', text)
    text = re.sub(r'[^\w\s.,;:!?%€$/\'"()-]', ' ', text)
    text = re.sub(r'\s+', ' ', text)
    return text.strip()


def is_narrative(sentence):
    words = sentence.split()
    if len(words) < 8 or len(words) > 60:
        return False
    if sum(c.isdigit() for c in sentence) / max(len(sentence), 1) > 0.15:
        return False
    if not re.search(r'[a-z]{3,}', sentence):
        return False
    lw = {w.lower().strip('.,;:!?()"\'') for w in words}
    if len(lw & COMMON_WORDS) < 2:
        return False
    if any(len(w) > 20 for w in words):
        return False
    if sum(1 for c in sentence if ord(c) > 127) / max(len(sentence), 1) > 0.05:
        return False
    if len(re.findall(r'\b[Pp]\.?\s?\d{1,3}\b', sentence)) >= 2:
        return False
    if sum(1 for w in words if w.isupper() and len(w) > 2) / len(words) > 0.25:
        return False
    if not sentence.rstrip().endswith(('.', '!', '?', '"')):
        return False
    first = sentence.lstrip()[:1]
    if not (first.isupper() or first in '"\'' or first.isdigit()):
        return False
    return True


def split_sentences(text):
    parts = re.split(r'(?<=[.!?])\s+(?=[A-Z"\'])', text)
    return [p.strip() for p in parts if is_narrative(p.strip())]


# Asking the model
def screen_sentence(sentence, attempt=1, max_attempts=4):
    """Screen one sentence, retrying with backoff on connection errors."""
    try:
        r = client.chat.completions.create(
            model=MODEL,
            max_completion_tokens=2000,
            messages=[
                {"role": "system", "content": SYSTEM_PROMPT},
                {"role": "user", "content": sentence}
            ]
        )
        content = r.choices[0].message.content
        if content is None:
            return {"flag": None, "error": "empty response (possibly truncated)"}
        text = content.strip()
        text = text.replace("```json", "").replace("```", "").strip()
        # If the model wrapped the JSON in prose, extract the object
        if not text.startswith("{"):
            m = re.search(r'\{.*\}', text, re.DOTALL)
            if m:
                text = m.group(0)
        return json.loads(text)
    except json.JSONDecodeError as e:
        preview = text[:150] if 'text' in dir() else "(no text)"
        return {"flag": None, "error": f"JSON parse failed. Model returned: {preview!r}"}
    except Exception as e:
        msg = str(e)
        # Connection problems are usually transient - wait and retry
        if attempt < max_attempts and ("onnection" in msg or "imeout" in msg
                                       or "rate_limit" in msg.lower()):
            wait = 2 ** attempt          # 2s, 4s, 8s
            time.sleep(wait)
            return screen_sentence(sentence, attempt + 1, max_attempts)
        return {"flag": None, "error": msg[:150]}


# Excel files
def write_blind_file(rows, out_path):
    """Sentences only, for manual coding."""
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.worksheet.datavalidation import DataValidation

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "My Coding"

    headers = ["No", "Position", "Sentence", "My label", "Notes"]
    fill = PatternFill(start_color="2F5496", end_color="2F5496", fill_type="solid")
    font = Font(bold=True, color="FFFFFF", size=11)

    for c, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=c, value=h)
        cell.fill, cell.font = fill, font
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    for c, w in enumerate([5, 9, 90, 18, 35], 1):
        ws.column_dimensions[chr(64 + c)].width = w

    for i, r in enumerate(rows, start=2):
        ws.cell(row=i, column=1, value=i - 1)
        ws.cell(row=i, column=2, value=r["position"])
        c3 = ws.cell(row=i, column=3, value=r["sentence"])
        c3.alignment = Alignment(wrap_text=True, vertical='top')
        ws.row_dimensions[i].height = 50

    n = len(rows) + 1
    dv = DataValidation(type="list",
                        formula1='"not_applicable,business_case,paradoxical,exclude"',
                        allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(f"D2:D{n}")
    ws.freeze_panes = "A2"

    _add_guide(wb)
    wb.save(out_path)


def write_model_file(rows, out_path):
    """The model's labels. Open after manual coding."""
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Model Output"

    headers = ["No", "Position", "Sentence", "Model label", "Model reason", "Confidence"]
    fill = PatternFill(start_color="C00000", end_color="C00000", fill_type="solid")
    font = Font(bold=True, color="FFFFFF", size=11)

    for c, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=c, value=h)
        cell.fill, cell.font = fill, font
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    for c, w in enumerate([5, 9, 65, 16, 50, 11], 1):
        ws.column_dimensions[chr(64 + c)].width = w

    highlight = PatternFill(start_color="FFE699", end_color="FFE699", fill_type="solid")

    for i, r in enumerate(rows, start=2):
        ws.cell(row=i, column=1, value=i - 1)
        ws.cell(row=i, column=2, value=r["position"])
        c3 = ws.cell(row=i, column=3, value=r["sentence"])
        c3.alignment = Alignment(wrap_text=True, vertical='top')
        ws.cell(row=i, column=4, value=r["suggested_label"])
        c5 = ws.cell(row=i, column=5, value=r["reason"])
        c5.alignment = Alignment(wrap_text=True, vertical='top')
        ws.cell(row=i, column=6, value=r["confidence"])
        if r["suggested_label"] == "paradoxical":
            for col in range(1, 7):
                ws.cell(row=i, column=col).fill = highlight
        ws.row_dimensions[i].height = 55

    ws.freeze_panes = "A2"

    note = wb.create_sheet("READ FIRST")
    note.append(["DO NOT OPEN THIS FILE BEFORE YOU HAVE CODED YOUR OWN FILE"])
    note.append([""])
    note.append(["This file contains the model's classification."])
    note.append(["Seeing it before you code your own would bias your judgement"])
    note.append(["and invalidate the comparison."])
    note.append([""])
    note.append(["Row numbers match your file, so you can compare side by side."])
    note.append([""])
    note.append(["Yellow rows = model suggested 'paradoxical'."])
    note.column_dimensions['A'].width = 75
    note['A1'].font = Font(bold=True, size=13, color="C00000")

    wb.save(out_path)


def _add_guide(wb):
    from openpyxl.styles import Font, Alignment
    g = wb.create_sheet("Guide")
    guide = [
        ["CODING GUIDE", ""],
        ["", ""],
        ["", "These are sentences the model identified as possibly containing"],
        ["", "a sustainability tension. Code each one yourself in column D."],
        ["", ""],
        ["FRAMING", ""],
        ["not_applicable", "Neither frame: no tension (salient or resolved) and no link between sustainability and business goals"],
        ["business_case", "Tension framed instrumentally, or presented as resolved / win-win"],
        ["paradoxical", "Tension genuine, interdependent AND ongoing; both goals pursued"],
        ["exclude", "Text extraction artefact - not codeable"],
        ["", ""],
        ["THREE CRITERIA FOR PARADOXICAL (all required)", ""],
        ["1. Opposition", "A specific conflict between goals is named"],
        ["2. Interdependence", "The goals are presented as interconnected"],
        ["3. Persistence", "The tension is ongoing, NOT solved"],
        ["", ""],
        ["COMMON TRAPS", ""],
        ["", "'tension' about markets or geopolitics -> not_applicable"],
        ["", "'challenge' with no specific conflict named -> not_applicable"],
        ["", "'both' describing the scope of an action (operations and supply chain) -> not_applicable"],
        ["", "'balance' as in work-life balance or balanced reporting -> not_applicable"],
        ["", "a tension described as achieved or overcome -> business_case"],
        ["", "goals presented as aligned or mutually reinforcing (win-win) -> business_case"],
    ]
    for row in guide:
        g.append(row)
    g.column_dimensions['A'].width = 40
    g.column_dimensions['B'].width = 80
    g['A1'].font = Font(bold=True, size=14)
    for r in range(1, len(guide) + 1):
        cell = g.cell(row=r, column=1)
        if cell.value and cell.value.isupper():
            cell.font = Font(bold=True, size=11, color="2F5496")
    for row in g.iter_rows(min_col=2, max_col=2):
        for cell in row:
            cell.alignment = Alignment(wrap_text=True, vertical='top')


def main():
    print("=" * 65)
    print(f"TENSION FILTER — {COMPANY_NAME} (framing)")
    print("=" * 65)

    if not os.path.exists(INPUT_PATH):
        print(f"ERROR: file not found -> {INPUT_PATH}")
        return

    print("\n[1/3] Extracting sentences...")
    sentences = split_sentences(clean_text(load_text(INPUT_PATH)))
    print(f"   -> {len(sentences)} narrative sentences")

    if PREVIEW_ONLY:
        print("\nPREVIEW MODE - no API calls.")
        print(f"Estimated cost: ${len(sentences) * 0.0012:.2f}")
        for i, s in enumerate(sentences[:15], 1):
            print(f"  {i:3}. {s[:100]}")
        return

    print(f"\n[2/3] Screening {len(sentences)} sentences...")
    flagged = []
    errors = 0
    start = time.time()

    for i, s in enumerate(sentences, 1):
        if i == 1:
            print("   Sending first request...", flush=True)
        result = screen_sentence(s)
        if i == 1:
            print(f"   First response received: {result}", flush=True)

        if result.get("flag") is None:
            errors += 1
            if errors <= 3:
                print(f"\n   !!! API ERROR: {result.get('error')}\n")
            if errors >= 5 and len(flagged) == 0:
                print("\n\n   Stopping: 5 errors and nothing flagged.")
                print("   Check API key, model name, and client setup.")
                return
        elif result.get("flag"):
            flagged.append({
                "position": i,
                "sentence": s,
                "suggested_label": result.get("suggested_label", ""),
                "reason": result.get("reason", ""),
                "confidence": result.get("confidence", ""),
            })

        # show progress
        if i % 10 == 0 or i == 1:
            elapsed = time.time() - start
            rate = i / elapsed if elapsed > 0 else 0
            eta = (len(sentences) - i) / rate / 60 if rate > 0 else 0
            print(f"   {i}/{len(sentences)}   flagged: {len(flagged)}   "
                  f"errors: {errors}   ETA {eta:.0f} min", flush=True)

        # save progress in case the run stops
        if i % 25 == 0 and flagged:
            print(f"   [saved {len(flagged)} flagged so far]", flush=True)
            pd.DataFrame(flagged).to_csv(
                f"{COMPANY_NAME.lower()}_flagged_partial.csv",
                index=False, encoding="utf-8-sig")

        time.sleep(0.4)

    if not flagged:
        print(f"\n\n   No sentences flagged. Errors: {errors}/{len(sentences)}")
        if errors:
            print("   All requests failed - check API key / model name / client setup.")
        return

    print("\n\n[3/3] Writing output...")
    my_file = f"{COMPANY_NAME.lower()}_1_MY_CODING.xlsx"
    model_file = f"{COMPANY_NAME.lower()}_2_MODEL_OUTPUT.xlsx"
    write_blind_file(flagged, my_file)
    write_model_file(flagged, model_file)
    pd.DataFrame(flagged).to_csv(
        f"{COMPANY_NAME.lower()}_flagged.csv", index=False, encoding="utf-8-sig")

    print("\n" + "=" * 65)
    print("DONE")
    print("=" * 65)
    print(f"  Sentences screened : {len(sentences)}")
    print(f"  Flagged            : {len(flagged)} ({len(flagged)/len(sentences)*100:.1f}%)")
    print(f"  Errors             : {errors}")

    print(f"\n  (Model's label distribution is not shown here, so it does")
    print(f"   not influence your coding. It is in file 2.)")

    print(f"\n  Two files created:")
    print(f"    1. {my_file}")
    print(f"       -> Code this one FIRST, without opening the other file.")
    print(f"    2. {model_file}")
    print(f"       -> Open only AFTER you finish coding. Row numbers match.")


if __name__ == "__main__":
    main()
