"""
Screens a sustainability report for three strategic dimensions:
stakeholder engagement, orientation and time horizon.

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
SYSTEM_PROMPT = """You are an expert in corporate sustainability. You are screening sentences from a sustainability report to find those that reveal something about a company's STRATEGIC APPROACH to sustainability along three dimensions.

## THE THREE DIMENSIONS

## GENERAL PRINCIPLE (read first)

A sentence must describe a CONCRETE action, interaction, or datable time reference to receive a label on a dimension. A general statement of approach, philosophy, value, ambition, or scope is NOT enough on its own.

- "we consider the climate impact", "our focus is on farming in harmony with nature", "responsible sourcing is our way of doing business" -> these are statements of approach, not concrete actions. Do not assign orientation to them.
- Look for action verbs (launched, developed, created, implemented, revised, improved, optimised, rolled out) before assigning orientation.
- Look for a named group that is actually engaged or collaborated with before assigning stakeholder.
- Look for a datable forward-looking reference before assigning time_horizon.


### 1. STAKEHOLDER ENGAGEMENT
Who does the company involve in its sustainability work?
- "narrow": ONLY primary stakeholders linked to the firm through market transactions are engaged (Clarkson, 1995): the firm's own employees, shareholders and investors, customers, and suppliers, INCLUDING farmers who supply agricultural raw materials.
- "broad": the engagement extends beyond these transactional stakeholders, to public stakeholders (local communities, governments, public bodies) or secondary stakeholders (NGOs, research institutes, universities, external consultants, industry coalitions, trade unions, vulnerable groups, future generations).
- "not_applicable": the sentence does not concern engaging any stakeholder.

This dimension is about ENGAGING or INTERACTING with stakeholders (dialogue, collaboration, consultation, partnership, involvement). It is NOT about merely setting rules for a group.

Boundary rules (apply consistently):
- The sentence must describe engaging/involving/collaborating with a group. Merely adopting a policy, code, or guideline FOR a group is governance, not engagement -> "not_applicable". Example: "the anti-corruption policy sets guidelines for all company people" -> not_applicable (setting rules, not engaging).
- If EVEN ONE actor beyond the transactional stakeholders is named among those engaged, classify as "broad". Example: "a board of our employees and external consultants" -> broad (external consultants make it broad).
- A trade union is an independent external organisation -> "broad", even though it represents workers.
- Employee Resource Groups (ERGs) or internal committees with no external party -> "narrow".
- Genuinely engaging "our employees" or "our workforce" (dialogue, involvement) with no external party -> "narrow".
- A general value statement that merely mentions nature, the environment, or society as a goal ("farming in harmony with nature", "good for people and nature") is NOT engagement -> "not_applicable".
- Referring to the "value chain" or "supply chain" as an abstract scope, with no specific actor engaged, is NOT engagement -> "not_applicable". But engaging named suppliers or farmers IS engagement -> "narrow", and engaging a named community, NGO or other non-transactional partner -> "broad".
- Farmers are suppliers. Engaging farmers alone -> "narrow". If the same sentence also involves their communities, an NGO or another non-transactional group (for example a child-labour programme with an NGO in farming communities) -> "broad".
- Industry coalitions, alliances, producer-responsibility organisations, and multi-company associations count as external actors -> "broad".

### 2. ORIENTATION
How does the company respond to sustainability issues?
- "efficiency": improving, optimising, monitoring, or maintaining an EXISTING process, product or system — cost/resource efficiency, incremental or gradual improvement, consolidation, audits, certification, regulatory compliance, routine management systems.
- "innovation": creating something NEW — new products, processes, business models, programmes, partnerships, technologies, or research projects. Look for verbs like develop, launch, create, establish, design, research.
- "not_applicable": the sentence does not describe a response to a sustainability issue at all (e.g. a pure governance/administrative statement, a statistic, or a description with no action).

Boundary rules (apply consistently):
- Routine administrative or HR processes (annual performance reviews, code of ethics, whistleblowing channels, tax compliance) that are not framed as a sustainability response -> "not_applicable", NOT efficiency.
- A programme described as "improving existing quality/safety processes" -> "efficiency", even if it uses digital tools.
- A programme described as "new" or "launched" or a "research project" -> "innovation".
- If a sentence only states a policy exists or a governance tool was adopted, without improving or creating anything -> "not_applicable".
- If a sentence only reports a RESULT or statistic (e.g. "absorbs 13,000 kg CO2 per year") without describing the action of creating or improving something -> "not_applicable".
- If a sentence describes an approach abstractly ("building a sustainable supply chain is about...", "we advocate for practices that...") rather than a concrete action taken -> "not_applicable".
- If a sentence mentions a past initiative only as background/precedent ("this builds on a programme launched in 2017", "activities now cover all areas") rather than describing a current action -> "not_applicable".
- Only when a concrete action is described, decide: improving/maintaining an EXISTING process (revised, rolled out, refined, optimised, monitored, audited, complied) -> "efficiency"; creating something NEW (launched, developed, created, established, piloted, new technology/AI/VR) -> "innovation".

### 3. TIME HORIZON
Measure from the report year ({year}) to the FURTHEST FUTURE point mentioned.
- "short_term": up to 3 years ahead.
- "long_term": more than 3 years ahead, OR explicit long-term language ("long-term approach", "future generations", "for the next 100 years").
- "not_applicable": no forward-looking reference.

Boundary rules (apply consistently):
- Past years and completed periods do NOT count -> not_applicable. Example: "came into operation in 2024" describes a completed action -> not_applicable.
- Vague phrases like "the future", "tomorrow", "younger generations", or "over the years" without a datable horizon -> not_applicable.
- "over the next few years" with no specific date -> short_term.
- A plan of exactly three years (e.g. "a three-year plan") counts as short_term, since the rule is "up to 3 years".

Example (report year 2023): a "2021-2025 plan" leaves only 2 years -> short_term. "by 2030" -> 7 years -> long_term.

## YOUR TASK

Decide whether the sentence says anything meaningful about ANY of the three dimensions.

If it says nothing about any dimension, respond exactly:
{"flag": false}

If it does, respond:
{"flag": true, "stakeholder": "narrow"/"broad"/"not_applicable", "orientation": "efficiency"/"innovation"/"not_applicable", "time_horizon": "short_term"/"long_term"/"not_applicable", "reason": "one short sentence", "confidence": 0-100}

At least one of the three fields must be something other than "not_applicable" for you to set flag to true.

## BE PRECISE

Only flag a sentence if it genuinely reveals something about one of the three dimensions. Do not flag purely descriptive statements, statistics, or administrative details.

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
                {"role": "system", "content": SYSTEM_PROMPT.replace("{year}", str(REPORT_YEAR))},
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

    headers = ["No", "Position", "Sentence",
               "My stakeholder", "My orientation", "My time", "Notes"]
    fill = PatternFill(start_color="2F5496", end_color="2F5496", fill_type="solid")
    font = Font(bold=True, color="FFFFFF", size=11)

    for c, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=c, value=h)
        cell.fill, cell.font = fill, font
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    for c, w in enumerate([5, 9, 75, 16, 16, 16, 28], 1):
        ws.column_dimensions[chr(64 + c)].width = w

    for i, r in enumerate(rows, start=2):
        ws.cell(row=i, column=1, value=i - 1)
        ws.cell(row=i, column=2, value=r["position"])
        c3 = ws.cell(row=i, column=3, value=r["sentence"])
        c3.alignment = Alignment(wrap_text=True, vertical='top')
        ws.row_dimensions[i].height = 50

    n = len(rows) + 1
    for col, formula in [("D", '"narrow,broad,not_applicable,exclude"'),
                         ("E", '"efficiency,innovation,not_applicable,exclude"'),
                         ("F", '"short_term,long_term,not_applicable,exclude"')]:
        dv = DataValidation(type="list", formula1=formula, allow_blank=True)
        ws.add_data_validation(dv)
        dv.add(f"{col}2:{col}{n}")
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

    headers = ["No", "Position", "Sentence",
               "Model: stakeholder", "Model: orientation", "Model: time",
               "Model reason", "Conf"]
    fill = PatternFill(start_color="C00000", end_color="C00000", fill_type="solid")
    font = Font(bold=True, color="FFFFFF", size=11)

    for c, h in enumerate(headers, 1):
        cell = ws.cell(row=1, column=c, value=h)
        cell.fill, cell.font = fill, font
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)

    for c, w in enumerate([5, 9, 58, 15, 15, 15, 42, 7], 1):
        ws.column_dimensions[chr(64 + c)].width = w

    for i, r in enumerate(rows, start=2):
        ws.cell(row=i, column=1, value=i - 1)
        ws.cell(row=i, column=2, value=r["position"])
        c3 = ws.cell(row=i, column=3, value=r["sentence"])
        c3.alignment = Alignment(wrap_text=True, vertical='top')
        ws.cell(row=i, column=4, value=r["stakeholder"])
        ws.cell(row=i, column=5, value=r["orientation"])
        ws.cell(row=i, column=6, value=r["time_horizon"])
        c7 = ws.cell(row=i, column=7, value=r["reason"])
        c7.alignment = Alignment(wrap_text=True, vertical='top')
        ws.cell(row=i, column=8, value=r["confidence"])
        ws.row_dimensions[i].height = 55

    ws.freeze_panes = "A2"

    note = wb.create_sheet("READ FIRST")
    note.append(["DO NOT OPEN THIS FILE BEFORE YOU HAVE CODED YOUR OWN FILE"])
    note.append([""])
    note.append(["Seeing the model's output before you code your own would"])
    note.append(["bias your judgement and invalidate the comparison."])
    note.append([""])
    note.append(["Row numbers match your file, so you can compare side by side."])
    note.column_dimensions['A'].width = 75
    note['A1'].font = Font(bold=True, size=13, color="C00000")

    wb.save(out_path)


def _add_guide(wb):
    from openpyxl.styles import Font, Alignment
    g = wb.create_sheet("Guide")
    guide = [
        ["CODING GUIDE", ""],
        ["", ""],
        ["STAKEHOLDER ENGAGEMENT", ""],
        ["narrow", "Only transactional primary stakeholders: own employees, shareholders/investors, customers, suppliers (including farmers)"],
        ["broad", "Also public or secondary stakeholders: communities, public bodies, NGOs, research institutes, coalitions, trade unions, vulnerable groups"],
        ["not_applicable", "Sentence does not concern stakeholder engagement"],
        ["", ""],
        ["ORIENTATION", ""],
        ["efficiency", "Optimizing existing processes, gradual improvement, compliance"],
        ["innovation", "New products, processes, business models, programmes, research"],
        ["not_applicable", "Does not describe a sustainability response"],
        ["", ""],
        ["TIME HORIZON (measured from the report year)", ""],
        ["short_term", "Up to 3 years ahead"],
        ["long_term", "More than 3 years ahead, or 'future generations', 'long-term'"],
        ["not_applicable", "No forward-looking reference; past years do not count"],
        ["", ""],
        ["TRAPS", ""],
        ["", "'2021-2025 plan' in a 2023 report = 2 years left = short_term"],
        ["", "'the future' or 'tomorrow' with no horizon = not_applicable"],
        ["", "'since 2015' = past = not_applicable"],
    ]
    for row in guide:
        g.append(row)
    g.column_dimensions['A'].width = 42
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
    print(f"DIMENSION FILTER — {COMPANY_NAME} (strategic dimensions)")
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
        elif result.get("flag"):
            flagged.append({
                "position": i,
                "sentence": s,
                "stakeholder": result.get("stakeholder", ""),
                "orientation": result.get("orientation", ""),
                "time_horizon": result.get("time_horizon", ""),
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
                f"{COMPANY_NAME.lower()}_dimensions_partial.csv",
                index=False, encoding="utf-8-sig")

        time.sleep(0.4)

    print("\n\n[3/3] Writing output...")
    my_file = f"{COMPANY_NAME.lower()}_dim_1_MY_CODING.xlsx"
    model_file = f"{COMPANY_NAME.lower()}_dim_2_MODEL_OUTPUT.xlsx"
    write_blind_file(flagged, my_file)
    write_model_file(flagged, model_file)
    pd.DataFrame(flagged).to_csv(
        f"{COMPANY_NAME.lower()}_dimensions.csv", index=False, encoding="utf-8-sig")

    print("\n" + "=" * 65)
    print("DONE")
    print("=" * 65)
    print(f"  Sentences screened : {len(sentences)}")
    print(f"  Flagged            : {len(flagged)} ({len(flagged)/len(sentences)*100:.1f}%)")
    print(f"  Errors             : {errors}")

    print(f"\n  (Model output is in file 2, not shown here.)")

    print(f"\n  Two files created:")
    print(f"    1. {my_file}")
    print(f"       -> Code this one FIRST, without opening the other.")
    print(f"    2. {model_file}")
    print(f"       -> Open only AFTER you finish. Row numbers match.")


if __name__ == "__main__":
    main()
