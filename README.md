# Business case and paradoxical framing of sustainability

Code for my master's thesis at the University of Milano-Bicocca: an LLM-based analysis of sustainability tensions and strategic responses in corporate reports.

## Research question
How do firms' framings of sustainability tensions relate to their strategic responses in terms of stakeholder engagement, strategic orientation, and time horizon?

## Scripts
- `filter_tensions.py` screens each sentence for framing (business case or paradoxical).
- `filter_dimensions.py` screens each sentence for stakeholder engagement, strategic orientation and time horizon.
- `run_all.py` runs both scripts on all PDF reports in a folder.

The model is set in each script (`MODEL = "gpt-5.6-terra"`). For each report, the scripts create one file for manual coding and a separate file with the model's labels, so the manual coding is not influenced by the model.

## How to run
1. `pip install -r requirements.txt`
2. Set the environment variable `OPENAI_API_KEY`.
3. Put the PDF reports in a folder called `reports/`.
4. `python run_all.py`

API calls cost money. Sentences from the reports are sent to OpenAI.

## Limitations
- Manual coding covers only the sentences the model flagged, so it does not show what the model missed.
- The report year is fixed by `REPORT_YEAR` (2023). Change it for reports from other years.
- Sentences with API errors are counted but not saved.

## Data
The reports and results are not included. A company name inside one prompt example was replaced with a general word in this public version.
