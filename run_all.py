"""
Runs both screening scripts on every PDF in the reports/ folder.
Keep this file next to filter_tensions.py and filter_dimensions.py.
File names (without .pdf) are used as company names, e.g. reports/Company04.pdf.
If the run stops, start it again: finished reports are skipped.
"""
import os
import glob
import time
import traceback
from openai import OpenAI

OPENAI_API_KEY = os.environ.get("OPENAI_API_KEY")
REPORTS_FOLDER = "reports"
RESULTS_FOLDER = "results"
RUN_FRAMING = True
RUN_DIMENSIONS = True

import filter_tensions as ft
import filter_dimensions as fd


def make_client():
    return OpenAI(api_key=OPENAI_API_KEY, timeout=60.0, max_retries=5)


def run_script(module, pdf_path, company, done_file):
    if os.path.exists(done_file):
        print(f"   - already done, skipping ({os.path.basename(done_file)})")
        return "skipped"
    module.client = make_client()
    module.INPUT_PATH = pdf_path
    module.COMPANY_NAME = company
    module.PREVIEW_ONLY = False
    module.main()
    return "done" if os.path.exists(done_file) else "no output"


def main():
    base = os.path.dirname(os.path.abspath(__file__))
    reports_dir = os.path.join(base, REPORTS_FOLDER)
    results_dir = os.path.join(base, RESULTS_FOLDER)
    os.makedirs(results_dir, exist_ok=True)

    pdfs = sorted(glob.glob(os.path.join(reports_dir, "*.pdf")))
    if not pdfs:
        print(f"No PDF files found in {reports_dir}")
        return

    print(f"Found {len(pdfs)} reports in '{REPORTS_FOLDER}'")
    os.chdir(results_dir)
    summary = []
    start_all = time.time()

    for n, pdf in enumerate(pdfs, 1):
        company = os.path.splitext(os.path.basename(pdf))[0]
        print(f"\n\n##### [{n}/{len(pdfs)}] {company} #####")
        for flag, module, label, done_file in [
            (RUN_FRAMING, ft, "framing", f"{company.lower()}_flagged.csv"),
            (RUN_DIMENSIONS, fd, "dimensions", f"{company.lower()}_dimensions.csv"),
        ]:
            if not flag:
                continue
            print(f"\n>>> {company}: {label}")
            try:
                status = run_script(module, pdf, company, done_file)
            except Exception as e:
                status = f"ERROR: {e}"
                traceback.print_exc()
            summary.append((company, label, status))

    print(f"\n\nFINISHED in {(time.time() - start_all) / 3600:.1f} hours. Output: {results_dir}")
    for company, label, status in summary:
        print(f"  {company:15} {label:11} {status}")


if __name__ == "__main__":
    main()
