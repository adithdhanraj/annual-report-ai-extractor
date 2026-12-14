# Stage 1: AI disclosure extractor
# Reads annual report PDFs and finds sentences that mention AI.
# Rule-based only: keyword and regex matching. No AI is used to judge the text.

from pathlib import Path
import pymupdf
import re
import random
from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
import matplotlib
matplotlib.use("Agg")  # draw to a file, no window needed
import matplotlib.pyplot as plt

# ---------- Settings (must match the Coding Manual) ----------

# AI terms. A sentence with one of these counts as an AI mention.
KEYWORDS = [
    "artificial intelligence",
    "machine learning",
    "generative AI",
    "Gen AI",
    "GenAI",
    "large language models?",
    "LLMs?",
    "deep learning",
    "neural networks?",
    "natural language processing",
    "computer vision",
]

# Contextual terms. NOT counted as AI. Flagged for manual review only.
CONTEXT_TERMS = [
    "robotic process automation",
    "intelligent automation",
    "automation",
    "RPA",
    "algorithms?",
    "predictive analytics",
    "advanced analytics",
    "data analytics",
    "digital transformation",
    "cloud computing",
    "chatbots?",
]

# "AI" on its own: whole word, capitals only
AI_PATTERN = re.compile(r"\bAI\b")

# Known false positives: "AI" in names that are not artificial intelligence.
# Add to this list as you find them. Record each one in the Coding Manual.
EXCLUDE = [
    "AI Special PFI SPV",
]

# Other AI terms: whole words, any capitals
OTHER_PATTERN = re.compile(r"\b(" + "|".join(KEYWORDS) + r")\b", re.IGNORECASE)

# Contextual terms: whole words, any capitals
CONTEXT_PATTERN = re.compile(r"\b(" + "|".join(CONTEXT_TERMS) + r")\b", re.IGNORECASE)

# ---------- Helper commands ----------

def find_keywords(sentence):
    for phrase in EXCLUDE:
        sentence = sentence.replace(phrase, "")
    found = []
    if AI_PATTERN.search(sentence):
        found.append("AI")
    for match in OTHER_PATTERN.findall(sentence):
        found.append(match.lower())
    return found

def find_context_terms(sentence):
    return [match.lower() for match in CONTEXT_PATTERN.findall(sentence)]

def split_sentences(text):
    text = text.replace("\n", " ")
    text = re.sub(r"\s+", " ", text)
    return re.split(r"(?<=[.!?])\s+", text)

def scan_pdf(pdf_path):
    rows = []
    doc = pymupdf.open(pdf_path)
    for page_number, page in enumerate(doc, start=1):
        sentences = split_sentences(page.get_text())
        for i, sentence in enumerate(sentences):
            ai_terms = find_keywords(sentence)
            context_terms = find_context_terms(sentence)
            if ai_terms or context_terms:
                before = sentences[i - 1] if i > 0 else ""
                after = sentences[i + 1] if i + 1 < len(sentences) else ""
                rows.append({
                    "type": "AI" if ai_terms else "Contextual",
                    "check": "Yes" if (ai_terms == ["AI"] or len(sentence) > 600) else "",
                    "page": page_number,
                    "ai_terms": ", ".join(ai_terms),
                    "context_terms": ", ".join(context_terms),
                    "sentence": sentence.strip(),
                    "context": (before + " " + sentence + " " + after).strip(),
                })
    return rows

def clean(value):
    if isinstance(value, str):
        return ILLEGAL_CHARACTERS_RE.sub("", value)
    return value

# ---------- Run it ----------

all_rows = []
summary = []  # one line per report

for pdf_path in sorted(Path("reports").glob("*.pdf")):
    firm, year = pdf_path.stem.rsplit("_", 1)
    firm = firm.replace("_", " ")
    print("Reading", firm, year, "...")
    rows = scan_pdf(pdf_path)
    for row in rows:
        row["firm"] = firm
        row["year"] = int(year)
    all_rows.extend(rows)
    ai_count = sum(1 for row in rows if row["type"] == "AI")
    context_count = len(rows) - ai_count
    print("  AI sentences:", ai_count, "| Contextual only:", context_count)
    with pymupdf.open(pdf_path) as doc:
        pages = doc.page_count
    summary.append([firm, int(year), pages, ai_count, round(ai_count / pages * 100, 2)])

# ---------- Save to Excel ----------

wb = Workbook()
ws = wb.active
ws.title = "Sentences"

columns = ["firm", "year", "page", "type", "check", "ai_terms", "context_terms", "sentence", "context"]
ws.append(columns)

for row in all_rows:
    ws.append([clean(row[c]) for c in columns])

# Random sample of AI rows for a manual accuracy check
random.seed(42)
ai_rows = [row for row in all_rows if row["type"] == "AI"]
sample = random.sample(ai_rows, min(20, len(ai_rows)))

ws2 = wb.create_sheet("Accuracy check")
ws2.append(["firm", "year", "page", "ai_terms", "sentence", "genuine AI? (Y/N)"])
for row in sample:
    ws2.append([clean(row[c]) for c in ["firm", "year", "page", "ai_terms", "sentence"]] + [""])

ws3 = wb.create_sheet("Summary")
ws3.append(["firm", "year", "pages", "AI sentences", "AI sentences per 100 pages"])
for line in summary:
    ws3.append(line)

out_path = Path("output") / "AI_Analysis_Output.xlsx"
out_path.parent.mkdir(exist_ok=True)
wb.save(out_path)
print("Saved", len(all_rows), "rows to", out_path)

# ---------- Chart: average across reports for each year ----------

if summary:
    years = sorted({line[1] for line in summary})
    averages = []
    labels = []
    for y in years:
        values = [line[4] for line in summary if line[1] == y]
        averages.append(sum(values) / len(values))
        labels.append(f"{y}\n(n={len(values)})")  # n = number of reports

    plt.figure(figsize=(8, 5))
    plt.bar(labels, averages)
    plt.title("AI mentions in annual reports")
    plt.ylabel("Average AI sentences per 100 pages")
    plt.tight_layout()
    chart_path = out_path.parent / "ai_by_year.png"
    plt.savefig(chart_path, dpi=200)
    print("Saved chart to", chart_path)
