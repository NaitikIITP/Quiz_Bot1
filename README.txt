# Slide-to-Quiz Bot (No API Key)

## Run locally
1. Install Python 3.10 or newer.
2. Open a terminal in this folder.
3. Install dependencies:
   `py -m pip install -r requirements.txt`
4. Start the app:
   `py -m streamlit run app.py`

No OpenAI account or API key is required.

## Quiz interface updates
- Quiz opens in a separate screen after clicking **Start Quiz**.
- Only one question is shown at a time.
- Submit an answer to see correctness, the correct answer, and explanation.
- Click **Next Question** to continue.
- A score and answer review appear at the end.
- Question cards use different layouts based on question type and wording.
- PYQ PDFs are analysed for question blocks, common formats (numerical, assertion–reason, multiple statements, code/output, application, comparison, definition), and complexity signals.
- The generator uses detected PYQ patterns to shape new question stems and offers a **Match PYQ level** difficulty setting.
- Each generated question shows its pattern label and source location.

## Inputs
- Text-based PDF files
- PowerPoint `.pptx` files
- Optional PYQ PDFs

Scanned PDFs need OCR before upload. Older `.ppt` files should be converted to `.pptx`.

## Important limitation
This is a rule-based generator, not a generative AI model. PYQ analysis is heuristic: it detects visible question numbering, wording patterns, and complexity indicators; it does not understand every exam convention or guarantee an exact difficulty match. Questions and answers are built from readable lecture text. It will not fabricate numerical solutions, code-output reasoning, diagram interpretation, or assertion–reason logic when the required facts are absent from the lecture text. Scanned PDFs need OCR before upload.
