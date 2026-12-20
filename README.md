# ABHYAS V2 — Your Exams. Decoded.

A first beta for turning a student's supplied syllabus and school material into a revision overview.

## Features in this beta
- Board, grade, subject and exam metadata (board-neutral workflow)
- Paste an examination portion
- Upload multiple text-based PDF, DOCX and TXT files
- Extract numbered questions using transparent heuristics
- Match supplied chapter/topic headings to extracted questions
- Show evidence-based topic priority labels
- Identify possible text-similar questions
- Generate starter practice prompts from detected topics
- Download a plain-text analysis summary

## Important limitations
- This is a beta, not a reliable exam prediction system.
- It does not contain a verified curriculum database for every board, grade and subject.
- Topic priority is based on matching supplied material, not exam probability.
- Scanned/image-only PDFs are not OCR processed.
- Question extraction and similarity matching are heuristic and require testing against real papers.
- No AI API is connected in this version; generated prompts are templates, not model-generated board-specific questions.
- Uploaded documents are processed in the current Streamlit session and are not intentionally saved to a student account by this app.

## Run locally
```bash
pip install -r requirements.txt
streamlit run app.py
```

## Deploy on Streamlit Community Cloud
1. Push `app.py`, `requirements.txt` and `README.md` to the root of a GitHub repository.
2. In Streamlit Community Cloud, create an app from that repository.
3. Set the branch to `main` and main file path to `app.py`.

Do not commit API keys, passwords, private student documents or credentials.
