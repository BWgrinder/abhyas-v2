# ABHYAS — Your Exams. Decoded.

A Streamlit beta for syllabus-led exam preparation.

## Features
- Board, grade, subject and assessment selection.
- Paste an examination portion and upload multiple PDF, DOCX or TXT files.
- Extract question-like content from text-based documents.
- Compare source questions using a transparent lexical similarity signal.
- Topic priority index expressed as a relative evidence percentage (not exam probability).
- Optional AI-generated practice questions and curriculum research using the OpenAI Responses API with web search.
- Downloadable analysis and practice reports.

## Run locally

```bash
pip install -r requirements.txt
streamlit run app.py
```

## Enable AI generation and web research

Add an `OPENAI_API_KEY` secret to Streamlit Community Cloud. Keep the key out of GitHub and never paste it into source code. The app uses the Responses API and the built-in web search tool. API usage may incur charges. A parent/guardian should manage any API account and billing for a developer under 18.

Example Streamlit secret (do not commit a real key):

```toml
OPENAI_API_KEY = "your-api-key-here"
```

## Current beta limitations
- PDF extraction requires selectable text; scanned PDFs need OCR.
- Question segmentation and similarity are heuristic and should be reviewed.
- Priority percentages compare evidence in the supplied material. They are not probabilities that a topic will appear in an exam.
- Curriculum research and AI question generation are disabled until an API key is configured.
- AI-generated questions must be checked against the teacher's exact portion and official board resources.
- This version does not save uploaded student documents to an account.
