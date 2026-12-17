# Legal Research Intelligence — Streamlit edition

A Python/Streamlit application for source-led Indian legal research. Uses Gemini with Google Search grounding. It is designed to avoid simulated legal results and to disclose when source retrieval is incomplete.

## Deploy to Streamlit Community Cloud

1. Create a **new public GitHub repository** named `legal-research-intelligence` (or choose private if your Streamlit plan supports it).
2. Upload all files and folders from this project ZIP to the repository root. Include `.streamlit/config.toml`.
3. Visit https://share.streamlit.io/ and sign in with GitHub.
4. Choose **Create app**, select the repository, branch `main`, and main file path `app.py`.
5. In the app's **Advanced settings / Secrets**, add:

```toml
GEMINI_API_KEY = "YOUR_NEW_GEMINI_API_KEY"
GEMINI_MODEL = "gemini-2.5-flash"
```

6. Deploy. Never put API keys in `app.py`, README, or a committed `.env` file.

## Local run

```bash
python -m venv .venv
# Windows: .venv\\Scripts\\activate
# macOS/Linux: source .venv/bin/activate
pip install -r requirements.txt
```

Set `GEMINI_API_KEY` in your environment, then:

```bash
streamlit run app.py
```

## Current implementation and limitations

- Free-form legal proposition and full requested Indian court jurisdiction selector.
- Jurisdiction scope and recent-case preference.
- Gemini live Google Search grounding, with grounding source URLs displayed separately.
- Report sections requested in the brief are prompted in the generated memorandum.
- DOCX and PDF exports.
- Follow-up research UI.
- No mock cases or pre-populated legal authorities.
- No Firebase authentication or persistent cloud report history in this build. Community Cloud apps are publicly accessible by URL unless access controls are separately configured; do not submit confidential client material.
- Google Search grounding is not a legal database and does not guarantee comprehensive retrieval, official-source validation, pinpoint paragraph accuracy or subsequent-treatment research. The generated memo and case citations must be independently checked against primary sources.
- Paid SCC Online/Manupatra access is not included.
