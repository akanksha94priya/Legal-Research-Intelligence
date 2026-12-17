import os
import re
import io
import json
import time
import urllib.request
import urllib.error
from urllib.parse import quote_plus
from datetime import datetime

import streamlit as st
from docx import Document
from docx.shared import Inches
from reportlab.lib.pagesizes import A4
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.units import mm

st.set_page_config(
    page_title="Legal Research Intelligence",
    page_icon="⚖️",
    layout="wide",
    initial_sidebar_state="collapsed",
)

COURTS = [
    "India - All Courts and Tribunals", "Supreme Court of India",
    "Delhi High Court", "Bombay High Court", "Calcutta High Court",
    "Madras High Court", "Karnataka High Court", "Allahabad High Court",
    "Patna High Court", "Punjab and Haryana High Court",
    "Rajasthan High Court", "Gujarat High Court", "Kerala High Court",
    "Madhya Pradesh High Court", "Telangana High Court",
    "Andhra Pradesh High Court", "Orissa High Court", "Jharkhand High Court",
    "Chhattisgarh High Court", "Uttarakhand High Court",
    "Himachal Pradesh High Court",
    "Jammu and Kashmir and Ladakh High Court", "Sikkim High Court",
    "Manipur High Court", "Meghalaya High Court", "Tripura High Court",
    "Gauhati High Court", "Other - Enter jurisdiction manually",
]

st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=DM+Sans:wght@400;500;600;700&family=Playfair+Display:wght@500;600;700&display=swap');
:root{--ink:#17283e;--gold:#a78a55}
html,body,[class*="css"]{font-family:'DM Sans',sans-serif;color:var(--ink)}
.stApp{background:#f5f7fa}.block-container{max-width:1120px;padding-top:1.2rem;padding-bottom:4rem}
header[data-testid="stHeader"]{background:#101d32}
.topline{background:#101d32;color:white;padding:16px 24px;border-radius:10px;display:flex;align-items:center;gap:14px;margin-bottom:30px}
.brandmark{border:1px solid #bda875;color:#d8c69b;border-radius:9px;padding:9px 11px;font-size:22px}
.brandtitle{font-weight:700;letter-spacing:1.2px;font-size:14px}.brandtitle span{color:#d8c69b}
.brandsub{font-size:9px;letter-spacing:2px;color:#aab6c5;margin-top:3px}
.hero{text-align:center;padding:22px 0 25px}.eyebrow{color:#9a8051;font-size:10px;font-weight:700;letter-spacing:2px}
.hero h1{font-family:'Playfair Display',serif;font-size:44px;line-height:1.15;color:#17283e;margin:15px 0 10px}
.hero h1 em{font-style:normal;color:#9a8051}.hero p{font-size:14px;color:#788598}
.panel{background:white;border:1px solid #e1e6ed;border-radius:12px;padding:27px 30px;box-shadow:0 12px 35px #172b450b}
.stTextArea textarea{border-radius:8px}.stButton>button{border-radius:7px;font-weight:700;min-height:43px}
.stButton>button[kind="primary"]{background:#17283e;border-color:#17283e}
.sectionhead{font-size:15px;font-weight:700;margin:7px 0 4px}
.hint{font-size:11px;color:#8793a3;margin-bottom:14px}
.note{font-size:10px;color:#8491a0;text-align:center;margin-top:10px}
.resulthead{font-family:'Playfair Display',serif;font-size:29px;margin:0}
.coverage{background:#fff8e9;border:1px solid #eadfca;border-radius:8px;padding:13px 15px;color:#715d3b;font-size:11px;margin:14px 0}
footer{border-top:1px solid #e0e5eb;text-align:center;padding:20px;color:#8994a2;font-size:10px;margin-top:35px}
@media(max-width:700px){.hero h1{font-size:34px}.panel{padding:18px}.block-container{padding-left:14px;padding-right:14px}}
</style>
""", unsafe_allow_html=True)

st.markdown("""
<div class='topline'><div class='brandmark'>⚖</div><div>
<div class='brandtitle'>LEGAL RESEARCH <span>INTELLIGENCE</span></div>
<div class='brandsub'>INDIAN LAW · PRELIMINARY AI RESEARCH</div></div></div>
<div class='hero'><div class='eyebrow'>LEGAL RESEARCH WORKSPACE</div>
<h1>From legal proposition to<br><em>structured legal analysis.</em></h1>
<p>Explore Indian judgments and prepare detailed preliminary legal memoranda.</p></div>
""", unsafe_allow_html=True)

SYSTEM = """You are Legal Research Intelligence, a careful Indian-law research assistant.
You must distinguish supplied source material, general legal knowledge, and inference.
Never invent case names, citations, neutral citations, courts, benches, dates, judges,
paragraph numbers, quotations, statutory sections, amendments, commencement dates,
URLs, or later treatment. Never claim that a case is good law, current, binding, or
overruled unless the supplied material actually establishes that. Do not imply that
you searched IndianKanoon or read a judgment unless its text was supplied in this
conversation. A search URL is not a retrieved judgment.

If the user supplies judgment links without judgment text, treat them as research
leads only. Do not infer the judgment's holding from its title or URL. If judgment
text is supplied, analyse only what the supplied text supports and state if it is
partial. Identify missing facts and give conditional analysis. Distinguish ratio,
obiter, submissions, factual findings and relief. Explain binding versus persuasive
precedent accurately. Do not manufacture supporting and contrary authorities merely
to fill sections. If no reliable authority is available, say so plainly.

For Indian criminal matters, carefully distinguish CrPC/IPC/Evidence Act from
BNSS/BNS/BSA based on dates and applicable savings/transitional provisions. For
every legal topic, identify the relevant statutory regime and its temporal
applicability before giving section numbers. Do not provide universal limitation
periods. Do not give definitive advice where facts or primary sources are missing.

This is preliminary legal research information, not legal advice. The output must
not present unverified model recollection as verified legal research."""

PROMPT_TEMPLATE = """Prepare a DETAILED PRELIMINARY INDIAN-LAW RESEARCH MEMORANDUM.
Research date: {date}

LEGAL QUESTION / PROPOSITION:
{proposition}

JURISDICTION / COURT PRIORITY:
{jurisdiction}

PRECEDENT COVERAGE:
{scope}

RECENCY PREFERENCE:
{recency}

INDIANKANOON SEARCH LINK (generated for the question; not itself a search result):
{search_url}

USER-SUPPLIED JUDGMENT LINKS:
{judgment_links}

USER-SUPPLIED JUDGMENT TEXT / EXTRACTS:
{judgment_text}

RESEARCH INSTRUCTIONS:
1. Address the actual question, whatever its legal subject. Do not restrict the research
   to any predefined list of cases or legal topics.
2. Classify the legal relationship, legal regime, relevant dates, forum and jurisdiction.
3. Identify material facts supplied, assumptions made, and missing facts that may change
   the legal outcome.
4. Identify precise legal issues and analyse each separately.
5. Explain the applicable statutory framework. If exact current wording, section,
   amendment, commencement or applicability cannot be established, flag it for checking.
6. Analyse each supplied judgment only to the extent its supplied text supports.
   If only a link is supplied, mark it "link supplied; judgment text not reviewed".
7. Do not claim to have searched IndianKanoon. The app only generated a dynamic search
   link; the user must open it and provide selected judgment text unless an authorised
   automated retrieval integration is separately configured.
8. For authorities recalled from general model knowledge, mark each one:
   "MODEL-KNOWLEDGE LEAD — NOT INDEPENDENTLY VERIFIED". Do not invent citations or
   paragraph references. If uncertain, omit the authority.
9. Analyse supporting, contrary and distinguishable authorities where reliable
   material is available. If none is available, explain that the section cannot be
   completed from the supplied sources rather than inventing cases.
10. Explain court hierarchy, binding/persuasive status, ratio, obiter, material facts,
    holding and relief only where supported.
11. Discuss forum, maintainability, remedies, interim relief, limitation and procedure
    only with a stated legal basis and relevant caveats.
12. Include a practical research checklist identifying the primary documents and
    additional facts needed to verify the analysis.

OUTPUT FORMAT — preserve this detailed structure:
# LEGAL RESEARCH MEMORANDUM
## 1. Research Scope, Method and Limitations
## 2. Executive Summary
## 3. Legal Question and Short Answer
## 4. Material Facts, Assumptions and Missing Information
## 5. Issues for Determination
## 6. Applicable Statutory and Regulatory Framework
## 7. Detailed Legal Analysis — Issue by Issue
## 8. Relevant Case Law — Overview and Verification Status
## 9. Detailed Case Briefs
## 10. Supporting Judgments
## 11. Contrary Judgments and Limits
## 12. Distinguishable Judgments
## 13. Landmark and Controlling Authorities
## 14. Jurisdiction, Forum and Maintainability
## 15. Available Remedies and Interim Relief
## 16. Limitation and Procedural Requirements
## 17. Practical Legal Strategy and Risks
## 18. Research Gaps and Further Documents Required
## 19. Research Sources and Verification Register
## 20. Provisional Conclusion

At the beginning, clearly state whether actual judgment text was supplied.
At the end, include a verification register separating:
(A) supplied text reviewed;
(B) links supplied but text not reviewed;
(C) model-knowledge leads not independently verified;
(D) statutes and propositions requiring official-source checking.
Do not describe the result as exhaustive or verified unless the materials support it.
"""

def make_docx(title, body):
    doc = Document()
    sec = doc.sections[0]
    sec.top_margin = Inches(.65)
    sec.bottom_margin = Inches(.65)
    doc.add_heading(title, 0)
    doc.add_paragraph(f"Generated: {datetime.now().strftime('%d %B %Y, %H:%M')} IST")
    for line in body.splitlines():
        s = line.strip()
        if not s:
            continue
        if s.startswith("# "):
            doc.add_heading(s[2:], 0)
        elif s.startswith("## "):
            doc.add_heading(s[3:], 1)
        elif s.startswith("### "):
            doc.add_heading(s[4:], 2)
        elif s.startswith(("- ", "* ")):
            doc.add_paragraph(s[2:], style="List Bullet")
        else:
            doc.add_paragraph(re.sub(r"\[([^\]]+)\]\([^)]+\)", r"\1", s))
    out = io.BytesIO()
    doc.save(out)
    return out.getvalue()

def make_pdf(title, body):
    out = io.BytesIO()
    styles = getSampleStyleSheet()
    styles.add(ParagraphStyle(
        name="MemoTitle", parent=styles["Title"], fontName="Helvetica-Bold",
        fontSize=18, textColor=colors.HexColor("#17283e"), spaceAfter=12
    ))
    styles.add(ParagraphStyle(
        name="MemoH2", parent=styles["Heading2"], fontSize=11,
        textColor=colors.HexColor("#8e7448"), spaceBefore=9, spaceAfter=4
    ))
    styles.add(ParagraphStyle(
        name="MemoBody", parent=styles["BodyText"], fontSize=8.5,
        leading=12, spaceAfter=5
    ))
    story = [
        Paragraph(title, styles["MemoTitle"]),
        Paragraph(f"Generated: {datetime.now().strftime('%d %B %Y, %H:%M')} IST",
                  styles["MemoBody"]),
        Spacer(1, 7),
    ]
    for line in body.splitlines():
        s = line.strip()
        if not s:
            continue
        if s.startswith("# "):
            story.append(Paragraph(s[2:], styles["Heading1"]))
        elif s.startswith("## "):
            story.append(Paragraph(s[3:], styles["MemoH2"]))
        elif s.startswith("### "):
            story.append(Paragraph(s[4:], styles["Heading3"]))
        elif s.startswith(("- ", "* ")):
            story.append(Paragraph("• " + s[2:], styles["MemoBody"]))
        else:
            s = re.sub(r"\*\*(.*?)\*\*", r"<b>\1</b>", s)
            s = s.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")
            story.append(Paragraph(s, styles["MemoBody"]))
    SimpleDocTemplate(
        out, pagesize=A4, rightMargin=17*mm, leftMargin=17*mm,
        topMargin=16*mm, bottomMargin=16*mm
    ).build(story)
    return out.getvalue()

with st.container():
    st.markdown('<div class="panel">', unsafe_allow_html=True)
    st.markdown(
        '<div class="sectionhead">01 &nbsp; Legal proposition</div>'
        '<div class="hint">Enter any Indian-law question or factual issue. No fixed subject or case list.</div>',
        unsafe_allow_html=True
    )
    proposition = st.text_area(
        "Legal proposition", height=135,
        placeholder="Example: What are the grounds for quashing an FIR? / What remedies are available for breach of contract?",
        label_visibility="collapsed", key="proposition"
    )
    st.markdown(
        '<div class="sectionhead" style="margin-top:18px">02 &nbsp; Select jurisdiction</div>'
        '<div class="hint">Choose the court whose law and precedents should be prioritised.</div>',
        unsafe_allow_html=True
    )
    c1, c2 = st.columns(2)
    with c1:
        jurisdiction = st.selectbox("Jurisdiction", COURTS, index=0, label_visibility="collapsed")
    with c2:
        manual = st.text_input("Other jurisdiction", placeholder="Enter jurisdiction manually") if jurisdiction.startswith("Other") else ""

    with st.expander("Research preferences (optional)"):
        scope = st.selectbox("Precedent coverage", [
            "Selected jurisdiction + Supreme Court of India judgments",
            "Only judgments of selected court",
            "Selected court + relevant judgments from other High Courts",
            "All relevant Indian judicial precedents",
        ])
        recency = st.selectbox("Prioritise recent judgments", [
            "Any date", "Last 1 year", "Last 3 years", "Last 5 years"
        ])

    st.markdown(
        '<div class="sectionhead" style="margin-top:18px">03 &nbsp; IndianKanoon judgments (optional)</div>'
        '<div class="hint">After opening the dynamic search below, paste useful judgment links and, preferably, the judgment text or relevant extracts here.</div>',
        unsafe_allow_html=True
    )
    judgment_links = st.text_area(
        "Judgment links", height=85,
        placeholder="Paste one or more IndianKanoon judgment URLs, one per line."
    )
    judgment_text = st.text_area(
        "Judgment text or extracts", height=180,
        placeholder="Paste the full judgment text or relevant passages. You may include more than one judgment; separate them with the case title or URL."
    )
    run = st.button(
        "⚖  GENERATE DETAILED LEGAL MEMORANDUM",
        type="primary", use_container_width=True,
        disabled=(len(proposition.strip()) < 8 or
                  (jurisdiction.startswith("Other") and not manual.strip()))
    )
    st.markdown(
        '<div class="note">Uses OpenRouter free-model routing. The app creates an IndianKanoon search link; it does not scrape or automatically retrieve judgment pages. Do not submit confidential client information.</div></div>',
        unsafe_allow_html=True
    )

if proposition.strip():
    dynamic_search_url = (
        "https://indiankanoon.org/search/?formInput=" + quote_plus(proposition.strip())
    )
    st.markdown("### Search this question on IndianKanoon")
    st.link_button("Open dynamic IndianKanoon search", dynamic_search_url)
    st.caption("This search is generated from your current question. It is not a search performed or verified by this app.")

if run:
    api_key = st.secrets.get("OPENROUTER_API_KEY", os.getenv("OPENROUTER_API_KEY", ""))
    if not api_key:
        st.error("Research engine is not configured. Add OPENROUTER_API_KEY in Streamlit Secrets.")
    else:
        effective_jurisdiction = manual.strip() if jurisdiction.startswith("Other") else jurisdiction
        search_url = (
            "https://indiankanoon.org/search/?formInput=" + quote_plus(proposition.strip())
        )
        prompt = PROMPT_TEMPLATE.format(
            date=datetime.now().strftime("%Y-%m-%d"),
            proposition=proposition.strip(),
            jurisdiction=effective_jurisdiction,
            scope=scope,
            recency=recency,
            search_url=search_url,
            judgment_links=judgment_links.strip() or "None supplied.",
            judgment_text=judgment_text.strip() or "No judgment text supplied.",
        )
        try:
            with st.status("Preparing detailed preliminary memorandum", expanded=True) as status:
                st.write("Sending the question and any supplied judgment material to OpenRouter's free-model router.")
                st.write("No automatic IndianKanoon page retrieval is being performed.")
                payload = {
                    "model": "openrouter/free",
                    "messages": [
                        {"role": "system", "content": SYSTEM},
                        {"role": "user", "content": prompt},
                    ],
                    "temperature": 0,
                    "max_tokens": 12000,
                }
                request = urllib.request.Request(
                    "https://openrouter.ai/api/v1/chat/completions",
                    data=json.dumps(payload).encode("utf-8"),
                    headers={
                        "Authorization": f"Bearer {api_key}",
                        "Content-Type": "application/json",
                        "HTTP-Referer": "https://legal-research-intelligence.streamlit.app",
                        "X-Title": "Legal Research Intelligence",
                    },
                    method="POST",
                )
                response_data = None
                last_error = None
                for attempt in range(3):
                    try:
                        with urllib.request.urlopen(request, timeout=180) as response:
                            response_data = json.loads(response.read().decode("utf-8"))
                        break
                    except urllib.error.HTTPError as exc:
                        error_body = exc.read().decode("utf-8", errors="replace")
                        last_error = f"HTTP {exc.code}: {error_body[:1000]}"
                        if exc.code == 429:
                            raise RuntimeError(
                                "OpenRouter free-model rate limit reached. Wait and retry; no paid model will be used."
                            ) from exc
                        if exc.code in (401, 403):
                            raise RuntimeError(
                                "OpenRouter authentication or permission failed. Check OPENROUTER_API_KEY in Streamlit Secrets."
                            ) from exc
                        if exc.code in (400, 404):
                            raise RuntimeError(f"OpenRouter rejected the request: {last_error}") from exc
                        if exc.code in (500, 502, 503, 504) and attempt < 2:
                            time.sleep(2 ** attempt)
                            continue
                        raise RuntimeError(f"OpenRouter request failed: {last_error}") from exc
                    except (urllib.error.URLError, TimeoutError) as exc:
                        last_error = str(exc)
                        if attempt < 2:
                            time.sleep(2 ** attempt)
                            continue
                        raise RuntimeError(f"Could not reach OpenRouter: {last_error}") from exc

                if response_data is None:
                    raise RuntimeError(f"No response received. Last error: {last_error}")
                choices = response_data.get("choices") or []
                if not choices:
                    raise RuntimeError(f"OpenRouter returned no answer: {json.dumps(response_data)[:1000]}")
                answer = choices[0].get("message", {}).get("content", "")
                if isinstance(answer, list):
                    answer = "\n".join(
                        part.get("text", "") for part in answer if isinstance(part, dict)
                    )
                if not str(answer).strip():
                    raise RuntimeError("The selected free model returned an empty response.")
                used_model = response_data.get("model", "openrouter/free")
                status.update(
                    label=f"Memorandum generated ({used_model})",
                    state="complete", expanded=False
                )

            st.session_state["lri_answer"] = str(answer)
            st.session_state["lri_model"] = used_model
            st.session_state["lri_proposition"] = proposition.strip()
            st.session_state["lri_jurisdiction"] = effective_jurisdiction
            st.session_state["lri_research_date"] = datetime.now().strftime("%d %B %Y")
            st.session_state["lri_search_url"] = search_url
            st.session_state["lri_judgment_links"] = judgment_links.strip()
        except Exception as exc:
            st.error("The preliminary memorandum could not be generated.")
            st.code(str(exc))

if "lri_answer" in st.session_state:
    answer = st.session_state["lri_answer"]
    st.markdown("---")
    st.markdown(
        "<div class='eyebrow'>DETAILED RESEARCH MEMORANDUM · {}</div>"
        "<h2 class='resulthead'>Research findings</h2><div>{}</div>".format(
            st.session_state.get("lri_research_date", ""),
            st.session_state.get("lri_jurisdiction", "")
        ),
        unsafe_allow_html=True
    )
    st.markdown(
        "<div class='coverage'><b>RESEARCH STATUS:</b> The app generates a dynamic "
        "IndianKanoon search link but does not automatically retrieve or verify its pages. "
        "Only judgment text pasted into the research form is treated as supplied source material. "
        "Model-recalled authorities remain unverified leads.</div>",
        unsafe_allow_html=True
    )
    tab1, tab2, tab3 = st.tabs([
        "Research memorandum", "IndianKanoon & source links", "Follow-up research"
    ])
    with tab1:
        st.markdown(answer)
        st.download_button(
            "⬇ Download Word memorandum",
            data=make_docx("LEGAL RESEARCH MEMORANDUM", answer),
            file_name="legal-research-memorandum.docx",
            mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        )
        st.download_button(
            "⬇ Download PDF memorandum",
            data=make_pdf("LEGAL RESEARCH MEMORANDUM", answer),
            file_name="legal-research-memorandum.pdf",
            mime="application/pdf"
        )
    with tab2:
        st.markdown("### Dynamic IndianKanoon search")
        st.link_button(
            "Open IndianKanoon search for this question",
            st.session_state.get("lri_search_url", "https://indiankanoon.org/")
        )
        st.markdown("### Judgment links supplied")
        supplied_links = st.session_state.get("lri_judgment_links", "")
        if supplied_links:
            for item in supplied_links.splitlines():
                item = item.strip()
                if item.startswith("https://indiankanoon.org/") or item.startswith("http://indiankanoon.org/"):
                    st.markdown(f"- [{item}]({item})")
                elif item:
                    st.write(item)
        else:
            st.info("No judgment links were supplied for this research run.")
        st.markdown("### Official primary-source portals")
        st.markdown("- [India Code — legislation](https://www.indiacode.nic.in/)")
        st.markdown("- [Supreme Court of India — judgments](https://scr.sci.gov.in/scrsearch/)")
        st.markdown("- [eCourts — judgments](https://judgments.ecourts.gov.in/)")
        st.markdown("- [e-Gazette of India](https://egazette.gov.in/)")
        st.caption("The app does not claim that opening a link verifies a judgment, statute or subsequent treatment.")
    with tab3:
        follow = st.text_input(
            "Follow-up instruction",
            placeholder="For example: identify contrary High Court decisions, or analyse the limitation issue."
        )
        if st.button("Prepare follow-up research", disabled=not follow.strip()):
            st.session_state["proposition"] = (
                st.session_state.get("lri_proposition", "") +
                "\n\nFOLLOW-UP INSTRUCTION: " + follow.strip()
            )
            st.rerun()

with st.expander("Legal research and accuracy limitations"):
    st.write(
        "This tool provides preliminary research support, not legal advice. "
        "IndianKanoon searches are opened as dynamic website searches; this app does not "
        "scrape pages, bypass access controls, retrieve all search results, or independently "
        "verify citations. Paste judgment text or extracts for source-grounded analysis. "
        "The selected free model may produce inaccurate or outdated information. Verify "
        "statutory wording, amendments, commencement, judgment text, paragraph references, "
        "and subsequent treatment against primary sources before relying on any authority. "
        "Do not submit confidential client information."
    )

st.markdown(
    "<footer><b>LEGAL RESEARCH INTELLIGENCE</b><br>"
    "Preliminary AI research support, not legal advice. Independently verify authorities "
    "against primary sources before relying on them.</footer>",
    unsafe_allow_html=True
)
