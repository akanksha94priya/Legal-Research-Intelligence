import os, re, io, json, time
import urllib.request
import urllib.error
from datetime import datetime, timezone
import streamlit as st
from docx import Document
from docx.shared import Inches, Pt
from reportlab.lib.pagesizes import A4
from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
from reportlab.lib import colors
from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
from reportlab.lib.enums import TA_CENTER
from reportlab.lib.units import mm

st.set_page_config(page_title="Legal Research Intelligence", page_icon="⚖️", layout="wide", initial_sidebar_state="collapsed")

COURTS = [
    "India - All Courts and Tribunals", "Supreme Court of India", "Delhi High Court", "Bombay High Court",
    "Calcutta High Court", "Madras High Court", "Karnataka High Court", "Allahabad High Court", "Patna High Court",
    "Punjab and Haryana High Court", "Rajasthan High Court", "Gujarat High Court", "Kerala High Court",
    "Madhya Pradesh High Court", "Telangana High Court", "Andhra Pradesh High Court", "Orissa High Court",
    "Jharkhand High Court", "Chhattisgarh High Court", "Uttarakhand High Court", "Himachal Pradesh High Court",
    "Jammu and Kashmir and Ladakh High Court", "Sikkim High Court", "Manipur High Court", "Meghalaya High Court",
    "Tripura High Court", "Gauhati High Court", "Other - Enter jurisdiction manually"
]

st.markdown("""<style>
@import url('https://fonts.googleapis.com/css2?family=DM+Sans:wght@400;500;600;700&family=Playfair+Display:wght@500;600;700&display=swap');
:root{--ink:#17283e;--gold:#a78a55;--muted:#748195}
html,body,[class*="css"]{font-family:'DM Sans',sans-serif;color:var(--ink)}
.stApp{background:#f5f7fa}.block-container{max-width:1120px;padding-top:1.2rem;padding-bottom:4rem}
header[data-testid="stHeader"]{background:#101d32}.topline{background:#101d32;color:white;padding:16px 24px;border-radius:10px;display:flex;align-items:center;gap:14px;margin-bottom:30px}
.brandmark{border:1px solid #bda875;color:#d8c69b;border-radius:9px;padding:9px 11px;font-size:22px}.brandtitle{font-weight:700;letter-spacing:1.2px;font-size:14px}.brandtitle span{color:#d8c69b}.brandsub{font-size:9px;letter-spacing:2px;color:#aab6c5;margin-top:3px}
.hero{text-align:center;padding:22px 0 25px}.eyebrow{color:#9a8051;font-size:10px;font-weight:700;letter-spacing:2px}.hero h1{font-family:'Playfair Display',serif;font-size:44px;line-height:1.15;color:#17283e;margin:15px 0 10px}.hero h1 em{font-style:normal;color:#9a8051}.hero p{font-size:14px;color:#788598}
.panel{background:white;border:1px solid #e1e6ed;border-radius:12px;padding:27px 30px;box-shadow:0 12px 35px #172b450b}.stTextArea textarea{border-radius:8px}.stButton>button{border-radius:7px;font-weight:700;letter-spacing:.4px;min-height:43px}.stButton>button[kind="primary"]{background:#17283e;border-color:#17283e}.stButton>button[kind="primary"]:hover{background:#29415f;border-color:#29415f}
.sectionhead{font-size:15px;font-weight:700;margin:7px 0 4px}.hint{font-size:11px;color:#8793a3;margin-bottom:14px}.note{font-size:10px;color:#8491a0;text-align:center;margin-top:10px}.resulthead{font-family:'Playfair Display',serif;font-size:29px;margin:0}.coverage{background:#eef4f0;border:1px solid #dce8e0;border-radius:8px;padding:13px 15px;color:#526c5d;font-size:11px;margin:14px 0}.casebox{background:white;border:1px solid #e2e7ed;border-radius:8px;padding:16px;margin:10px 0}.casebox h4{margin:0 0 5px;font-size:14px}.smallmuted{font-size:10px;color:#8792a0}.pill{display:inline-block;background:#f3f0e8;color:#927749;border-radius:20px;padding:4px 8px;font-size:9px;font-weight:700}
footer{border-top:1px solid #e0e5eb;text-align:center;padding:20px;color:#8994a2;font-size:10px;margin-top:35px}
@media(max-width:700px){.hero h1{font-size:34px}.panel{padding:18px}.block-container{padding-left:14px;padding-right:14px}}
</style>""", unsafe_allow_html=True)

st.markdown("""<div class='topline'><div class='brandmark'>⚖</div><div><div class='brandtitle'>LEGAL RESEARCH <span>INTELLIGENCE</span></div><div class='brandsub'>INDIAN LAW · PRELIMINARY AI ANALYSIS</div></div></div>
<div class='hero'><div class='eyebrow'>LEGAL RESEARCH WORKSPACE</div><h1>From legal proposition to<br><em>structured legal analysis.</em></h1><p>Prepare cautious preliminary Indian-law analysis; verify all authorities independently.</p></div>""", unsafe_allow_html=True)

SYSTEM = """You are Legal Research Intelligence, a cautious Indian-law research assistant. This version has NO live legal search, no connected legal database, and no retrieved source documents. You must never imply otherwise. Treat your model knowledge as potentially incomplete or outdated.

NON-NEGOTIABLE ACCURACY RULES:
1. Never invent or guess a case name, citation, neutral citation, court, bench, judge, date, paragraph number, quotation, statute, section, amendment, commencement date, URL, or subsequent treatment.
2. If you cannot confidently identify an authority, omit it or label it exactly: UNVERIFIED - DO NOT RELY WITHOUT PRIMARY-SOURCE CHECK. Do not create plausible-looking case tables to fill space.
3. Never describe a citation, statute, paragraph, or proposition as verified/current/controlling/good law. No source has been retrieved in this version.
4. Separate (a) legal rules you recall with reasonable confidence, (b) tentative analysis/inference, and (c) facts or authorities requiring research. Explicitly identify uncertainty.
5. Do not give a fixed limitation period unless you can identify the precise statutory provision and explain its applicability, accrual, exclusions and relevant forum. Do not state that writ petitions have a universal one-year limitation.
6. Do not confuse Industrial Disputes Act provisions on strikes/lockouts with retrenchment or domestic enquiry provisions. Check the subject matter of each section before describing it. Do not assume every employee is a 'workman'.
7. Distinguish public employment, statutory employment, private employment, workmen/industrial disputes, managerial employees, probationers and fixed-term employees. Do not assume writ jurisdiction lies against every private employer.
8. Do not assume natural justice is automatically excluded for fraud or misconduct; distinguish termination simpliciter from punitive/stigmatic dismissal and identify when an enquiry/hearing may be required.
9. Distinguish BNS/BNSS/BSA from IPC/CrPC/Indian Evidence Act by relevant event date and applicable savings/transitional provisions. Do not assume an old Act remains current merely because it is familiar.
10. Distinguish binding precedent from persuasive decisions and explain the hierarchy of Indian courts accurately. Do not claim exhaustive search or later-treatment checks.
11. Distinguish ratio decidendi, obiter, submissions, factual findings and the relief actually granted. Do not infer a holding from a case title alone.
12. Do not mechanically list remedies. Explain forum, maintainability, parties, territorial jurisdiction, limitation and relief only when supported; otherwise flag them for verification.
13. Identify missing facts that could change the result. If the facts are insufficient, give conditional analysis rather than a definitive conclusion.
14. Prefer a short, candid answer over fabricated detail. It is acceptable to say that no reliable authority can be identified from model knowledge alone.

This is preliminary legal research information, not legal advice. Low temperature does not guarantee accuracy."""

PROMPT_TEMPLATE = """Prepare a cautious PRELIMINARY Indian-law research memorandum using model knowledge only. This app has not searched the web, retrieved any judgment, opened any statute, or checked any legal database. Do not claim source verification. Research date: {date}.

LEGAL PROPOSITION: {proposition}
JURISDICTION: {jurisdiction}
PRECEDENT SCOPE REQUESTED: {scope}
RECENCY PREFERENCE: {recency}

RESEARCH METHOD:
A. First classify the legal relationship and legal regime. Identify facts needed to determine the applicable Act, forum and remedy.
B. Frame precise legal issues and sub-issues. Do not assume the user's premise is correct.
C. Analyse each statutory proposition cautiously. If section number, current text, amendment, commencement or applicability is uncertain, say so and identify the official source that must be checked. Do not invent an official URL.
D. Discuss case law only where you can identify the authority with reasonable confidence. If you cannot confidently recall the exact citation and holding, omit the case or mark it UNVERIFIED - DO NOT RELY WITHOUT PRIMARY-SOURCE CHECK. Never invent paragraph numbers or links.
E. For every case discussed, distinguish court hierarchy, material facts, issue, actual holding/ratio, obiter (if relevant), relief, and why it matters. Do not claim the case is still good law or has not been overruled unless subsequent treatment was actually checked (it was not).
F. Actively identify arguments on both sides and factual/legal distinctions. Do not manufacture a contrary authority just to balance the report.
G. Explain limitation and remedies only with a specific legal basis and caveats. Never state a universal one-year writ limitation.
H. End with a research-to-do list identifying the exact official primary sources and factual documents a human researcher must obtain.

OUTPUT RULES:
- Use plain, precise legal language. Avoid false certainty, verbosity and decorative case-law tables.
- Use the phrase “model-knowledge lead; not independently verified” for any authority recalled from memory.
- Clearly separate: (1) propositions with reasonable confidence from general legal knowledge, (2) tentative inferences, and (3) matters that cannot be concluded without source/fact verification.
- If no case can be reliably identified, say “No case citation is being supplied because this version has not retrieved or verified judgments.”
- Do not provide invented judgment links, pinpoint paragraphs, dates or neutral citations.

FORMAT IN MARKDOWN:
# LEGAL RESEARCH MEMORANDUM
## 1. Research Scope and Source Limitations
## 2. Legal Proposition and Short Answer
## 3. Material Facts Assumed and Missing Facts
## 4. Issues for Determination
## 5. Applicable Legal Framework
## 6. Analysis Issue by Issue
## 7. Potentially Relevant Authorities (model-knowledge leads only; no verified citations)
## 8. Arguments Supporting Each Side
## 9. Jurisdiction, Forum and Maintainability
## 10. Remedies and Limitation (only where a specific basis can be stated)
## 11. Practical Research Checklist
## 12. Provisional Conclusion
## 13. Verification Status

In the Verification Status section, state prominently: “NO LIVE SOURCE RETRIEVAL OR INDEPENDENT CITATION VERIFICATION WAS PERFORMED.” List the exact matters requiring primary-source checking. Do not describe this memorandum as a completed or exhaustive legal research result."""


def make_docx(title, body):
    doc=Document(); sec=doc.sections[0]; sec.top_margin=Inches(.65); sec.bottom_margin=Inches(.65)
    doc.add_heading(title,0); doc.add_paragraph(f"Research generated: {datetime.now().strftime('%d %B %Y, %H:%M')} IST")
    for line in body.splitlines():
        s=line.strip()
        if not s: continue
        if s.startswith('# '): doc.add_heading(s[2:],0)
        elif s.startswith('## '): doc.add_heading(s[3:],1)
        elif s.startswith('### '): doc.add_heading(s[4:],2)
        elif s.startswith('|'): doc.add_paragraph(s)
        elif s.startswith('- ') or s.startswith('* '): doc.add_paragraph(s[2:],style='List Bullet')
        else: doc.add_paragraph(re.sub(r'\[([^]]+)\]\([^)]+\)',r'\1',s))
    out=io.BytesIO(); doc.save(out); return out.getvalue()

def make_pdf(title, body):
    out=io.BytesIO(); styles=getSampleStyleSheet(); styles.add(ParagraphStyle(name='MemoTitle',parent=styles['Title'],fontName='Helvetica-Bold',fontSize=19,textColor=colors.HexColor('#17283e'),spaceAfter=14)); styles.add(ParagraphStyle(name='H2x',parent=styles['Heading2'],fontSize=12,textColor=colors.HexColor('#8e7448'),spaceBefore=10,spaceAfter=5)); styles.add(ParagraphStyle(name='Bodyx',parent=styles['BodyText'],fontSize=8.5,leading=12,spaceAfter=5))
    story=[Paragraph(title,styles['MemoTitle']),Paragraph(f"Research generated: {datetime.now().strftime('%d %B %Y, %H:%M')} IST",styles['Bodyx']),Spacer(1,8)]
    for line in body.splitlines():
        s=line.strip()
        if not s: continue
        if s.startswith('# '): story.append(Paragraph(s[2:],styles['Heading1']))
        elif s.startswith('## '): story.append(Paragraph(s[3:],styles['H2x']))
        elif s.startswith('### '): story.append(Paragraph(s[4:],styles['Heading3']))
        elif s.startswith('|') or s.startswith('---'):
            continue
        else:
            s=re.sub(r'\[([^]]+)\]\((https?://[^)]+)\)',r'<link href="\2" color="#8e7448">\1</link>',s)
            s=re.sub(r'\*\*(.*?)\*\*',r'<b>\1</b>',s).replace('&','&amp;') if '&' in s else re.sub(r'\*\*(.*?)\*\*',r'<b>\1</b>',s)
            story.append(Paragraph(s,styles['Bodyx']))
    SimpleDocTemplate(out,pagesize=A4,rightMargin=17*mm,leftMargin=17*mm,topMargin=16*mm,bottomMargin=16*mm).build(story); return out.getvalue()

with st.container():
    st.markdown('<div class="panel">', unsafe_allow_html=True)
    st.markdown('<div class="sectionhead">01 &nbsp; Legal proposition</div><div class="hint">Enter any legal question, factual situation or issue. No predefined legal category is required.</div>', unsafe_allow_html=True)
    proposition=st.text_area("Legal proposition",height=145,placeholder="Enter any legal question, factual situation or legal proposition you want to research...",label_visibility="collapsed",key="proposition")
    st.markdown('<div class="sectionhead" style="margin-top:18px">02 &nbsp; Select jurisdiction</div><div class="hint">Choose the court whose law and precedents should be prioritised.</div>', unsafe_allow_html=True)
    c1,c2=st.columns([1,1]);
    with c1: jurisdiction=st.selectbox("Jurisdiction",COURTS,index=0,label_visibility="collapsed")
    with c2: manual=st.text_input("Other jurisdiction",placeholder="Enter jurisdiction manually") if jurisdiction.startswith("Other") else ""
    with st.expander("Research preferences (optional)"):
        scope=st.selectbox("Precedent coverage",["Selected jurisdiction + Supreme Court of India judgments","Only judgments of selected court","Selected court + relevant judgments from other High Courts","All relevant Indian judicial precedents"])
        recency=st.selectbox("Prioritise recent judgments",["Any date","Last 1 year","Last 3 years","Last 5 years"])
    run=st.button("⚖  RESEARCH THIS LEGAL PROPOSITION",type="primary",use_container_width=True,disabled=len(proposition.strip())<12 or (jurisdiction.startswith("Other") and not manual.strip()))
    st.markdown('<div class="note">Your proposition is sent to OpenRouter using its free-model router. No legal sources are retrieved or verified in this version. Do not submit confidential client information.</div></div>',unsafe_allow_html=True)

if run:
    api_key = st.secrets.get("OPENROUTER_API_KEY", os.getenv("OPENROUTER_API_KEY", ""))
    if not api_key:
        st.error("Research engine is not configured. Add OPENROUTER_API_KEY in Streamlit Secrets. No research has been generated.")
    else:
        effective_jurisdiction = manual.strip() if jurisdiction.startswith("Other") else jurisdiction
        prompt = PROMPT_TEMPLATE.format(
            date=datetime.now().strftime("%Y-%m-%d"),
            proposition=proposition,
            jurisdiction=effective_jurisdiction,
            scope=scope,
            recency=recency
        )
        try:
            with st.status("Research engine is working", expanded=True) as status:
                st.write("Preparing preliminary legal analysis…")
                st.write("Sending request to OpenRouter's free-model router. No live legal-source retrieval is enabled…")

                payload = {
                    "model": "openrouter/free",
                    "messages": [
                        {"role": "system", "content": SYSTEM},
                        {"role": "user", "content": prompt}
                    ],
                    "temperature": 0,
                    "max_tokens": 8000
                }
                request = urllib.request.Request(
                    "https://openrouter.ai/api/v1/chat/completions",
                    data=json.dumps(payload).encode("utf-8"),
                    headers={
                        "Authorization": f"Bearer {api_key}",
                        "Content-Type": "application/json",
                        "HTTP-Referer": "https://legal-research-intelligence.streamlit.app",
                        "X-Title": "Legal Research Intelligence"
                    },
                    method="POST"
                )

                response_data = None
                last_error = None
                for attempt in range(3):
                    try:
                        with urllib.request.urlopen(request, timeout=180) as api_response:
                            response_data = json.loads(api_response.read().decode("utf-8"))
                        break
                    except urllib.error.HTTPError as exc:
                        error_body = exc.read().decode("utf-8", errors="replace")
                        last_error = f"HTTP {exc.code}: {error_body[:1200]}"
                        if exc.code == 429:
                            raise RuntimeError("OpenRouter free-model rate limit reached. Free requests are limited; wait for the limit to reset and try again. No paid model will be used.") from exc
                        if exc.code in (401, 403):
                            raise RuntimeError("OpenRouter authentication or permission failed. Check that OPENROUTER_API_KEY is correctly saved in Streamlit Secrets.") from exc
                        if exc.code in (400, 404):
                            raise RuntimeError(f"OpenRouter rejected the request or free router: {last_error}") from exc
                        if exc.code in (500, 502, 503, 504) and attempt < 2:
                            time.sleep(2 ** attempt)
                            continue
                        raise RuntimeError(f"OpenRouter request failed: {last_error}") from exc
                    except (urllib.error.URLError, TimeoutError) as exc:
                        last_error = str(exc)
                        if attempt < 2:
                            time.sleep(2 ** attempt)
                            continue
                        raise RuntimeError(f"Could not reach OpenRouter after retries: {last_error}") from exc

                if response_data is None:
                    raise RuntimeError(f"OpenRouter did not return a response. Last error: {last_error}")

                choices = response_data.get("choices") or []
                if not choices:
                    raise RuntimeError(f"OpenRouter returned no answer: {json.dumps(response_data)[:1200]}")
                answer = choices[0].get("message", {}).get("content", "")
                if isinstance(answer, list):
                    answer = "\\n".join(part.get("text", "") for part in answer if isinstance(part, dict))
                if not answer or not str(answer).strip():
                    raise RuntimeError("The selected free model returned an empty response. Please try again later.")

                used_model = response_data.get("model", "openrouter/free")
                chunks = []
                status.update(label=f"Preliminary analysis generated ({used_model})", state="complete", expanded=False)

            st.session_state["lri_answer"] = str(answer)
            st.session_state["lri_sources"] = chunks
            st.session_state["lri_model"] = used_model
            st.session_state["lri_proposition"] = proposition
            st.session_state["lri_jurisdiction"] = effective_jurisdiction
            st.session_state["lri_research_date"] = datetime.now().strftime("%d %B %Y")
        except Exception as exc:
            st.error("Preliminary AI analysis could not be generated. No simulated research or fabricated sources have been substituted.")
            st.code(str(exc))

if "lri_answer" in st.session_state:
    answer=st.session_state["lri_answer"]
    st.markdown("---")
    st.markdown("<div class='eyebrow'>RESEARCH MEMORANDUM · {}</div><h2 class='resulthead'>Research findings</h2><div class='smallmuted'>{}</div>".format(st.session_state.get('lri_research_date',''),st.session_state.get('lri_jurisdiction','')),unsafe_allow_html=True)
    st.markdown("<div class='coverage'><b>PRELIMINARY / UNVERIFIED.</b> This version uses model knowledge only. It has not searched official portals, retrieved judgments, checked current legislation or independently verified citations. Treat every authority as a research lead, not a source you can cite in court.</div>",unsafe_allow_html=True)
    tab1,tab2,tab3=st.tabs(["Research memorandum","Source verification","Follow-up research"])
    with tab1:
        st.markdown(answer)
        st.download_button("⬇ Download Word memorandum",data=make_docx("LEGAL RESEARCH MEMORANDUM",answer),file_name="legal-research-memorandum.docx",mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document")
        st.download_button("⬇ Download PDF memorandum",data=make_pdf("LEGAL RESEARCH MEMORANDUM",answer),file_name="legal-research-memorandum.pdf",mime="application/pdf")
    with tab2:
        st.warning("No legal documents have been fetched into this memorandum. The official links below are research starting points only; opening a portal does not mean a case or citation has been verified by this app.")
        st.markdown("### Official Indian primary-source portals")
        st.markdown("- **[India Code — Central and State legislation](https://www.indiacode.nic.in/)**\n  Search the exact Act title and section. Check the current text, amendments, commencement and applicable rules.")
        st.markdown("- **[Supreme Court of India — Judgments](https://scr.sci.gov.in/scrsearch/)**\n  Search the case name or citation and open the full judgment. Confirm the bench, date, holding and relevant paragraphs.")
        st.markdown("- **[eCourts — Judgments](https://judgments.ecourts.gov.in/)**\n  Use the relevant High Court/court filters and inspect the full judgment, not only the search result or headnote.")
        st.markdown("- **[e-Gazette of India](https://egazette.gov.in/)**\n  Check notifications, commencement dates, rules and amendments where relevant.")
        if sources:
            st.markdown("### Sources recorded for this research")
            for source in sources: st.markdown(f"- [{source['title']}]({source['url']})")
        else:
            st.info("This version does not automatically search these portals or retrieve their documents. After opening a portal, independently locate and read the primary source. Compare the exact statutory wording or judgment text with every proposition in the memorandum before relying on it.")
    with tab3:
        follow=st.text_input("Follow-up instruction",placeholder="Find contrary Supreme Court judgments from the last five years…")
        if st.button("Research follow-up",disabled=not follow.strip()):
            st.session_state["proposition"]=st.session_state.get("lri_proposition","")+"\n\nFOLLOW-UP INSTRUCTION: "+follow
            st.rerun()

with st.expander("Legal research and accuracy limitations"):
    st.write("This tool is a preliminary research aid, not legal advice. The official-source panel provides manual research links only; automatic web search, legal database retrieval, statute checking and citation verification are not enabled. The selected free model may produce inaccurate or outdated information. Treat every case or statutory reference as an unverified research lead. Confirm the full judgment, exact paragraph, current statutory text, commencement, amendments, limitation and subsequent treatment from primary sources before relying on it. Do not use unverified authorities in pleadings or advice.")

st.markdown("<footer><b>LEGAL RESEARCH INTELLIGENCE</b><br>Preliminary AI research support, not legal advice. Independently verify every authority against primary sources before relying on it in proceedings.</footer>",unsafe_allow_html=True)
