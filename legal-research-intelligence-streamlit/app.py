import os, re, io, json
from datetime import datetime, timezone
import streamlit as st
from google import genai
from google.genai import types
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

st.markdown("""<div class='topline'><div class='brandmark'>⚖</div><div><div class='brandtitle'>LEGAL RESEARCH <span>INTELLIGENCE</span></div><div class='brandsub'>INDIAN LAW · SOURCE-LED RESEARCH</div></div></div>
<div class='hero'><div class='eyebrow'>LEGAL RESEARCH WORKSPACE</div><h1>From legal proposition to<br><em>verified legal authorities.</em></h1><p>Research Indian statutes, judgments and remedies with a source-first AI workflow.</p></div>""", unsafe_allow_html=True)

SYSTEM = """You are the research analyst for Legal Research Intelligence, a cautious Indian-law research assistant. You MUST use the live Google Search tool supplied to retrieve sources; do not answer from memory alone. Prioritise primary sources: Supreme Court of India, eSCR, official High Court domains, India Code, eGazette and government domains. Indian Kanoon may be used for discovery/fallback. Do not imply access to paid SCC Online or Manupatra. Never invent a case, citation, paragraph number, statute, URL, bench, judge, date or subsequent treatment. A judgment may be called verified only if retrieved source material supports its identity and proposition. Cite exact accessible source URLs. Mark unverified material clearly and do not present it as established fact. Search contrary authority as well as supporting authority. Distinguish ratio, obiter, party submissions and factual findings. Apply court hierarchy: Supreme Court binding throughout India; relevant High Court binds within its territorial jurisdiction subject to Supreme Court law; other High Courts are persuasive. Address amendments and transition dates; do not apply new criminal codes retrospectively. Distinguish BNS/BNSS/BSA from IPC/CrPC/Indian Evidence Act by relevant event dates. Never assume a breach creates criminal liability. Never claim exhaustive coverage or that a judgment remains good law unless subsequent treatment has actually been checked. State access limitations. This is legal research information, not legal advice."""

PROMPT_TEMPLATE = """Conduct live-source Indian legal research. Research date: {date}.
LEGAL PROPOSITION: {proposition}
JURISDICTION: {jurisdiction}
PRECEDENT SCOPE: {scope}
RECENCY: {recency}

Research independently and comprehensively:
1. Identify main and connected legal issues; do not assume a field of law.
2. Find applicable current and historical statutes, sections, rules, amendments, effective dates and transitional provisions.
3. Search official court sources, eSCR, India Code, eGazette, government sources and accessible judgment repositories. Retrieve/read judgment text where possible.
4. Find supporting, contrary, distinguishable, landmark and controlling authorities. Search later treatment of important cases where possible.
5. For every case give full name, citation, court, date, bench/judges only if verified, relevant paragraph numbers only if verified, facts, issue, ratio, reasoning, outcome, application, binding/persuasive status, subsequent treatment and actual judgment URL.
6. Separate counsel submissions from judicial findings; ratio from obiter.
7. Analyse remedies only where legally relevant: basis, conditions, against whom, forum, territorial jurisdiction, limitation, procedure, evidence, relief, defences and precedents. Do not mechanically list remedies.
8. Explain missing facts that affect limitation or maintainability.

FORMAT THE REPORT IN MARKDOWN WITH THESE HEADINGS:
# LEGAL RESEARCH MEMORANDUM
## 1. Legal Proposition
## 2. Executive Summary (state maintainable / conditional / not maintainable on stated facts / needs facts)
## 3. Issues for Determination
## 4. Applicable Statutes and Legal Provisions (Act, section, text/summary, ingredients, obligation, consequences, amendment/effective status, official URL)
## 5. Detailed Legal Analysis
## 6. Relevant Case Law
## 7. Supporting Judgments
## 8. Contrary Judgments
## 9. Distinguishable Judgments
## 10. Landmark and Controlling Judgments
## 11. Jurisdictional Analysis
## 12. Available Legal Remedies
## 13. Limitation and Procedural Requirements
## 14. Practical Legal Strategy
## 15. Conclusion
## 16. Research Sources

Use markdown tables for case law with columns: S. No., Case Name, Citation, Court, Date, Relevant Paragraphs, Legal Principle, Relevance, Judgment Link. Make case names/URLs clickable. If a citation cannot be verified, label it exactly: UNVERIFIED CITATION - MANUAL VERIFICATION REQUIRED. If no directly relevant judgment is verified, say so explicitly. Include a clear source coverage note and never fill gaps with invented authorities."""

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
    st.markdown('<div class="note">Research is sent to the configured Gemini service. Do not submit confidential client information unless your privacy and retention settings have been reviewed.</div></div>',unsafe_allow_html=True)

if run:
    api_key=st.secrets.get("GEMINI_API_KEY",os.getenv("GEMINI_API_KEY",""))
    model=st.secrets.get("GEMINI_MODEL",os.getenv("GEMINI_MODEL","gemini-3.5-flash-lite"))
    if not api_key:
        st.error("Research engine is not configured. Add GEMINI_API_KEY in Streamlit Secrets. No research has been generated.")
    else:
        effective_jurisdiction=manual.strip() if jurisdiction.startswith("Other") else jurisdiction
        prompt=PROMPT_TEMPLATE.format(date=datetime.now().strftime('%Y-%m-%d'),proposition=proposition,jurisdiction=effective_jurisdiction,scope=scope,recency=recency)
        try:
            with st.status("Research engine is working",expanded=True) as status:
                st.write("Identifying legal issues and generating targeted live searches…")
                client=genai.Client(api_key=api_key)
                st.write("Retrieving web sources and analysing legal authorities…")
                response=client.models.generate_content(model=model,contents=prompt,config=types.GenerateContentConfig(system_instruction=SYSTEM,tools=[types.Tool(google_search=types.GoogleSearch())],temperature=0.15))
                answer=response.text or ""
                chunks=[]
                try:
                    gm=response.candidates[0].grounding_metadata
                    for ch in (gm.grounding_chunks or []):
                        web=ch.web
                        if web and web.uri: chunks.append({"title":web.title or web.uri,"url":web.uri})
                except Exception: pass
                status.update(label="Research response received",state="complete",expanded=False)
            st.session_state["lri_answer"]=answer
            st.session_state["lri_sources"]=chunks
            st.session_state["lri_proposition"]=proposition
            st.session_state["lri_jurisdiction"]=effective_jurisdiction
            st.session_state["lri_research_date"]=datetime.now().strftime('%d %B %Y')
        except Exception as exc:
            st.error("Live legal research failed at the provider or source-retrieval stage. No simulated research has been substituted.")
            st.code(str(exc))

if "lri_answer" in st.session_state:
    answer=st.session_state["lri_answer"]
    st.markdown("---")
    st.markdown("<div class='eyebrow'>RESEARCH MEMORANDUM · {}</div><h2 class='resulthead'>Research findings</h2><div class='smallmuted'>{}</div>".format(st.session_state.get('lri_research_date',''),st.session_state.get('lri_jurisdiction','')),unsafe_allow_html=True)
    st.markdown("<div class='coverage'><b>Source and verification note.</b> Search grounding provides live web discovery, not a guarantee of exhaustive case-law coverage, official-source authenticity, pinpoint paragraph accuracy or complete subsequent-treatment research. Open and verify the underlying judgment and statute before relying on them.</div>",unsafe_allow_html=True)
    tab1,tab2,tab3=st.tabs(["Research memorandum","Grounding sources","Follow-up research"])
    with tab1:
        st.markdown(answer)
        st.download_button("⬇ Download Word memorandum",data=make_docx("LEGAL RESEARCH MEMORANDUM",answer),file_name="legal-research-memorandum.docx",mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document")
        st.download_button("⬇ Download PDF memorandum",data=make_pdf("LEGAL RESEARCH MEMORANDUM",answer),file_name="legal-research-memorandum.pdf",mime="application/pdf")
    with tab2:
        sources=st.session_state.get("lri_sources",[])
        if sources:
            for source in sources: st.markdown(f"- [{source['title']}]({source['url']})")
        else: st.warning("No grounding URLs were returned in structured metadata. Treat the research as incomplete and verify sources manually.")
    with tab3:
        follow=st.text_input("Follow-up instruction",placeholder="Find contrary Supreme Court judgments from the last five years…")
        if st.button("Research follow-up",disabled=not follow.strip()):
            st.session_state["proposition"]=st.session_state.get("lri_proposition","")+"\n\nFOLLOW-UP INSTRUCTION: "+follow
            st.rerun()

with st.expander("Legal research and accuracy limitations"):
    st.write("This tool is a research aid, not legal advice. Google Search grounding is not a licensed legal database. It may miss relevant judgments, fail to retrieve full judgment text, or return secondary sources. Paid databases are not integrated. Case citations, paragraph references, statutory amendments, limitation periods, precedential status and subsequent treatment require independent verification. Do not use unverified authorities in pleadings or advice.")

st.markdown("<footer><b>LEGAL RESEARCH INTELLIGENCE</b><br>Research support, not legal advice. Always verify primary authorities and obtain professional review before relying on this research in proceedings.</footer>",unsafe_allow_html=True)
