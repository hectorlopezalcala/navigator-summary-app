#!/usr/bin/env python3
"""Jurisdictional Navigator Summary Tool – ADCB GM Legal"""
import os, io, re, datetime, glob
import pandas as pd
import streamlit as st

st.set_page_config(page_title="ADCB Navigator Tool", page_icon="📋", layout="wide", initial_sidebar_state="expanded")

ADCB_RED   = "#E4002B"
Q_RED      = "#C00000"
NAVY       = "#00205B"
DARK       = "#1A1A1A"
MATRICES   = os.environ.get("NAVIGATOR_FOLDER", "./matrices")
os.makedirs(MATRICES, exist_ok=True)

DISCLAIMER = (
    "This summary is intended to provide a high-level overview of certain "
    "legal and regulatory considerations based on the Simmons Navigator "
    "matrix for this jurisdiction. It does not capture all relevant details "
    "and does not replace a full review of the matrix itself. It has not "
    "been tailored to, and does not take into account, a specific trade or "
    "fact pattern, and so it contains general information concerning this "
    "jurisdiction. If there is any uncertainty, please consult your usual "
    "Legal and Compliance contacts before taking any action."
)

st.markdown("""
<style>
@import url('https://fonts.googleapis.com/css2?family=Open+Sans:wght@400;600;700&display=swap');
.stApp{background:#F2F2F2;font-family:'Open Sans',Arial,sans-serif}
.block-container{padding-top:0!important}
[data-testid="stSidebar"]{background:linear-gradient(180deg,#FFF 0%,#F8F8F8 100%);border-right:3px solid #E4002B}
[data-testid="stSidebar"] *{color:#1A1A1A!important}
[data-testid="stSidebar"] hr{border-color:#E4002B!important;opacity:.3}
.stButton>button,.stDownloadButton>button{background:#E4002B!important;color:#fff!important;border:none!important;border-radius:4px!important;font-weight:600!important}
.stButton>button:hover,.stDownloadButton>button:hover{background:#C50025!important}
.adcb-header{background:linear-gradient(135deg,#1A1A1A 0%,#3D0A0A 50%,#E4002B 100%);color:#fff;padding:28px 32px;margin:0 -1rem 20px -1rem;border-bottom:4px solid #E4002B}
.adcb-header h1{font-size:26px;font-weight:700;margin:0 0 6px 0;color:#fff}
.adcb-header p{font-size:13px;margin:0;color:rgba(255,255,255,.8)}
.adcb-header .tri{display:inline-block;width:0;height:0;border-top:12px solid transparent;border-bottom:12px solid transparent;border-left:16px solid #E4002B;margin-right:10px;vertical-align:middle}
.adcb-bar{background:#E4002B;color:#fff;padding:8px 16px;font-size:14px;font-weight:700;margin:24px 0 12px 0;border-radius:2px}
.adcb-card{background:#fff;border:1px solid #E0E0E0;border-radius:4px;padding:20px;margin:10px 0}
.adcb-mc{background:#fff;border:1px solid #E0E0E0;border-left:4px solid #E4002B;border-radius:4px;padding:16px 20px}
.adcb-mc .lbl{font-size:11px;color:#E4002B;text-transform:uppercase;font-weight:700;letter-spacing:.5px}
.adcb-mc .val{font-size:24px;font-weight:700;color:#1A1A1A;margin-top:4px}
.sb-logo{text-align:center;padding:15px 0;border-bottom:2px solid #E4002B;margin-bottom:15px}
.sb-logo .lt{font-size:22px;font-weight:700;color:#1A1A1A}
.sb-logo .tri{display:inline-block;width:0;height:0;border-top:10px solid transparent;border-bottom:10px solid transparent;border-left:14px solid #E4002B;margin-left:6px;vertical-align:middle}
.sb-logo .sub{font-size:11px;color:#666;margin-top:4px}
.sb-st{font-size:12px;font-weight:700;color:#E4002B;text-transform:uppercase;letter-spacing:.5px;padding:8px 0 4px 0}
.sb-item{padding:4px 0;font-size:13px;color:#1A1A1A}
.sb-item::before{content:"\25B8";color:#E4002B;font-weight:bold;margin-right:8px}
.q-hdr{background:#E4002B;color:#fff;padding:8px 16px;font-size:14px;font-weight:700;margin:20px 0 10px 0;border-radius:2px}
.q-q{font-weight:700;color:#C00000;font-size:14px;margin:10px 0 2px 0}
.q-a{color:#333;font-size:14px;margin:0 0 14px 0;line-height:1.6}
.q-bul{margin-left:20px;color:#333;font-size:14px;line-height:1.6}
.disc{background:#FFF8E1;border-left:4px solid #E4002B;padding:12px 16px;margin:15px 0;font-size:13px;color:#5D3A00;font-style:italic}
.adcb-ft{background:#1A1A1A;color:rgba(255,255,255,.5);text-align:center;padding:12px;font-size:11px;margin:30px -1rem -1rem -1rem}
</style>
""", unsafe_allow_html=True)

# ── DATA ───────────────────────────────────────────
def parse_matrix(fp):
    try:
        df = pd.read_excel(fp, engine="openpyxl", header=None)
    except Exception:
        return []
    df = df.dropna(how="all").reset_index(drop=True)
    if df.empty:
        return []
    for i in range(min(5, len(df))):
        vals = [str(v).strip().lower() for v in df.iloc[i].values if pd.notna(v)]
        if any(k in vals for k in ["section","topic","category","question"]):
            df.columns = df.iloc[i]
            df = df.iloc[i+1:].reset_index(drop=True)
            break
    df.columns = [str(c).strip() for c in df.columns]
    cl = [c.lower() for c in df.columns]
    sc = next((c for c,l in zip(df.columns,cl) if l in ["section","topic","category","topic category","topiccategory"]),None)
    qc = next((c for c,l in zip(df.columns,cl) if l in ["question","q"]),None)
    ac = next((c for c,l in zip(df.columns,cl) if l in ["answer","a","guidance","response"]),None)
    secs = []
    if sc and qc and ac:
        cur_s, cur_q = None, []
        for _,r in df.iterrows():
            s = str(r[sc]).strip() if pd.notna(r[sc]) else ""
            q = str(r[qc]).strip() if pd.notna(r[qc]) else ""
            a = str(r[ac]).strip() if pd.notna(r[ac]) else ""
            if not q and not a:
                continue
            if s and s != cur_s:
                if cur_s and cur_q:
                    secs.append({"section":cur_s,"qa_pairs":cur_q})
                cur_s = s; cur_q = []
            if q:
                cur_q.append({"q":q,"a":a})
        if cur_s and cur_q:
            secs.append({"section":cur_s,"qa_pairs":cur_q})
        return secs
    if len(df.columns)>=2:
        ca,cb = df.columns[0],df.columns[1]
        cur_s, cur_q = None, []
        for _,r in df.iterrows():
            va = str(r[ca]).strip() if pd.notna(r[ca]) else ""
            vb = str(r[cb]).strip() if pd.notna(r[cb]) else ""
            if not va: continue
            if not vb or vb.lower() in ["nan",""]:
                if cur_s and cur_q: secs.append({"section":cur_s,"qa_pairs":cur_q})
                cur_s = va; cur_q = []
            else:
                if not cur_s: cur_s = "1. General"
                cur_q.append({"q":va,"a":vb})
        if cur_s and cur_q: secs.append({"section":cur_s,"qa_pairs":cur_q})
        return secs
    return []

def load_all():
    jurs = {}
    for fp in sorted(glob.glob(os.path.join(MATRICES, "*.xlsx"))):
        nm = os.path.splitext(os.path.basename(fp))[0]
        nm = re.sub(r"^[\d.]+\s*-\s*","",nm)
        nm = re.sub(r"\s*-\s*Jurisdictional Summary$","",nm,flags=re.IGNORECASE).strip()
        d = parse_matrix(fp)
        if d: jurs[nm] = d
    return jurs

# ── WORD EXPORT ────────────────────────────────────
def export_word(name, sections):
    from docx import Document
    from docx.shared import Pt, Cm, Inches, RGBColor
    from docx.oxml.ns import qn
    from docx.oxml import OxmlElement

    doc = Document()
    sec = doc.sections[0]
    sec.page_width = Cm(21.0); sec.page_height = Cm(29.7)
    sec.top_margin = Inches(1); sec.bottom_margin = Inches(1)
    sec.left_margin = Inches(1); sec.right_margin = Inches(1)

    NV = RGBColor(0x00,0x20,0x5B)
    QR = RGBColor(0xC0,0x00,0x00)
    BK = RGBColor(0x00,0x00,0x00)

    def ar(p, txt, bold=False, italic=False, sz=11, clr=BK, fn="Calibri"):
        r = p.add_run(txt); r.bold=bold; r.italic=italic
        r.font.size=Pt(sz); r.font.color.rgb=clr; r.font.name=fn
        rPr = r._element.get_or_add_rPr()
        rF = rPr.makeelement(qn("w:rFonts"),{qn("w:ascii"):fn,qn("w:hAnsi"):fn,qn("w:cs"):fn})
        rPr.insert(0,rF)
        return r

    # Header
    hdr = sec.header; hdr.is_linked_to_previous = False
    hp = hdr.paragraphs[0] if hdr.paragraphs else hdr.add_paragraph()
    hp.clear()
    pPr = hp._p.get_or_add_pPr()
    tabs = OxmlElement("w:tabs")
    tab = OxmlElement("w:tab")
    tab.set(qn("w:val"),"right")
    tab.set(qn("w:pos"),str(int((sec.page_width.emu-sec.left_margin.emu-sec.right_margin.emu)*1440//914400)))
    tabs.append(tab); pPr.append(tabs)
    rp = hp.add_run()
    fc1 = OxmlElement("w:fldChar"); fc1.set(qn("w:fldCharType"),"begin"); rp._r.append(fc1)
    rp2 = hp.add_run()
    it = OxmlElement("w:instrText"); it.set(qn("xml:space"),"preserve"); it.text=" PAGE "; rp2._r.append(it)
    rp3 = hp.add_run()
    fc2 = OxmlElement("w:fldChar"); fc2.set(qn("w:fldCharType"),"end"); rp3._r.append(fc2)
    hp.add_run("\t")
    rd = hp.add_run(datetime.datetime.now().strftime("%B %Y"))
    rd.font.size=Pt(11); rd.font.name="Calibri"

    # Title
    pt = doc.add_paragraph()
    pt.paragraph_format.space_after = Pt(2)
    ar(pt,"Jurisdictional Summary \u2013 Legal Guidance for Business (",bold=True,sz=13,clr=NV)
    ar(pt,name,bold=True,italic=True,sz=13,clr=NV)
    ar(pt,")",bold=True,sz=13,clr=NV)

    doc.add_paragraph().paragraph_format.space_after = Pt(0)

    # Disclaimer
    pd2 = doc.add_paragraph()
    pd2.paragraph_format.space_after = Pt(6)
    ar(pd2,"Important: ",bold=True,italic=True,sz=10)
    ar(pd2,DISCLAIMER,italic=True,sz=10)

    doc.add_paragraph().paragraph_format.space_after = Pt(0)

    # Sections
    for sd in sections:
        ps = doc.add_paragraph()
        ps.paragraph_format.space_before = Pt(12)
        ps.paragraph_format.space_after = Pt(4)
        ar(ps,sd["section"],bold=True,sz=11)

        for qa in sd["qa_pairs"]:
            pq = doc.add_paragraph()
            pq.paragraph_format.space_before = Pt(4)
            pq.paragraph_format.space_after = Pt(2)
            ar(pq,"Q: ",bold=True,sz=11,clr=QR)
            ar(pq,qa["q"],bold=True,sz=11,clr=QR)

            lines = qa["a"].split("\n")
            first = True
            for ln in lines:
                ln = ln.strip()
                if not ln: continue
                if ln.startswith("- ") or ln.startswith("\u2022 "):
                    pb = doc.add_paragraph()
                    pb.paragraph_format.left_indent = Cm(1)
                    pb.paragraph_format.space_after = Pt(1)
                    ar(pb,ln,sz=11)
                elif first:
                    pa = doc.add_paragraph()
                    pa.paragraph_format.space_after = Pt(3)
                    ar(pa,"A: ",bold=True,sz=11)
                    ar(pa,ln,sz=11)
                    first = False
                else:
                    pc = doc.add_paragraph()
                    pc.paragraph_format.space_after = Pt(2)
                    ar(pc,ln,sz=11)
            if first:
                pa = doc.add_paragraph()
                pa.paragraph_format.space_after = Pt(3)
                ar(pa,"A: ",bold=True,sz=11)
                ar(pa,qa["a"].replace("\n"," "),sz=11)

    buf = io.BytesIO(); doc.save(buf); buf.seek(0)
    return buf

# ── PDF EXPORT ─────────────────────────────────────
def export_pdf(name, sections):
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.lib.units import cm, inch
    from reportlab.lib.colors import HexColor
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer
    from reportlab.lib.enums import TA_RIGHT

    buf = io.BytesIO()
    d = SimpleDocTemplate(buf,pagesize=A4,leftMargin=inch,rightMargin=inch,topMargin=inch,bottomMargin=inch)
    nv = HexColor("#00205B"); qr = HexColor("#C00000")
    ss = getSampleStyleSheet()
    sD = ParagraphStyle("D",parent=ss["Normal"],fontName="Helvetica",fontSize=11,alignment=TA_RIGHT)
    sT = ParagraphStyle("T",parent=ss["Normal"],fontName="Helvetica-Bold",fontSize=13,textColor=nv,spaceAfter=2)
    sDi = ParagraphStyle("Di",parent=ss["Normal"],fontName="Helvetica-Oblique",fontSize=10,spaceAfter=6,leading=14)
    sS = ParagraphStyle("S",parent=ss["Normal"],fontName="Helvetica-Bold",fontSize=11,spaceBefore=12,spaceAfter=4)
    sQ = ParagraphStyle("Q",parent=ss["Normal"],fontName="Helvetica-Bold",fontSize=11,textColor=qr,spaceBefore=4,spaceAfter=2,leading=14)
    sA = ParagraphStyle("A",parent=ss["Normal"],fontName="Helvetica",fontSize=11,spaceAfter=3,leading=14)
    sB = ParagraphStyle("B",parent=ss["Normal"],fontName="Helvetica",fontSize=11,leftIndent=1*cm,spaceAfter=1,leading=14)
    story = [Paragraph(datetime.datetime.now().strftime("%B %Y"),sD),Spacer(1,6)]
    story.append(Paragraph(f'<font name="Helvetica-Bold">Jurisdictional Summary \u2013 Legal Guidance for Business (</font><font name="Helvetica-BoldOblique">{name}</font><font name="Helvetica-Bold">)</font>',sT))
    story.append(Spacer(1,8))
    story.append(Paragraph(f'<b><i>Important: </i></b><i>{DISCLAIMER}</i>',sDi))
    story.append(Spacer(1,8))
    for sd in sections:
        story.append(Paragraph(sd["section"],sS))
        for qa in sd["qa_pairs"]:
            story.append(Paragraph(f'<b>Q: {qa["q"]}</b>',sQ))
            lines = qa["a"].split("\n")
            first = True
            for ln in lines:
                ln = ln.strip()
                if not ln: continue
                if ln.startswith("- "):
                    story.append(Paragraph(ln,sB))
                elif first:
                    story.append(Paragraph(f'<b>A: </b>{ln}',sA))
                    first = False
                else:
                    story.append(Paragraph(ln,sA))
            if first:
                story.append(Paragraph(f'<b>A: </b>{qa["a"]}',sA))
    def pn(c,d):
        c.saveState(); c.setFont("Helvetica",10)
        c.drawCentredString(A4[0]/2,0.5*inch,str(c.getPageNumber()))
        c.restoreState()
    d.build(story,onFirstPage=pn,onLaterPages=pn)
    buf.seek(0)
    return buf

# ── PPTX EXPORT ────────────────────────────────────
def export_pptx(name, sections):
    from pptx import Presentation
    from pptx.util import Inches, Pt
    from pptx.dml.color import RGBColor
    prs = Presentation()
    prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
    RD = RGBColor(0xE4,0x00,0x2B); WH = RGBColor(0xFF,0xFF,0xFF); DK = RGBColor(0x1A,0x1A,0x1A)
    sl = prs.slides.add_slide(prs.slide_layouts[6])
    b = sl.shapes.add_shape(1,Inches(0),Inches(0),prs.slide_width,Inches(2.5))
    b.fill.solid(); b.fill.fore_color.rgb = DK; b.line.fill.background()
    tx = sl.shapes.add_textbox(Inches(.5),Inches(.5),Inches(12),Inches(1.8))
    tf = tx.text_frame; tf.word_wrap = True
    p = tf.paragraphs[0]; p.text = f"Jurisdictional Summary: {name}"; p.font.size=Pt(32); p.font.bold=True; p.font.color.rgb=WH
    p2 = tf.add_paragraph(); p2.text = "Legal Guidance for Business"; p2.font.size=Pt(20); p2.font.color.rgb=RD
    p3 = tf.add_paragraph(); p3.text = datetime.datetime.now().strftime("%B %Y"); p3.font.size=Pt(16); p3.font.color.rgb=WH
    for sd in sections:
        sl = prs.slides.add_slide(prs.slide_layouts[6])
        b = sl.shapes.add_shape(1,Inches(0),Inches(0),prs.slide_width,Inches(1))
        b.fill.solid(); b.fill.fore_color.rgb=RD; b.line.fill.background()
        txH = sl.shapes.add_textbox(Inches(.5),Inches(.15),Inches(12),Inches(.7))
        pH = txH.text_frame.paragraphs[0]; pH.text=sd["section"]; pH.font.size=Pt(24); pH.font.bold=True; pH.font.color.rgb=WH
        txC = sl.shapes.add_textbox(Inches(.5),Inches(1.2),Inches(12),Inches(5.8))
        tfC = txC.text_frame; tfC.word_wrap = True; first=True
        for qa in sd["qa_pairs"]:
            pq = tfC.add_paragraph() if not first else tfC.paragraphs[0]
            pq.space_before = Pt(8)
            rq = pq.add_run(); rq.text=f"Q: {qa['q']}"; rq.font.size=Pt(13); rq.font.bold=True; rq.font.color.rgb=DK
            pa = tfC.add_paragraph()
            ra = pa.add_run(); ra.text=f"A: {qa['a'][:300]}"; ra.font.size=Pt(11)
            first = False
    buf = io.BytesIO(); prs.save(buf); buf.seek(0)
    return buf

# ── MAIN ───────────────────────────────────────────
def main():
    with st.sidebar:
        st.markdown('''<div class="sb-logo"><div class="lt">ADCB<span class="tri"></span></div><div class="sub">Navigator Tool \u2022 GM Legal</div></div>''', unsafe_allow_html=True)
        st.markdown('<div class="sb-st">\u25B8 Navigation</div>', unsafe_allow_html=True)
        page = st.radio("N",[
            "\U0001F4CB Jurisdiction Summary",
            "\u2696\uFE0F Compare Jurisdictions",
            "\U0001F4AC Ask Copilot"
        ], label_visibility="collapsed")
        st.divider()
        st.markdown('<div class="sb-st">\u25B8 Upload Matrix</div>', unsafe_allow_html=True)
        up = st.file_uploader("U", type=["xlsx"], label_visibility="collapsed")
        if up:
            with open(os.path.join(MATRICES,up.name),"wb") as f: f.write(up.getbuffer())
            st.success(f"\u2713 {up.name}"); st.rerun()
        st.divider()
        jurs = load_all()
        st.markdown(f'<div class="sb-st">\u25B8 Loaded ({len(jurs)})</div>', unsafe_allow_html=True)
        for nm,ss2 in jurs.items():
            tq = sum(len(s["qa_pairs"]) for s in ss2)
            st.markdown(f'<div class="sb-item">{nm} ({tq} Q&As)</div>', unsafe_allow_html=True)
        st.divider()
        st.caption("Confidential \u2014 For internal use only")

    if not jurs: jurs = load_all()

    st.markdown('''<div class="adcb-header"><h1><span class="tri"></span>Jurisdictional Navigator Summary Tool</h1><p>Analyse cross-border regulatory matrices \u2022 Generate summaries \u2022 Compare jurisdictions \u2022 GM Legal</p></div>''', unsafe_allow_html=True)

    if "Summary" in page:
        if not jurs:
            st.warning("No matrices found. Upload .xlsx files via the sidebar.")
            return
        st.markdown('<div class="adcb-bar">\U0001F4CB Jurisdiction Summary</div>', unsafe_allow_html=True)
        st.markdown("Select a jurisdiction to view the full regulatory Q&A summary.")
        c1,c2 = st.columns([3,1])
        with c1: sel = st.selectbox("J", sorted(jurs.keys()), label_visibility="collapsed")
        with c2: go = st.button("\U0001F50D Generate Summary", use_container_width=True)
        if sel and go:
            secs = jurs[sel]
            tq = sum(len(s["qa_pairs"]) for s in secs)
            m1,m2,m3 = st.columns(3)
            with m1: st.markdown(f'<div class="adcb-mc"><div class="lbl">Jurisdiction</div><div class="val">{sel}</div></div>', unsafe_allow_html=True)
            with m2: st.markdown(f'<div class="adcb-mc"><div class="lbl">Q&A Pairs</div><div class="val">{tq}</div></div>', unsafe_allow_html=True)
            with m3: st.markdown(f'<div class="adcb-mc"><div class="lbl">Sections</div><div class="val">{len(secs)}</div></div>', unsafe_allow_html=True)
            st.markdown(f'''<div class="adcb-card"><span style="font-size:18px;font-weight:700;color:#00205B;">Jurisdictional Summary \u2013 Legal Guidance for Business (<em>{sel}</em>)</span><span style="float:right;font-size:13px;color:#888;">{datetime.datetime.now().strftime("%B %Y")}</span></div>''', unsafe_allow_html=True)
            st.markdown(f'<div class="disc"><strong>Important:</strong> {DISCLAIMER}</div>', unsafe_allow_html=True)
            for sd in secs:
                st.markdown(f'<div class="q-hdr">{sd["section"]}</div>', unsafe_allow_html=True)
                for qa in sd["qa_pairs"]:
                    st.markdown(f'<div class="q-q">Q: {qa["q"]}</div>', unsafe_allow_html=True)
                    lines = qa["a"].split("\n")
                    parts = []
                    for ln in lines:
                        ln = ln.strip()
                        if not ln: continue
                        if ln.startswith("- "): parts.append(f'<div class="q-bul">{ln}</div>')
                        else: parts.append(ln)
                    ah = "<br>".join(parts) if parts else qa["a"]
                    if parts and not parts[0].startswith("<div"):
                        ah = f"<strong>A:</strong> {ah}"
                    else:
                        ah = f"<strong>A:</strong><br>{ah}"
                    st.markdown(f'<div class="q-a">{ah}</div>', unsafe_allow_html=True)
            st.markdown('<div class="adcb-bar">\U0001F4E5 Export Options</div>', unsafe_allow_html=True)
            cw,cp,cpp = st.columns(3)
            with cw:
                st.download_button("\U0001F4C4 Word (.docx)", export_word(sel,secs), f"Jurisdictional Summary - {sel}.docx", "application/vnd.openxmlformats-officedocument.wordprocessingml.document", use_container_width=True)
            with cp:
                st.download_button("\U0001F4D5 PDF (.pdf)", export_pdf(sel,secs), f"Jurisdictional Summary - {sel}.pdf", "application/pdf", use_container_width=True)
            with cpp:
                st.download_button("\U0001F4CA PowerPoint (.pptx)", export_pptx(sel,secs), f"Jurisdictional Summary - {sel}.pptx", "application/vnd.openxmlformats-officedocument.presentationml.presentation", use_container_width=True)

    elif "Compare" in page:
        st.markdown('<div class="adcb-bar">\u2696\uFE0F Compare Jurisdictions</div>', unsafe_allow_html=True)
        if len(jurs)<2:
            st.warning("Need at least 2 jurisdictions."); return
        jl = sorted(jurs.keys())
        c1,c2 = st.columns(2)
        with c1: j1 = st.selectbox("J1",jl,index=0)
        with c2: j2 = st.selectbox("J2",jl,index=min(1,len(jl)-1))
        if st.button("\U0001F50D Compare", use_container_width=True):
            if j1==j2: st.warning("Select two different jurisdictions."); return
            s1 = {s["section"]:s["qa_pairs"] for s in jurs[j1]}
            s2 = {s["section"]:s["qa_pairs"] for s in jurs[j2]}
            for sec in list(dict.fromkeys(list(s1)+list(s2))):
                st.markdown(f'<div class="q-hdr">{sec}</div>', unsafe_allow_html=True)
                ca,cb = st.columns(2)
                with ca:
                    st.markdown(f'<strong style="color:#E4002B;">\u25B8 {j1}</strong>', unsafe_allow_html=True)
                    for qa in s1.get(sec,[]):
                        st.markdown(f'<div class="q-q">Q: {qa["q"]}</div>', unsafe_allow_html=True)
                        st.markdown(f'<div class="q-a"><strong>A:</strong> {qa["a"]}</div>', unsafe_allow_html=True)
                    if not s1.get(sec): st.caption("Not covered")
                with cb:
                    st.markdown(f'<strong style="color:#E4002B;">\u25B8 {j2}</strong>', unsafe_allow_html=True)
                    for qa in s2.get(sec,[]):
                        st.markdown(f'<div class="q-q">Q: {qa["q"]}</div>', unsafe_allow_html=True)
                        st.markdown(f'<div class="q-a"><strong>A:</strong> {qa["a"]}</div>', unsafe_allow_html=True)
                    if not s2.get(sec): st.caption("Not covered")

    elif "Copilot" in page:
        st.markdown('<div class="adcb-bar">\U0001F4AC Ask Copilot</div>', unsafe_allow_html=True)
        jf = st.selectbox("Filter",["All Jurisdictions"]+sorted(jurs.keys()))
        if "chat" not in st.session_state:
            st.session_state.chat = [{"role":"assistant","content":"Hello! Ask me about cross-border jurisdictional requirements.\n\nTry: *What are the licensing requirements in Switzerland?*"}]
        for m in st.session_state.chat:
            with st.chat_message(m["role"]): st.markdown(m["content"])
        if pr := st.chat_input("Ask a question..."):
            st.session_state.chat.append({"role":"user","content":pr})
            with st.chat_message("user"): st.markdown(pr)
            res = []
            ts = pr.lower().split()
            tgs = jurs.keys() if jf=="All Jurisdictions" else [jf]
            for jn in tgs:
                for sd in jurs.get(jn,[]):
                    for qa in sd["qa_pairs"]:
                        txt = f"{sd['section']} {qa['q']} {qa['a']}".lower()
                        sc = sum(1 for t in ts if t in txt)
                        if sc>0: res.append({"j":jn,"s":sd["section"],"q":qa["q"],"a":qa["a"],"sc":sc})
            res.sort(key=lambda x:x["sc"],reverse=True)
            top = res[:5]
            if top:
                rp = [f"Found **{len(res)}** results:\n"]
                for i,r in enumerate(top,1):
                    rp.append(f"**{i}. {r['j']} \u2014 {r['s']}**\n**Q:** {r['q']}\n**A:** {r['a'][:400]}{'...' if len(r['a'])>400 else ''}\n")
                resp = "\n".join(rp)
            else:
                resp = "No matches. Try rephrasing."
            st.session_state.chat.append({"role":"assistant","content":resp})
            with st.chat_message("assistant"): st.markdown(resp)

    st.markdown('<div class="adcb-ft">ADCB \u2014 Abu Dhabi Commercial Bank PJSC \u2014 Confidential \u2014 For internal use only</div>', unsafe_allow_html=True)

if __name__ == "__main__":
    main()
