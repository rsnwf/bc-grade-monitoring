import io
from datetime import date
import pandas as pd
import streamlit as st
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE

st.set_page_config(page_title="CTQ Weekly Report Deck Builder", page_icon="📊", layout="wide")
st.title("CTQ Weekly Report Deck Builder")
st.caption("Build an audit summary, monitor monthly performance, and export an editable PowerPoint.")

DEFAULT_Q = {
 "Q1": "Define CTQ requirements and critical product/process risks.",
 "Q2": "Verify CTQ control measures are implemented at the process.",
 "Q3": "Verify CTQ documents and supporting records are available.",
 "Q4": "Confirm CTQ monitoring and escalation are effective.",
 "Q5": "Memastikan seluruh departemen terkait memiliki akses terhadap dokumen CTQ.",
 "Q6": "Manajemen Visual di Lapangan: dokumen CTQ dipajang di tempat yang jelas.",
 "Q7": "Personel Lapangan memahami isu CTQ.",
 "Q8": "Catatan pelatihan personel lapangan dan status implementasi terkini.",
 "Q9": "Kesiapan dokumen proses kunci: BSOM, SOP, standar inspeksi (EVS, PB), dan instruksi kerja.",
 "Q10": "Pengambilan sampel komponen (Audit Komponen).",
 "Q11": "Meninjau catatan cacat (defect) dari hasil inspeksi lapangan.",
 "Q12": "Melakukan analisis statistik yang komprehensif terhadap cacat yang ditemukan.",
 "Q13": "Inspeksi sepatu jadi (Audit Produk Jadi)."
}
if "records" not in st.session_state: st.session_state.records = []
if "monthly" not in st.session_state:
    st.session_state.monthly = [{"Month":m,"Pass Rate (%)":v,"Point Audit":p} for m,v,p in [
        ("June",74,3),("July",74,3),("Aug",74,3),("Sept",73,3),("Oct",77,4),("Nov",80,5),("Dec",75,4)]]

tab1, tab2, tab3 = st.tabs(["1. Audit input", "2. Performance dashboard", "3. Export PowerPoint"])
with tab1:
    st.subheader("Audit information")
    c1,c2,c3 = st.columns(3)
    with c1:
        audit_date = st.date_input("Audit date", value=date.today())
        building = st.selectbox("Building", ["A","B","C","D"])
    with c2:
        line = st.text_input("Line / area", placeholder="e.g. A3")
        auditor = st.text_input("Auditor / PIC", placeholder="Auditor name")
    with c3:
        department = st.selectbox("Department", ["Production","QC","Other"])
        report_period = st.text_input("Report period", placeholder="e.g. December 2026 – W2")
    st.subheader("CTQ audit checklist (Q1–Q13)")
    st.caption("Edit any criterion to match your approved CTQ audit standard. Tick YES when compliant.")
    answers = {}
    cols = st.columns(2)
    for i,(q,default) in enumerate(DEFAULT_Q.items()):
        with cols[i%2]:
            criterion = st.text_input(q+" criterion", value=default, key="criterion_"+q)
            yes = st.checkbox(q+" – YES / compliant", value=False, key="yes_"+q)
            answers[q] = {"criterion":criterion,"yes":yes}
    total_yes = sum(1 for a in answers.values() if a["yes"])
    total_q = len(answers)
    score = total_yes/total_q*100
    st.metric("Calculated audit score", f"{score:.1f}%", f"{total_yes}/{total_q} YES")
    findings = st.text_area("Key findings / observations", placeholder="Describe gaps, defects, or missed requirements...")
    actions = st.text_area("Corrective action / Kaizen", placeholder="Describe containment, corrective action, owner, and due date...")
    if st.button("Add audit record", type="primary"):
        if not line.strip():
            st.error("Please enter a line / area before saving.")
        else:
            st.session_state.records.append({
                "date":str(audit_date),"building":building,"line":line.strip(),"auditor":auditor,
                "department":department,"period":report_period,"yes":total_yes,"total":total_q,
                "score":round(score,1),"answers":answers,"findings":findings,"actions":actions
            })
            st.success("Audit record added to this session.")
    st.info("Session storage only: records are not sent to a central database and may be cleared when the session ends. Export your PowerPoint before closing.")

with tab2:
    st.subheader("Audit performance")
    records = st.session_state.records
    if records:
        df = pd.DataFrame([{k:r[k] for k in ["date","building","line","auditor","score","yes","total","findings","actions"]} for r in records])
        a,b,c = st.columns(3)
        a.metric("Audit records",len(df))
        b.metric("Average score",f"{df.score.mean():.1f}%")
        c.metric("YES responses",f"{int(df.yes.sum())}/{int(df.total.sum())}")
        st.dataframe(df, use_container_width=True, hide_index=True)
        st.bar_chart(df.groupby("building")["score"].mean())
    else:
        st.info("Add audit records in the Audit input tab to populate this dashboard.")
    st.subheader("Monthly performance (editable)")
    mdf = pd.DataFrame(st.session_state.monthly)
    edited = st.data_editor(mdf, num_rows="dynamic", use_container_width=True, key="monthly_editor")
    if st.button("Save monthly performance"):
        st.session_state.monthly = edited.to_dict("records")
        st.success("Monthly performance updated.")

def make_deck(records, monthly, title, period):
    prs = Presentation()
    prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
    navy=RGBColor(20,48,82); blue=RGBColor(31,104,166); pale=RGBColor(232,241,249); white=RGBColor(255,255,255); gray=RGBColor(86,103,121)
    def add_text(slide,x,y,w,h,text,size=14,bold=False,color=navy,align=PP_ALIGN.LEFT):
        box=slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tf=box.text_frame; tf.word_wrap=True; tf.margin_left=Inches(.06); tf.margin_right=Inches(.06)
        tf.margin_top=Inches(.03); tf.margin_bottom=Inches(.03)
        p=tf.paragraphs[0]; p.alignment=align
        r=p.add_run(); r.text=str(text); r.font.name="Aptos"; r.font.size=Pt(size); r.font.bold=bold; r.font.color.rgb=color
        return box
    def header(slide,sub):
        slide.background.fill.solid(); slide.background.fill.fore_color.rgb=white
        add_text(slide,.5,.25,12,.45,title,24,True,navy)
        add_text(slide,.52,.78,12,.25,sub,10,False,gray)
        bar=slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(.5), Inches(1.12), Inches(12.3), Inches(.04))
        bar.fill.solid(); bar.fill.fore_color.rgb=blue; bar.line.fill.background()
    # Slide 1: executive summary
    s=prs.slides.add_slide(prs.slide_layouts[6]); header(s,f"{period} | CTQ Weekly Audit Summary")
    avg=sum(r["score"] for r in records)/len(records) if records else 0
    yes=sum(r["yes"] for r in records); total=sum(r["total"] for r in records)
    kpis=[("AUDIT RECORDS",len(records)),("AVERAGE SCORE",f"{avg:.1f}%"),("YES RESPONSES",f"{yes}/{total}")]
    for i,(lab,val) in enumerate(kpis):
        x=.65+i*4.15
        sh=s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(1.45), Inches(3.75), Inches(1.05))
        sh.fill.solid(); sh.fill.fore_color.rgb=pale; sh.line.fill.background()
        add_text(s,x+.12,1.55,3.5,.25,lab,10,True,blue)
        add_text(s,x+.12,1.86,3.5,.45,val,22,True,navy)
    add_text(s,.7,2.85,5.5,.35,"BUILDING PERFORMANCE",15,True,navy)
    if records:
        byb={}
        for r in records: byb.setdefault(r["building"],[]).append(r["score"])
        for i,(b,vals) in enumerate(sorted(byb.items())):
            y=3.35+i*.55
            add_text(s,.8,y,.9,.25,"Building "+b,11,True,navy)
            bg=s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(2), Inches(y+.03), Inches(3.6), Inches(.18))
            bg.fill.solid(); bg.fill.fore_color.rgb=pale; bg.line.fill.background()
            fg=s.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(2), Inches(y+.03), Inches(3.6*sum(vals)/len(vals)/100), Inches(.18))
            fg.fill.solid(); fg.fill.fore_color.rgb=blue; fg.line.fill.background()
            add_text(s,5.7,y,.8,.25,f"{sum(vals)/len(vals):.1f}%",10,True,navy)
    else: add_text(s,.8,3.5,5,.5,"No audit records entered.",12,False,gray)
    add_text(s,7,2.85,5.5,.35,"KEY FINDINGS & ACTIONS",15,True,navy)
    summary=[]
    for r in records:
        if r["findings"]: summary.append("• "+r["building"]+" / "+r["line"]+": "+r["findings"])
    add_text(s,7,3.3,5.5,1.45,"\n".join(summary[:7]) or "No findings entered.",10,False,gray)
    actions=[]
    for r in records:
        if r["actions"]: actions.append("• "+r["building"]+" / "+r["line"]+": "+r["actions"])
    add_text(s,7,4.9,5.5,1.4,"\n".join(actions[:6]) or "No corrective actions entered.",10,False,gray)
    # Slide 2: detailed checklist for each audit
    for r in records:
        s=prs.slides.add_slide(prs.slide_layouts[6]); header(s,f'{r["date"]} | Building {r["building"]} | {r["line"]} | Auditor: {r["auditor"]}')
        add_text(s,.7,1.35,5,.35,f'AUDIT SCORE: {r["score"]:.1f}%  ({r["yes"]}/{r["total"]} YES)',16,True,blue)
        y=1.9
        for q,a in r["answers"].items():
            status="YES" if a["yes"] else "NO"
            add_text(s,.8,y,.7,.26,q,11,True,navy)
            add_text(s,1.5,y,9.6,.35,a["criterion"],10,False,gray)
            add_text(s,11.4,y,1,.25,status,10,True,blue if a["yes"] else RGBColor(190,55,55))
            y+=.38
        add_text(s,.8,6.95,11.8,.28,"Findings: "+(r["findings"] or "None entered"),9,False,gray)
    # Final slide: monthly performance
    s=prs.slides.add_slide(prs.slide_layouts[6]); header(s,"Monthly CTQ Performance | Pass Rate & Point Audit")
    mdf=pd.DataFrame(monthly)
    if len(mdf) and "Month" in mdf and "Pass Rate (%)" in mdf:
        cd=CategoryChartData(); cd.categories=[str(x) for x in mdf["Month"]]
        cd.add_series("Pass Rate (%)",[float(x) for x in mdf["Pass Rate (%)"]])
        chart=s.shapes.add_chart(XL_CHART_TYPE.LINE, Inches(.8), Inches(1.6), Inches(8), Inches(4.6), cd).chart
        chart.has_legend=False; chart.value_axis.minimum_scale=0; chart.value_axis.maximum_scale=100
        chart.value_axis.tick_labels.font.size=Pt(9); chart.category_axis.tick_labels.font.size=Pt(9)
    add_text(s,9.2,1.8,3.2,.5,"POINT AUDIT",14,True,navy)
    if len(mdf):
        for i,row in mdf.iterrows():
            add_text(s,9.2,2.35+i*.42,1.2,.25,str(row.get("Month","")),10,False,gray)
            add_text(s,10.5,2.35+i*.42,1.4,.25,str(row.get("Point Audit","")),10,True,blue)
    out=io.BytesIO(); prs.save(out); out.seek(0); return out

with tab3:
    st.subheader("Generate editable PowerPoint")
    deck_title = st.text_input("Presentation title", "CTQ Weekly Report")
    period = st.text_input("Reporting period", "December 2026 – W2")
    if st.button("Generate PowerPoint", type="primary"):
        ppt = make_deck(st.session_state.records, st.session_state.monthly, deck_title, period)
        st.download_button("Download CTQ Weekly Report.pptx", data=ppt,
                           file_name="CTQ_Weekly_Report.pptx",
                           mime="application/vnd.openxmlformats-officedocument.presentationml.presentation")
    st.caption("The generated deck includes an executive summary, one detailed checklist slide per audit record, and monthly performance.")
