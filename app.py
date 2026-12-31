from __future__ import annotations
import io, json, os, re, zipfile
from datetime import datetime
import pandas as pd
import streamlit as st
import tracker_engine as engine
from xlsx_utils import read_tracker, export_workbook, HEADERS
from tracker_engine import row_to_values

st.set_page_config(page_title='Credit Ratings Tracker', page_icon='📊', layout='wide')
st.markdown('''<style>
.block-container{padding-top:1.5rem;max-width:1500px}.hero{padding:22px 26px;border:1px solid #d9dee7;border-radius:12px;background:linear-gradient(115deg,#101c32,#233d5d);color:white;margin-bottom:18px}.hero h1{font-size:30px;margin:0}.hero p{color:#d8e3f0;margin:6px 0 0}.metric{border:1px solid #dfe4eb;border-radius:10px;padding:12px 16px;background:#fff}.small{color:#667085;font-size:12px}
</style>''',unsafe_allow_html=True)
st.markdown('<div class="hero"><h1>Credit Ratings Tracker</h1><p>Daily agency-email review · instrument-level decisions · controlled Excel export</p></div>',unsafe_allow_html=True)

RULES = [
('Assignments included','NCDs / proposed NCDs, debentures, bonds, commercial paper, CCDs, subordinated debt, Tier II and perpetual bonds, MLDs, eligible structured debt and additional/enhanced amounts.'),
('Routine bank debt','Routine bank loan / bank-facility assignments are excluded. Bank-facility downgrades are assessed under the downgrade rule.'),
('Downgrades included','Only a genuine downgrade whose previous rating was investment grade (BBB− or above, or A3 or above on the short-term scale), including BBB− → BB+ fallen-angel transition.'),
('Downgrades excluded','Downgrades that started below BBB− / A3, upgrades, reaffirmations alone, outlook/watch changes alone, standalone INC, and withdrawals alone.'),
('Issuer operating status','If the issuer is not operating / is non-operational, do not automatically include it. Flag the case for reviewer confirmation.'),
('Rating reaffirmation','A reaffirmation by itself is excluded. If the same issuer/instrument has a separate eligible downgrade action, assess that downgrade independently.'),
('India Ratings','Check the relevant release and annexure. Do not treat macro newsletters as rating actions. Apply the minimum-condition / annexure requirement before accepting an entry.'),
('Research scope','Corporate debt instruments: debentures, bonds and commercial paper. Bank debt is ignored for assignment screening.'),
('Remarks','Use the agency rationale, capture the actual downgrade driver and preserve any Issuer Not Cooperating (INC) status. Do not invent a rationale.'),
('Source completeness','Every issuer/instrument entry in every uploaded email must be accounted for: eligible, excluded, duplicate, or needs review. A failed link is never silently skipped.')]

with st.sidebar:
    st.header('Workflow')
    st.caption('1. Load master workbook\n2. Upload all agency emails\n3. Process and inspect every entry\n4. Export reviewed workbook')
    with st.expander('Tracking rules',expanded=False):
        for h,d in RULES: st.markdown(f'**{h}**  \n{d}')
    st.divider()
    st.caption('Privacy: files are processed by the app host. Do not upload confidential material unless your organisation permits this hosting arrangement.')

if 'master_bytes' not in st.session_state: st.session_state.master_bytes=None
if 'master_rows' not in st.session_state: st.session_state.master_rows=[]
if 'results' not in st.session_state: st.session_state.results=None

c1,c2=st.columns([1,1])
with c1:
    st.subheader('1 · Master tracker')
    master=st.file_uploader('Upload current Ratings Tracker.xlsx',type=['xlsx'],key='master')
    if master:
        try:
            b=master.getvalue(); parsed=read_tracker(b)
            st.session_state.master_bytes=b; st.session_state.master_rows=parsed['rows']
            st.success(f"Loaded {len(parsed['rows']):,} existing records. Original workbook will remain untouched.")
        except Exception as e: st.error(f'Master workbook validation failed: {e}')
    elif st.session_state.master_bytes:
        st.success(f"Master loaded: {len(st.session_state.master_rows):,} existing records")
    else: st.info('Upload the master workbook to enable reliable duplicate checks and master export.')
with c2:
    st.subheader('2 · Agency emails and releases')
    uploads=st.file_uploader('Upload all daily emails / releases',type=['msg','eml','pdf','docx','xlsx','txt','html','htm'],accept_multiple_files=True,key='emails')
    st.caption('Supports Outlook .msg, .eml, PDF, DOCX, XLSX, TXT and HTML. Upload every agency email for the day, including newsletters, so non-rating emails are explicitly logged.')

st.divider()
if st.button('▶ Process all uploaded emails',type='primary',use_container_width=True,disabled=not uploads):
    if not st.session_state.master_bytes: st.warning('Upload the master workbook first for duplicate control and correct enrichment.')
    else:
        items=[]; parse_errors=[]
        bar=st.progress(0,text='Reading uploaded emails…')
        for i,f in enumerate(uploads):
            try:
                item,_=engine.parse_file(f); items.append(item)
            except Exception as e: parse_errors.append({'source':f.name,'subject':'','email_date':'','url':'','status':'Could not read source','missing':'','research_url':'','notes':str(e)})
            bar.progress((i+1)/len(uploads),text=f'Read {i+1} of {len(uploads)} files')
        with st.spinner('Following agency links and checking each identified rating entry. This can take a few minutes…'):
            rows,logs,file_status=engine.process_items(items,st.session_state.master_rows,auto_research=False)
        logs.extend(parse_errors)
        st.session_state.results={'rows':rows,'logs':logs,'files':file_status,'uploaded_names':[x.name for x in uploads]}
        st.success(f'Processed {len(items)} readable email(s), {len(rows)} candidate row(s), {len(logs)} audit item(s).')

res=st.session_state.results
if res:
    rows=res['rows']; logs=res['logs']
    st.subheader('3 · Batch control totals')
    statuses=[r.get('_status','') for r in rows]
    def n(s): return sum(x==s for x in statuses)
    cards=st.columns(5)
    for col,label,val in zip(cards,['Eligible','Needs review','Possible duplicate','Skipped duplicate','Out of scope'],[n('Eligible'),n('Needs review'),n('Possible duplicate'),n('Skipped exact duplicate'),sum(x.get('status')=='Out of scope' for x in logs)]):
        with col: st.markdown(f'<div class="metric"><div class="small">{label}</div><div style="font-size:26px;font-weight:700">{val}</div></div>',unsafe_allow_html=True)
    st.caption('A candidate is exportable only after review. “Needs review” and possible duplicates are never appended automatically.')
    tab1,tab2,tab3=st.tabs(['Candidate rows','Email / entry audit','Source files'])
    with tab1:
        df=pd.DataFrame([dict(zip(HEADERS,row_to_values(r)))|{'Decision':r.get('_status',''),'Decision reason':r.get('_reason',''),'Source':r.get('_source',''),'Rationale URL':r.get('_url','')} for r in rows])
        if df.empty: st.info('No candidate rows were extracted. Review the audit tab for each source disposition.')
        else:
            st.markdown('**Review and edit before export**')
            df['Approve']=[r.get('_status')=='Eligible' for r in rows]
            edited=st.data_editor(df, use_container_width=True, hide_index=True, num_rows='fixed',
                column_config={'Approve':st.column_config.CheckboxColumn('Approve for export',help='Only checked rows are appended.'),
                               'Rationale URL':st.column_config.LinkColumn('Rationale URL',display_text='Open source')},
                disabled=['Decision reason','Source','Rationale URL'], key='ratings_review_editor')
            selected_ids=set()
            for i,record in edited.iterrows():
                for field in HEADERS:
                    rows[i][field]=record.get(field,'')
                if bool(record.get('Approve',False)):
                    rows[i]['_approved']=True; selected_ids.add(i)
                else: rows[i]['_approved']=False
            st.caption(f'{len(selected_ids)} row(s) selected. Edit any extracted field directly in the table. Confirm issuer, instrument, amount, current rating and rationale against the original agency release.')
    with tab2:
        ldf=pd.DataFrame(logs)
        if not ldf.empty:
            st.dataframe(ldf.rename(columns={'source':'Source file','subject':'Email subject','email_date':'Email date','url':'Rationale URL','status':'Audit status','missing':'Missing fields','research_url':'Research URL','notes':'Reason / notes'}),use_container_width=True,hide_index=True)
        else: st.info('No audit records returned.')
    with tab3:
        st.dataframe(pd.DataFrame(res['files']),use_container_width=True,hide_index=True)
        st.caption('The audit should account for every uploaded file, including non-rating newsletters and unreadable attachments.')

    st.divider(); st.subheader('4 · Export')
    approved=[r for r in rows if r.get('_approved')]
    if not approved: st.warning('Select at least one reviewed row to export.')
    else:
        # Carry all audit decisions into the Review Log, including excluded and non-rating sources.
        log_export=[]
        for x in logs:
            log_export.append({'source':x.get('source',''),'subject':x.get('subject',''),'email_date':x.get('email_date',''),'url':x.get('url',''),'status':x.get('status',''),'missing':x.get('missing',''),'research_url':x.get('research_url',''),'notes':x.get('notes','')})
        for r in rows:
            log_export.append({'source':r.get('_source',''),'subject':r.get('_subject',''),'email_date':r.get('Date',''),'url':r.get('_url',''),'status':r.get('_status',''),'missing':'','research_url':'','notes':r.get('_reason','')})
        try:
            out=export_workbook(st.session_state.master_bytes,[row_to_values(r) for r in approved],log_export,daily=False)
            st.download_button('⬇ Download updated master tracker (.xlsx)',out,file_name=f"Ratings_Tracker_Updated_{datetime.now().strftime('%d-%b-%Y')}.xlsx",mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',type='primary',use_container_width=True)
        except Exception as e: st.error(f'Export failed safely: {e}')

st.divider()
st.caption('Control principle: no automatic append of uncertain cases. Review Log retains excluded actions, unreadable sources, and missing-data reasons.')
