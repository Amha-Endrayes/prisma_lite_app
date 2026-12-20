"""Launch with: streamlit run app.py"""
import json
from datetime import date

import streamlit as st

from review_engine import (
    discover, deduplicate, review_counts,
    SCREENING_OPTIONS, ELIGIBILITY_OPTIONS,
)
from exporter import markdown_text, workbook_bytes

st.set_page_config(page_title='PRISMA Lite — Literature Review Assistant', page_icon='📚', layout='wide')
st.title('📚 PRISMA Lite')
st.caption('Version 1.1 — Microsoft Excel export compatibility update')
st.caption('Scholarly discovery → deduplication → assisted screening → editable evidence workbook + Markdown abstracts')
st.info('The app AUTOMATES discovery and preliminary ranking. PRISMA 2020 requires documented human review, full-text appraisal and reporting before a review is final.')

with st.sidebar:
    st.header('Research setup')
    with st.form('search_form'):
        topic = st.text_area('Research topic', 'Machine learning predictive maintenance of fused filament fabrication 3D printers using non-optical telemetry', height=105)
        this_year = date.today().year
        start_year = st.number_input('From publication year', min_value=1900, max_value=this_year, value=max(2015,this_year-10))
        end_year = st.number_input('Through publication year', min_value=1900, max_value=this_year, value=this_year)
        source_limit = st.slider('Maximum records per source', min_value=20, max_value=300, value=80, step=20)
        openalex = st.checkbox('Search OpenAlex', value=True)
        crossref = st.checkbox('Search Crossref', value=True)
        custom_queries = st.text_area('Optional: one custom search query per line', '', height=95, help='Leave empty to search your topic as written.')
        with st.expander('Optional API details'):
            openalex_key = st.text_input('OpenAlex API key (free; optional)', type='password', help='OpenAlex works anonymously for casual use; a free key gives a larger daily budget.')
            email = st.text_input('Email for Crossref polite pool (optional)', placeholder='researcher@university.edu')
        launch = st.form_submit_button('🔎 Search scholarly literature', type='primary', use_container_width=True)

    st.divider()
    st.markdown('**About data quality**')
    st.caption('Crossref and OpenAlex provide bibliographic metadata. Neither can guarantee complete coverage, accessible full text, valid failure labels, or study-level risk-of-bias judgments.')
    st.markdown('[PRISMA 2020 guidelines](https://www.prisma-statement.org/prisma-2020)')

if 'records' not in st.session_state:
    st.session_state.records = []
    st.session_state.raw = []
    st.session_state.logs = []
    st.session_state.duplicates = []
    st.session_state.topic = ''
    st.session_state.settings = {}

if launch:
    if not topic.strip() or int(start_year) > int(end_year):
        st.error('Please provide a topic and a valid year range.')
    else:
        with st.spinner('Retrieving metadata from the selected sources…'):
            try:
                raw, logs = discover(topic.strip(), custom_queries, int(start_year), int(end_year), int(source_limit), openalex, crossref, openalex_key, email)
                records, duplicates = deduplicate(topic.strip(), raw)
                st.session_state.update({
                    'topic':topic.strip(), 'records':records, 'raw':raw,
                    'logs':logs,'duplicates':duplicates,
                    'settings':{'start_year':int(start_year),'end_year':int(end_year),'limit':int(source_limit)},
                })
                errors = [f"{l['source']}: {l['error']}" for l in logs if l.get('error')]
                if errors:
                    st.warning('Some searches failed: ' + ' | '.join(errors))
                elif not records:
                    st.warning('No papers were returned. Try a shorter topic or a different search query.')
                else:
                    st.success(f'Found {len(raw)} raw records → {len(records)} unique papers after deduplication.')
            except Exception as e:
                st.error(f'Search failed: {e}')

# Optional local restoration of a previously downloaded review-state JSON.
with st.expander('Restore an earlier review session (optional)'):
    uploaded = st.file_uploader('Upload review_state.json', type=['json'])
    if uploaded is not None and st.button('Load saved review state'):
        try:
            state = json.load(uploaded)
            if not isinstance(state.get('records'),list) or not isinstance(state.get('logs'),list):
                raise ValueError('Missing records or search logs')
            st.session_state.update({k:state.get(k,st.session_state.get(k)) for k in ('topic','records','logs','raw','duplicates','settings')})
            st.success('Review state loaded.')
            st.rerun()
        except Exception as exc:
            st.error(f'Could not load file: {exc}')

records = st.session_state.records
if records:
    counts = review_counts(records,len(st.session_state.raw),len(st.session_state.duplicates))
    c1,c2,c3,c4,c5 = st.columns(5)
    c1.metric('Retrieved records',counts['retrieved_records'])
    c2.metric('Duplicates',counts['duplicates_removed'])
    c3.metric('Unique papers',counts['unique_records'])
    c4.metric('Pending review',counts['pending_title_abstract'])
    c5.metric('Included after full text',counts['confirmed_included'])

    st.subheader('1. Preliminary shortlist')
    st.caption('Scores use title/abstract keyword overlap. They are meant to prioritize reading, not declare formal inclusion or research quality.')
    display_rows=[]
    for p in records:
        display_rows.append({
            'ID':p['id'], 'Score':p['relevance_score'],'Year':p.get('year'),
            'Title':p.get('title'), 'DOI':p.get('doi'), 'Abstract?':'Yes' if p.get('abstract') else 'No',
            'Screening':p.get('screening_decision'), 'Full text':p.get('fulltext_decision'),
        })
    st.dataframe(display_rows,hide_index=True,use_container_width=True,height=390)

    st.subheader('2. Screening decisions')
    st.caption('Review the title and abstract yourself. A full-text inclusion decision should only be marked after reading and assessing the paper.')
    selected_id = st.selectbox('Select paper to review', options=[r['id'] for r in records],
                               format_func=lambda rid: next(f"{r['id']} · {r.get('title','')[:95]}" for r in records if r['id']==rid))
    selected = next(r for r in records if r['id']==selected_id)
    st.markdown(f"**{selected['title']}**")
    st.caption(f"{selected.get('authors','')} · {selected.get('year','')} · {selected.get('sources','')} · [{selected.get('doi') or 'Source'}]({selected.get('url') or '#'})")
    with st.expander('Show abstract', expanded=True):
        st.write(selected.get('abstract') or 'No abstract returned by the selected metadata sources. Read at the original publisher.')
    with st.form('decision_form'):
        left,right=st.columns(2)
        screening=left.selectbox('Title/abstract decision',SCREENING_OPTIONS,index=SCREENING_OPTIONS.index(selected.get('screening_decision','Pending')))
        eligibility=right.selectbox('Full-text eligibility',ELIGIBILITY_OPTIONS,index=ELIGIBILITY_OPTIONS.index(selected.get('fulltext_decision','Not assessed')))
        screen_reason=st.text_input('Screening exclusion reason',value=selected.get('screening_reason',''))
        fulltext_reason=st.text_input('Full-text exclusion reason',value=selected.get('fulltext_reason',''))
        quality_note=st.text_area('Quality appraisal / important findings (written by reviewer)',value=selected.get('quality_note',''),height=85)
        reviewer_note=st.text_area('Other reviewer notes',value=selected.get('reviewer_note',''),height=65)
        save=st.form_submit_button('Save screening decision',type='primary')
    if save:
        if screening == 'Exclude at title/abstract' and not screen_reason.strip():
            st.error('Please enter a reason for title/abstract exclusion.')
        elif eligibility == 'Exclude after full text' and not fulltext_reason.strip():
            st.error('Please enter a specific full-text exclusion reason.')
        else:
            if eligibility != 'Not assessed' and screening != 'Advance to full text':
                screening = 'Advance to full text'
            selected.update({
                'screening_decision':screening, 'fulltext_decision':eligibility,
                'screening_reason':screen_reason.strip(), 'fulltext_reason':fulltext_reason.strip(),
                'quality_note':quality_note.strip(),'reviewer_note':reviewer_note.strip(),
            })
            st.success('Decision saved in memory. Export or download the review-state JSON to preserve it.')
            st.rerun()

    st.subheader('3. Download files')
    top_n = (st.slider('Number of priority abstracts in Markdown',1,min(100,len(records)),min(20,len(records)))
             if len(records) > 1 else 1)
    try:
        excel = workbook_bytes(st.session_state.topic,records,st.session_state.raw,st.session_state.logs,st.session_state.duplicates,st.session_state.settings)
        markdown = markdown_text(st.session_state.topic,records,st.session_state.raw,st.session_state.logs,st.session_state.duplicates,top_n)
        backup = json.dumps({k:st.session_state[k] for k in ('topic','records','raw','logs','duplicates','settings')},ensure_ascii=False,indent=2)
        dl1,dl2,dl3=st.columns(3)
        dl1.download_button('⬇ PRISMA review Excel',data=excel,file_name='prisma_review.xlsx',mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',use_container_width=True)
        dl2.download_button('⬇ Papers + abstracts Markdown',data=markdown,file_name='paper_abstracts.md',mime='text/markdown',use_container_width=True)
        dl3.download_button('⬇ Save review state JSON',data=backup,file_name='review_state.json',mime='application/json',use_container_width=True)
    except Exception as exc:
        st.error(f'Export error: {exc}')

    st.subheader('4. Review progress')
    st.write(f"**{counts['screened_by_reviewer']}** title/abstract decisions, **{counts['fulltext_assessed']}** full-text decisions, **{counts['confirmed_included']}** confirmed included studies.")
    st.caption('Automatic shortlist ≠ confirmed inclusion. For final PRISMA, export complete institutional database searches, resolve eligibility with reviewer checks, and finish the PRISMA checklist/flow.')
else:
    st.markdown('### Start with any topic')
    st.markdown('For example: **“Machine learning predictive maintenance of 3D printers using sensor data”**. Public metadata search can run without paid services. An optional free OpenAlex key improves available API quota.')
