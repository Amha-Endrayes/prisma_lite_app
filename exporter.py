"""Portable Markdown and Microsoft Excel compatible XLSX output."""
from __future__ import annotations
from datetime import datetime
from pathlib import Path
import json
import re

from review_engine import review_counts

PRISMA_ITEMS = [
    ('1', 'Title', 'Identify the report as a systematic review'),
    ('2', 'Abstract', 'Provide a PRISMA-compliant structured abstract'),
    ('3', 'Rationale', 'Explain the rationale in existing knowledge'),
    ('4', 'Objectives', 'Explicit objectives or review questions'),
    ('5', 'Eligibility criteria', 'Predefined inclusion/exclusion criteria and rationale'),
    ('6', 'Information sources', 'Databases, registers, websites, dates searched'),
    ('7', 'Search strategy', 'Full search strategies, filters, limits for each source'),
    ('8', 'Selection process', 'Describe how many reviewers screened and methods used'),
    ('9', 'Data collection process', 'Describe extraction, reviewers, automation and validation'),
    ('10', 'Data items', 'Define outcomes, study characteristics and variables'),
    ('11', 'Study risk of bias assessment', 'Methods for quality/risk-of-bias assessment'),
    ('12', 'Effect measures', 'Specify effects or performance measures for each outcome'),
    ('13', 'Synthesis methods', 'Eligibility for syntheses, preparation, methods and heterogeneity'),
    ('14', 'Reporting bias assessment', 'Methods for missing results/selective reporting'),
    ('15', 'Certainty assessment', 'Methods to assess certainty/confidence'),
    ('16', 'Study selection', 'Final numbers and flow diagram with exclusions'),
    ('17', 'Study characteristics', 'Characteristics and citations of included studies'),
    ('18', 'Risk of bias in studies', 'Present study-level quality/risk-of-bias findings'),
    ('19', 'Results of individual studies', 'Present per-study results and estimates'),
    ('20', 'Results of syntheses', 'Results, heterogeneity and robustness of syntheses'),
    ('21', 'Reporting biases', 'Present any assessments of missing results'),
    ('22', 'Certainty of evidence', 'Present certainty/confidence for each outcome'),
    ('23', 'Discussion', 'Interpretation, evidence limits, review limits, implications'),
    ('24', 'Registration and protocol', 'Registration status, access, amendments'),
    ('25', 'Support', 'Financial/nonfinancial support and funder roles'),
    ('26', 'Competing interests', 'Declare any competing interests'),
    ('27', 'Availability of data, code, materials', 'Describe availability of artifacts and methods'),
]

SHEET_NAMES = [
    '1 Overview','2 Search Log','3 Raw Records','4 Deduplicated',
    '5 Screening Decisions','6 Full-text Queue','7 Included Studies',
    '8 Excluded Studies','9 Quality Appraisal','10 PRISMA Checklist',
    '11 Search Strategies','12 Abstracts','13 Duplicates','14 Data Dictionary',
]


def _text(value) -> str:
    """Coerce API metadata to valid, Excel-safe display text.

    Excel cells hold at most 32,767 UTF-16 code units, and XML control
    characters / lone surrogate code points may make Office reject a workbook.
    """
    text = str(value if value is not None else '')
    text = ''.join(
        ch for ch in text
        if (ch in "\t\n\r" or (ord(ch) >= 32 and not (0xD800 <= ord(ch) <= 0xDFFF)))
        and ord(ch) not in (0xFFFE, 0xFFFF)
    )
    # The Excel length limit is in UTF-16 units, not Python code points.
    encoded = text.encode('utf-16-le')[:32760 * 2]
    return encoded.decode('utf-16-le', errors='ignore')


def _xlsx_bytes(sheets: list[tuple[str, list[str], list[list], str]]) -> bytes:
    """Generate an Excel-compatible XLSX with XlsxWriter (no hand-written OOXML).

    The original application produced ZIP/XML packages directly.  Some Excel
    versions reported that those files needed repairs despite passing ordinary
    XML parsing.  XlsxWriter maintains the OOXML relationships and styles so
    the result is compatible with Microsoft Excel.
    """
    from io import BytesIO
    import math
    import xlsxwriter

    names = [name for name, _, _, _ in sheets]
    if len(set(names)) != len(names):
        raise ValueError('Worksheet names must be unique')
    if len(sheets) == 0:
        raise ValueError('At least one worksheet is required')

    buffer = BytesIO()
    book = xlsxwriter.Workbook(buffer, {
        'in_memory': True,
        'strings_to_formulas': False,
        'strings_to_urls': False,
        'nan_inf_to_errors': False,
        'default_date_format': 'yyyy-mm-dd',
    })
    navy = '#143A56'
    teal = '#0D6874'
    title_style = book.add_format({
        'bold': True, 'font_name': 'Aptos Display', 'font_size': 14,
        'font_color': '#FFFFFF', 'bg_color': navy, 'valign': 'vcenter',
        'text_wrap': True,
    })
    subtitle_style = book.add_format({
        'font_name': 'Aptos', 'font_size': 10, 'font_color': '#48586B',
        'bg_color': '#EAF1F6', 'valign': 'vcenter', 'text_wrap': True,
    })
    header_style = book.add_format({
        'bold': True, 'font_name': 'Aptos', 'font_size': 10,
        'font_color': '#FFFFFF', 'bg_color': teal,
        'valign': 'vcenter', 'text_wrap': True,
        'bottom': 1, 'bottom_color': '#E0EAED',
    })
    normal_style = book.add_format({
        'font_name': 'Aptos', 'font_size': 10,
        'font_color': '#1F2937', 'valign': 'top', 'text_wrap': True,
    })
    striped_style = book.add_format({
        'font_name': 'Aptos', 'font_size': 10,
        'font_color': '#1F2937', 'bg_color': '#F0F5F8',
        'valign': 'top', 'text_wrap': True,
    })

    def write_value(ws, row, col, value, style):
        # Only explicit numbers are numeric.  Metadata strings such as DOIs and
        # titles beginning with '=' must remain *text*, not Excel formulas.
        if isinstance(value, (int, float)) and not isinstance(value, bool) and math.isfinite(value):
            ws.write_number(row, col, value, style)
        else:
            ws.write_string(row, col, _text(value), style)

    try:
        for name, headers, records, subtitle in sheets:
            if not (1 <= len(name) <= 31) or any(c in name for c in '[]:*?/\\'):
                raise ValueError(f'Invalid Excel worksheet name: {name!r}')
            columns = max(1, len(headers))
            if columns > 16384 or len(records) > 1048573:
                raise ValueError(f'Excel worksheet size limit exceeded for {name!r}')
            ws = book.add_worksheet(name)
            ws.hide_gridlines(2)
            ws.freeze_panes(3, 0)
            ws.set_zoom(90)
            ws.set_row(0, 38)
            ws.set_row(1, 42)
            ws.set_row(2, 36)

            if columns == 1:
                write_value(ws, 0, 0, name, title_style)
                write_value(ws, 1, 0, subtitle, subtitle_style)
            else:
                ws.merge_range(0, 0, 0, columns - 1, _text(name), title_style)
                ws.merge_range(1, 0, 1, columns - 1, _text(subtitle), subtitle_style)

            for col, heading in enumerate(headers):
                lower = heading.lower()
                width = 47 if any(key in lower for key in (
                    'abstract', 'title', 'reason', 'query', 'url', 'note', 'assessment',
                )) else 30
                if lower in ('id', 'year', 'rank', 'relevance score', 'cited by', 'ref', 'count'):
                    width = 15
                if 'authors' in lower or 'method' in lower:
                    width = 35
                ws.set_column(col, col, width)
                write_value(ws, 2, col, heading, header_style)
            for row_idx, record in enumerate(records, start=3):
                ws.set_row(row_idx, 43)
                style = striped_style if row_idx % 2 == 0 else normal_style
                for col, value in enumerate(record[:columns]):
                    write_value(ws, row_idx, col, value, style)
            if records:
                ws.autofilter(2, 0, len(records) + 2, columns - 1)
        book.close()
        return buffer.getvalue()
    except Exception:
        try:
            book.close()
        finally:
            raise


def workbook_bytes(topic: str, records: list[dict], raw: list[dict], logs: list[dict], duplicates: list[dict], settings: dict) -> bytes:
    counts = review_counts(records, len(raw), len(duplicates))
    created = datetime.now().strftime('%Y-%m-%d %H:%M')
    subtitle = f'Topic: {topic} | Generated: {created} | Automated results are NOT final PRISMA decisions.'
    sheets=[]
    def add(name,columns,rows,comment=subtitle):
        sheets.append((name,columns,rows,comment))
    add('1 Overview',['Item','Value','Interpretation'], [
        ['Topic', topic,'User-defined research focus'],
        ['Generated at', created,'Local generation time'],
        ['Scope','Metadata search + preliminary screening','Not a completed PRISMA 2020 systematic review'],
        ['Sources', ', '.join(sorted({l['source'] for l in logs})),'Only queried sources are represented'],
        ['Retrieval',str(counts['retrieved_records']),'Actual API records returned (not total indexed matches)'],
        ['Duplicates removed',counts['duplicates_removed'],'Cross-source and cross-query duplicates'],
        ['Unique records',counts['unique_records'],'Metadata records after deduplication'],
        ['Pending reviewer screening',counts['pending_title_abstract'],'Must be assessed by a human reviewer'],
        ['Manually screened',counts['screened_by_reviewer'],'Count of explicit review decisions'],
        ['Excluded at title/abstract',counts['title_abstract_excluded'],'Count of reviewer exclusions'],
        ['Reports sought for full-text',counts['fulltext_sought'],'Decision to seek text is not proof of retrieval'],
        ['Full texts assessed',counts['fulltext_assessed'],'Only manual Include / Exclude-after-full-text decisions'],
        ['Full-text exclusions',counts['fulltext_excluded'],'Reasons required for quality documentation'],
        ['Studies included after full text',counts['confirmed_included'],'Only reviewer-confirmed eligibility'],
        ['Date range',f"{settings.get('start_year','')} to {settings.get('end_year','')}",'Indexed/publication date filter'],
        ['API cap per source',settings.get('limit',''),'Returned hits may be a sample; see search log'],
        ['PRISMA guideline','https://www.prisma-statement.org/prisma-2020','Checklist and flow require additional reporting'],
    ])
    add('2 Search Log',['Source','Query','UTC searched','Retrieved','Indexed hits','Truncated by cap','Date range','API URL (no credentials)','Error'], [
        [x.get(k,'') for k in ['source','query','searched_at_utc','retrieved','indexed_hits','capped','date_range','request_url','error']] for x in logs
    ])
    add('3 Raw Records',['Source','Query','Source ID','Title','Authors','Year','DOI','Venue','Type','URL'], [
        [x.get(k,'') for k in ['source','search_query','source_id','title','authors','year','doi','venue','publication_type','url']] for x in raw
    ])
    study_fields=['id','title','authors','year','doi','venue','publication_type','sources','relevance_score','cited_by_count','abstract_source','url']
    study_headers=['ID','Title','Authors','Year','DOI','Venue','Publication type','Sources','Relevance score','Cited by','Abstract source','URL']
    add('4 Deduplicated',study_headers,[[r.get(k,'') for k in study_fields] for r in records])
    add('5 Screening Decisions', ['ID','Title','Auto relevance score','Screening decision','Screening reason','Reviewer note','DOI','URL'], [
        [r.get(k,'') for k in ['id','title','relevance_score','screening_decision','screening_reason','reviewer_note','doi','url']] for r in records
    ], 'Decisions entered in the app. Automated relevance is advisory and never equals systematic-review eligibility.')
    queue=[r for r in records if r.get('screening_decision') == 'Advance to full text']
    add('6 Full-text Queue',['ID','Title','Full-text decision','Reason if excluded','Study/quality note','DOI','URL'], [
        [r.get(k,'') for k in ['id','title','fulltext_decision','fulltext_reason','quality_note','doi','url']] for r in queue
    ], 'Only “Include” and “Exclude after full text” contribute to assessed/full-text outcome counts.')
    included=[r for r in records if r.get('fulltext_decision') == 'Include']
    add('7 Included Studies',study_headers + ['Screening decision','Full-text decision','Quality note'], [
        [r.get(k,'') for k in study_fields + ['screening_decision','fulltext_decision','quality_note']] for r in included
    ], 'Only reviewer-confirmed included studies; empty until decisions are completed.')
    excluded=[r for r in records if r.get('screening_decision')=='Exclude at title/abstract' or r.get('fulltext_decision')=='Exclude after full text']
    add('8 Excluded Studies',['ID','Title','Screening decision','Reason','Full-text decision','Full-text reason','DOI','URL'], [
        [r.get(k,'') for k in ['id','title','screening_decision','screening_reason','fulltext_decision','fulltext_reason','doi','url']] for r in excluded
    ])
    add('9 Quality Appraisal',['ID','Title','Evidence quality note','Appraisal status','Risk of bias / methodological concerns','DOI'], [
        [r['id'],r['title'],r.get('quality_note',''),'Pending human assessment','',r.get('doi','')] for r in included
    ], 'This sheet is a reviewer worksheet, not an automated numerical assessment of evidence quality.')
    add('10 PRISMA Checklist',['Item','PRISMA 2020 section','What to document','Current status / comment'], [
        [number,name,expectation, 'Search log exported; verify in full report' if number in ('6','7') else 'Pending report/reviewer completion']
        for number,name,expectation in PRISMA_ITEMS
    ], 'A checklist aid, not a claim that all PRISMA 2020 requirements have been fulfilled.')
    add('11 Search Strategies',['Source','Search string','Date range','Request URL','Retrieved count','Indexed hits','Cap / incomplete?'], [
        [l.get(k,'') for k in ['source','query','date_range','request_url','retrieved','indexed_hits','capped']] for l in logs
    ])
    add('12 Abstracts',['ID','Rank','Title','DOI','Source of abstract','Abstract text (up to Excel limit)','URL'], [
        [r['id'],i,r.get('title',''),r.get('doi',''),r.get('abstract_source',''),r.get('abstract','') or 'Not available from queried metadata',r.get('url','')]
        for i,r in enumerate(records,1)
    ], 'Provider abstracts, when present, are reproduced with provenance. Check publisher rights and original records.')
    add('13 Duplicates',['Duplicate title','DOI','Source','Matched unique key','Original query','Retained record ID'], [
        [x.get(k,'') for k in ['title','doi','source','matched_to_key','search_query','kept_id']] for x in duplicates
    ])
    add('14 Data Dictionary',['Field','Description','Origin / manual requirement'], [
        ['Relevance score','Rule-based 0-100 overlap of topic terms with title and abstract','Automatically calculated; not a calibrated probability'],
        ['Screening decision','Pending / Advance to full text / Exclude at title/abstract','Human decision required'],
        ['Full-text decision','Not assessed / Include / Exclude after full text','Human full-text assessment required'],
        ['Screening reason','Why title/abstract was excluded','Human rationale'],
        ['Full-text reason','Why a full-text study fails eligibility','Human rationale'],
        ['Quality note','Risk-of-bias/strengths/weaknesses after reading paper','Human appraisal'],
        ['Abstract','Provider-supplied abstract (OpenAlex reconstruction or Crossref deposit)','Metadata, may be missing; not generated or invented'],
        ['Source URL','DOI or source landing page','API metadata, verify at publisher'],
        ['Raw/unique counts','Count retrieved records and deduplicated records','Captured API results, not estimated database universe'],
        ['Indexed hits','Search engine self-reported number of matching items','Not equal to records retrieved; API caps can truncate search'],
        ['Publication type','Metadata type supplied by source','Verify article/review eligibility manually'],
    ])
    return _xlsx_bytes(sheets)


def markdown_text(topic: str, records: list[dict], raw: list[dict], logs: list[dict], duplicates: list[dict], top_n: int = 20) -> str:
    counts = review_counts(records, len(raw),len(duplicates))
    prioritized = records[:max(1,int(top_n))]
    included = [x for x in records if x.get('fulltext_decision') == 'Include']
    def paper_block(p: dict, index: int) -> list[str]:
        url = p.get('url') or ('https://doi.org/'+p['doi'] if p.get('doi') else '')
        return [
            f'### {index}. {p.get("title") or "Untitled"}',
            '',
            f'**Authors:** {p.get("authors") or "Not supplied"}  ',
            f'**Year:** {p.get("year") or "Not supplied"}  ',
            f'**Publication:** {p.get("venue") or "Not supplied"}  ',
            f'**DOI:** {p.get("doi") or "Not supplied"}  ',
            f'**Source link:** {url or "Not supplied"}  ',
            f'**Search source(s):** {p.get("sources") or p.get("source") or "Unknown"}  ',
            f'**Preliminary topic score:** {p.get("relevance_score", 0)}/100 (heuristic; not peer-review assessment)  ',
            f'**Screening:** {p.get("screening_decision") or "Pending"}; **full text:** {p.get("fulltext_decision") or "Not assessed"}  ',
            f'**Abstract provenance:** {p.get("abstract_source") or "No abstract supplied"}',
            '',
            '**Abstract (source metadata, not AI-written):**',
            '',
            (p.get('abstract') or '*Abstract not available from the selected public metadata sources. Open the DOI/publisher page to check.*'),
            '',
            '---',
            '',
        ]
    lines = [
        f'# Literature discovery and PRISMA 2020 screening workspace: {topic}',
        '',
        f'*Generated {datetime.now().strftime("%Y-%m-%d %H:%M")}*',
        '',
        '> **Status:** This is an automated bibliographic discovery and screening workspace, **not** a completed PRISMA 2020 systematic literature review. Full-text retrieval, human eligibility decisions, quality appraisal, and a critical synthesis remain required.',
        '',
        '## Search and screening audit',
        '',
        f'- Records actually retrieved from APIs: **{counts["retrieved_records"]}**',
        f'- Duplicate occurrences removed: **{counts["duplicates_removed"]}**',
        f'- Unique records: **{counts["unique_records"]}**',
        f'- Pending human title/abstract review: **{counts["pending_title_abstract"]}**',
        f'- Human title/abstract decisions: **{counts["screened_by_reviewer"]}**',
        f'- Excluded at title/abstract: **{counts["title_abstract_excluded"]}**',
        f'- Marked for full-text retrieval: **{counts["fulltext_sought"]}**',
        f'- Full-text decisions completed: **{counts["fulltext_assessed"]}**',
        f'- Confirmed included after full-text review: **{counts["confirmed_included"]}**',
        '',
        'The raw retrieval count represents results **downloaded**, not all database search hits. Some searches may be capped; consult `Search Log` in the workbook before using these figures in a PRISMA flow diagram.',
        '',
        '## Search requests',
        '',
        '| Source | Query | Records fetched | Indexed matches | Capped? | Error |',
        '| --- | --- | ---: | ---: | --- | --- |',
    ]
    for log in logs:
        vals=[str(log.get(k,'')) for k in ('source','query','retrieved','indexed_hits','capped','error')]
        lines.append('| '+' | '.join(v.replace('|','\\|') for v in vals)+' |')
    lines += ['', f'## Priority bibliography with available abstracts ({len(prioritized)} papers)', '',
              'Ranked by a transparent keyword heuristic—not final research eligibility. Metadata abstracts may be subject to publisher copyright; observe your institution\'s rules for reuse. Missing abstracts are not invented.', '']
    for i,p in enumerate(prioritized,1):
        lines.extend(paper_block(p,i))
    lines += ['', f'## Reviewer-confirmed included studies ({len(included)})', '']
    if included:
        for i,p in enumerate(included,1):
            lines.extend(paper_block(p,i))
    else:
        lines.append('*None yet. Use the screening controls to mark eligible papers after retrieving and reading full texts.*')
    lines += ['', '## Tasks required before claiming PRISMA 2020 compliance', '',
        '1. Finalize a review question, eligibility criteria, protocol and all search strategies **before** interpreting results.',
        '2. Search all required institutional databases (for example, Scopus and Web of Science) and export complete results.',
        '3. Verify bibliographic metadata, resolve duplicates, and document source-specific retrieval counts.',
        '4. Independently screen titles/abstracts and verify full-text eligibility; retain exclusion reasons.',
        '5. Extract outcomes, methods, sample sizes, limitations and measures from each eligible full text.',
        '6. Perform risk-of-bias/quality appraisal and narrative or quantitative synthesis as appropriate.',
        '7. Complete the official PRISMA 2020 checklist and flow diagram with final auditable counts.',
        '',
        'PRISMA 2020 reference: https://www.prisma-statement.org/prisma-2020',
        'OpenAlex: https://help.openalex.org/api/ | Crossref: https://www.crossref.org/documentation/retrieve-metadata/rest-api/',
    ]
    return '\n'.join(lines)+'\n'
