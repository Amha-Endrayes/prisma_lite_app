from __future__ import annotations
import os
from pathlib import Path
import sys
import unittest
from unittest.mock import patch
from zipfile import ZipFile
from io import BytesIO
import xml.etree.ElementTree as ET

sys.path.insert(0,str(Path(__file__).resolve().parents[1]))
from review_engine import (
    reconstruct_abstract, clean_html, deduplicate, discover, review_counts,
    normal_doi, from_crossref, from_openalex,
)
from exporter import workbook_bytes, markdown_text


OPENALEX = {
    'id':'https://openalex.org/W123', 'doi':'https://doi.org/10.1234/example',
    'display_name':'Sensor-based predictive maintenance of 3D printers',
    'publication_year':2024,'authorships':[{'author':{'display_name':'A. Researcher'}}],
    'type':'article','primary_location':{'source':{'display_name':'Sensors'},
                                      'landing_page_url':'https://openalex.org/W123'},
    'abstract_inverted_index': {'Machine':[0], 'maintenance':[1], 'can':[2], 'be':[3], 'predicted':[4], 'using':[5], 'sensors.':[6]},
    'cited_by_count':10,
}
CROSSREF = {
    'DOI':'10.1234/example', 'title':['Sensor-based predictive maintenance of 3D printers'],
    'published':{'date-parts':[[2024,7,1]]},'author':[{'given':'A.','family':'Researcher'}],
    'type':'journal-article','container-title':['Sensors'], 'abstract':'<jats:p>Machine maintenance can be predicted using sensors.</jats:p>',
    'URL':'https://doi.org/10.1234/example','is-referenced-by-count':8,
}
OTHER = {
    'DOI':'10.6666/unrelated', 'title':['Urban aerial object detection with drones'],
    'published':{'date-parts':[[2023]]},'author':[{'given':'B.','family':'Observer'}],
    'type':'journal-article','container-title':['Journal of Aviation'],
    'URL':'https://doi.org/10.6666/unrelated',
}

class ReviewTests(unittest.TestCase):
    def test_abstract_and_doi(self):
        self.assertEqual(reconstruct_abstract({'Hello':[0], 'world!':[1]}),'Hello world!')
        self.assertEqual(normal_doi('https://doi.org/10.1234/ABC'),'10.1234/abc')
        self.assertEqual(clean_html('<jats:p>Some <italic>good</italic> work.</jats:p>'),'Some good work.')

    def test_merges_duplicate_and_keeps_best_abstract(self):
        a = from_openalex(OPENALEX,'3d printer predictive maintenance')
        b = from_crossref(CROSSREF,'3d printer predictive maintenance')
        other = from_crossref(OTHER,'3d printer predictive maintenance')
        found, duplicates = deduplicate('3d printer predictive maintenance',[a,b,other])
        self.assertEqual(len(found),2)
        self.assertEqual(len(duplicates),1)
        merged = next(p for p in found if p['doi']=='10.1234/example')
        self.assertIn('OpenAlex',merged['sources'])
        self.assertIn('Crossref',merged['sources'])
        self.assertTrue(bool(merged['abstract']))
        self.assertTrue(0 <= merged['relevance_score'] <=100)
        self.assertEqual(merged['screening_decision'],'Pending')
        self.assertEqual(merged['fulltext_decision'],'Not assessed')

    def test_search_with_mocked_apis_and_audit_log(self):
        def fake(url, params):
            if 'openalex' in url:
                return {'results':[OPENALEX], 'meta':{'count':37}}
            return {'message':{'items':[CROSSREF,OTHER], 'total-results':64}}
        with patch('review_engine.request_json', side_effect=fake):
            raw, logs=discover('predictive maintenance FFF printers', start_year=2020,end_year=2026, limit=30, delay=0)
        self.assertEqual(len(raw),3)
        self.assertEqual(len(logs),2)
        self.assertEqual(sum(int(r['retrieved']) for r in logs),3)
        self.assertTrue(all(log['capped'] for log in logs))
        self.assertTrue(all('api_key' not in log['request_url'] for log in logs))

    def test_confirmed_inclusion_requires_manual_full_text(self):
        items,_=deduplicate('3d printer maintenance',[from_openalex(OPENALEX,'test')])
        counts=review_counts(items,1,0)
        self.assertEqual(counts['confirmed_included'],0)
        self.assertEqual(counts['screened_by_reviewer'],0)
        items[0]['screening_decision']='Advance to full text'
        items[0]['fulltext_decision']='Include'
        self.assertEqual(review_counts(items,1,0)['confirmed_included'],1)

    def test_output_workbook_and_markdown(self):
        a = from_openalex(OPENALEX,'3d printer predictive maintenance')
        b = from_crossref(CROSSREF,'3d printer predictive maintenance')
        other = from_crossref(OTHER,'3d printer predictive maintenance')
        raw=[a,b,other]
        unique,dup=deduplicate('3d printer predictive maintenance',raw)
        logs=[{'source':'OpenAlex','query':'3d printer predictive maintenance','searched_at_utc':'2026-10-09T15:03:00Z','retrieved':1,'indexed_hits':10,'capped':True,'date_range':'2018-2026','request_url':'https://api.openalex.org/works','error':''}]
        excel=workbook_bytes('3d printer predictive maintenance',unique,raw,logs,dup,{'start_year':2018,'end_year':2026,'limit':50})
        with ZipFile(BytesIO(excel)) as archive:
            self.assertIsNone(archive.testzip())
            names=archive.namelist()
            self.assertIn('xl/worksheets/sheet1.xml', names)
            self.assertEqual(sum(x.startswith('xl/worksheets/sheet') for x in names),14)
            sheet=ET.fromstring(archive.read('xl/worksheets/sheet1.xml'))
            self.assertTrue(sheet.tag.endswith('worksheet'))
            # XlsxWriter stores cell strings in sharedStrings.xml rather than
            # repeating inline strings in each worksheet part.
            shared=archive.read('xl/sharedStrings.xml').decode()
            self.assertIn('Pending',shared)
            self.assertIn('Included Studies',shared)
            self.assertIn('Excluded',shared)
            # Regression for the Excel repair warning: OOXML requires the
            # autoFilter element to appear before mergeCells (not after it).
            ns={'x':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
            for idx in range(1,15):
                root=ET.fromstring(archive.read(f'xl/worksheets/sheet{idx}.xml'))
                children=[child.tag.split('}')[-1] for child in root]
                if 'autoFilter' in children and 'mergeCells' in children:
                    self.assertLess(children.index('autoFilter'),children.index('mergeCells'))
        md=markdown_text('3d printer predictive maintenance',unique,raw,logs,dup,top_n=2)
        self.assertIn('**Abstract',md)
        self.assertIn('Sensor-based predictive maintenance',md)
        self.assertIn('not** a completed PRISMA',md)
        self.assertIn('## Search and screening audit',md)

    def test_excel_preserves_text_and_handles_long_unicode_metadata(self):
        record = from_openalex(OPENALEX, 'maintenance')
        record['id'] = 'R-TEST'
        record['title'] = '=HYPERLINK("https://example.com", "formula")'
        record['abstract'] = 'A\x07B ' + '🧠' * 33000
        record['abstract_source'] = 'OpenAlex'
        record['screening_decision'] = 'Pending'
        data = workbook_bytes('FDM machine maintenance',[record],[record],[],[],{'start_year':2020,'end_year':2026,'limit':10})
        with ZipFile(BytesIO(data)) as z:
            self.assertIsNone(z.testzip())
            shared=z.read('xl/sharedStrings.xml').decode('utf-8')
            self.assertNotIn('\x07',shared)
            self.assertIn('🧠', shared)
            self.assertIn('=HYPERLINK',shared)
            sheet=ET.fromstring(z.read('xl/worksheets/sheet4.xml'))
            ns={'x':'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
            title_cell=sheet.find('.//x:c[@r="B4"]',ns)
            # A malicious/formula-looking paper title is saved as string.
            self.assertEqual(title_cell.attrib.get('t'),'s')
            self.assertIsNone(title_cell.find('x:f',ns))

if __name__ == '__main__':
    unittest.main()
