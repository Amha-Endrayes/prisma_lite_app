"""Scholarly metadata collection and auditable review states. No AI claims are made."""
from __future__ import annotations

from collections import Counter
from datetime import datetime, timezone
from html import unescape
from typing import Any
import hashlib
import re
import time
import unicodedata

import requests

UA = 'PRISMA-Lite/1.0 (educational literature-review software; https://www.prisma-statement.org/)'
STOPWORDS = set('a an and are as at be by can could data do for from in into is it its of on or our predicting prediction research review sensor study studies the their these this to using use with we what when how machine learning based'.split())
SCREENING_OPTIONS = ['Pending', 'Advance to full text', 'Exclude at title/abstract']
ELIGIBILITY_OPTIONS = ['Not assessed', 'Include', 'Exclude after full text']


def utc_now() -> str:
    return datetime.now(timezone.utc).strftime('%Y-%m-%dT%H:%M:%SZ')


def tokens(text: str) -> list[str]:
    normalized = unicodedata.normalize('NFKD', str(text or '')).lower()
    return [t for t in re.findall(r'[a-z0-9]{3,}', normalized) if t not in STOPWORDS]


def search_queries(topic: str, custom: str = '') -> list[str]:
    choices = [line.strip() for line in custom.splitlines() if line.strip()] if custom.strip() else [topic.strip()]
    # One carefully specified topic query is safer than adding arbitrary, undocumented synonyms.
    return list(dict.fromkeys(choices))


def clean_html(value: str) -> str:
    if not value:
        return ''
    value = re.sub(r'<[^>]*>', ' ', value)
    value = unescape(value)
    return re.sub(r'\s+', ' ', value).strip()


def reconstruct_abstract(index: dict[str, list[int]] | None) -> str:
    if not index or not isinstance(index, dict):
        return ''
    slots: dict[int, str] = {}
    for word, indices in index.items():
        for pos in indices:
            if isinstance(pos, int) and 0 <= pos < 100000:
                slots[pos] = word
    if not slots:
        return ''
    return re.sub(r'\s+([,.;:!?])', r'\1', ' '.join(slots[k] for k in sorted(slots)))


def normal_doi(value: str | None) -> str:
    doi = str(value or '').strip().lower()
    doi = re.sub(r'^https?://(?:dx\.)?doi\.org/', '', doi)
    doi = re.sub(r'^doi\s*:\s*', '', doi).strip()
    return doi.rstrip('.,;')


def normalized_title(text: str) -> str:
    return ''.join(re.findall(r'[a-z0-9]+', unicodedata.normalize('NFKD', str(text or '')).lower()))


def dedupe_key(row: dict[str, Any]) -> str:
    doi = normal_doi(row.get('doi'))
    if doi:
        return 'doi:' + doi
    return 'title:' + normalized_title(row.get('title', '')) + ':' + str(row.get('year') or '')


def relevance(topic: str, record: dict[str, Any]) -> int:
    requested = set(tokens(topic))
    if not requested:
        return 0
    title = set(tokens(record.get('title', '')))
    abstract = set(tokens(record.get('abstract', '')))
    title_hit = len(requested & title) / len(requested)
    text_hit = len(requested & (title | abstract)) / len(requested)
    phrase_bonus = 0.12 if topic.casefold() in str(record.get('title', '')).casefold() else 0.0
    return max(0, min(100, round(100 * (0.55 * title_hit + 0.45 * text_hit + phrase_bonus))))


def _authors(authors: list, is_crossref: bool = False) -> str:
    names = []
    for author in authors[:12]:
        if is_crossref:
            name = ' '.join(part for part in [author.get('given',''), author.get('family','')] if part)
        else:
            name = (author.get('author') or {}).get('display_name', '')
        if name:
            names.append(name)
    return '; '.join(names)


def from_openalex(work: dict[str, Any], query: str) -> dict[str, Any]:
    primary = work.get('primary_location') or {}
    source = primary.get('source') or {}
    return {
        'source': 'OpenAlex', 'source_id': work.get('id', ''), 'search_query': query,
        'title': work.get('display_name') or work.get('title') or '',
        'authors': _authors(work.get('authorships') or []),
        'year': work.get('publication_year') or '',
        'doi': normal_doi(work.get('doi')), 'venue': source.get('display_name') or '',
        'publication_type': work.get('type') or '',
        'abstract': reconstruct_abstract(work.get('abstract_inverted_index')),
        'abstract_source': 'OpenAlex inverted-index reconstruction' if work.get('abstract_inverted_index') else '',
        'url': (work.get('doi') or primary.get('landing_page_url') or work.get('id') or ''),
        'cited_by_count': work.get('cited_by_count') or 0,
    }


def from_crossref(item: dict[str, Any], query: str) -> dict[str, Any]:
    published = item.get('published') or item.get('published-print') or item.get('published-online') or {}
    parts = published.get('date-parts') or []
    year = (parts[0][0] if parts and parts[0] else '')
    venue = (item.get('container-title') or [''])
    return {
        'source': 'Crossref', 'source_id': item.get('DOI', ''), 'search_query': query,
        'title': (item.get('title') or [''])[0], 'authors': _authors(item.get('author') or [], True),
        'year': year, 'doi': normal_doi(item.get('DOI')), 'venue': venue[0] if venue else '',
        'publication_type': item.get('type') or '',
        'abstract': clean_html(item.get('abstract') or ''),
        'abstract_source': 'Crossref publisher-deposited metadata' if item.get('abstract') else '',
        'url': item.get('URL') or ('https://doi.org/' + str(item.get('DOI',''))),
        'cited_by_count': item.get('is-referenced-by-count') or 0,
    }


def request_json(url: str, params: dict, retries: int = 3, delay: float = 0.4) -> dict:
    """Backoff and one-request-at-a-time behavior to respect public API limits."""
    for attempt in range(retries):
        try:
            resp = requests.get(url, params=params, headers={'User-Agent': UA}, timeout=25)
            if resp.status_code == 429 or resp.status_code >= 500:
                if attempt < retries - 1:
                    time.sleep(min(10, (2 ** attempt) + delay))
                    continue
            resp.raise_for_status()
            return resp.json()
        except (requests.RequestException, ValueError):
            if attempt == retries - 1:
                raise
            time.sleep(2 ** attempt + delay)
    raise RuntimeError('Request failed')


def discover(
    topic: str, query_lines: str = '', start_year: int = 2018,
    end_year: int = 2026, limit: int = 80,
    use_openalex: bool = True, use_crossref: bool = True,
    openalex_key: str = '', email: str = '', delay: float = 0.3,
) -> tuple[list[dict], list[dict]]:
    """Fetch at most `limit` hits PER SOURCE across user-logged search queries."""
    queries = search_queries(topic, query_lines)
    if not queries:
        raise ValueError('Please provide a topic or one search string')
    if not (use_openalex or use_crossref):
        raise ValueError('Select at least one source')
    if not (1900 <= start_year <= end_year <= 2100):
        raise ValueError('Check year range')
    limit = max(5, min(500, int(limit)))
    raw: list[dict] = []
    logs: list[dict] = []
    jobs = (['OpenAlex'] if use_openalex else []) + (['Crossref'] if use_crossref else [])
    for provider in jobs:
        remaining = limit
        for index, query in enumerate(queries):
            # Allocate fairly across the custom search strings.
            allotment = min(remaining, max(1, (limit + len(queries)-1)//len(queries)))
            fetched = 0
            total = None
            page = 1
            error = ''
            request_urls = []
            try:
                while fetched < allotment:
                    per_page = min(100, allotment - fetched)
                    if provider == 'OpenAlex':
                        params = {
                            'search': query,
                            'filter': f'from_publication_date:{start_year}-01-01,to_publication_date:{end_year}-12-31',
                            'per_page': per_page, 'page': page,
                        }
                        if openalex_key.strip():
                            params['api_key'] = openalex_key.strip()
                        url = 'https://api.openalex.org/works'
                        data = request_json(url, params)
                        items = data.get('results') or []
                        total = (data.get('meta') or {}).get('count', 0)
                        normalized = [from_openalex(it, query) for it in items]
                    else:
                        params = {
                            'query.bibliographic': query,
                            'filter': f'from-pub-date:{start_year}-01-01,until-pub-date:{end_year}-12-31',
                            'rows': per_page, 'offset': (page-1)*100,
                        }
                        if email.strip():
                            params['mailto'] = email.strip()
                        url = 'https://api.crossref.org/works'
                        data = request_json(url, params)
                        message = data.get('message') or {}
                        items = message.get('items') or []
                        total = message.get('total-results', 0)
                        normalized = [from_crossref(it, query) for it in items]
                    # Do not save an API key in the exported logs.
                    from requests import Request
                    safe_params = dict(params)
                    safe_params.pop('api_key', None)
                    safe_params.pop('mailto', None)
                    request_urls.append(Request('GET', url, params=safe_params).prepare().url)
                    if not items:
                        break
                    raw.extend(r for r in normalized if r.get('title'))
                    fetched += len(items)
                    page += 1
                    if len(items) < per_page:
                        break
                    time.sleep(delay)
                remaining = max(0, remaining - fetched)
            except Exception as exc:
                error = re.sub(r'(?i)(api_key|mailto|authorization|token)=[^&\s]+', r'\1=[REDACTED]', f'{type(exc).__name__}: {exc}')
            logs.append({
                'source': provider, 'query': query, 'searched_at_utc': utc_now(),
                'retrieved': fetched, 'indexed_hits': total if total is not None else 'Unknown',
                'capped': bool(total is not None and fetched < total),
                'date_range': f'{start_year}-01-01 to {end_year}-12-31',
                'request_url': ' | '.join(request_urls), 'error': error,
            })
            if remaining <= 0:
                break
    if not raw:
        return [], logs
    return raw, logs


def deduplicate(topic: str, raw_records: list[dict]) -> tuple[list[dict], list[dict]]:
    """Keep audit of duplicate occurrences and merge nonempty metadata."""
    grouped: dict[str, dict] = {}
    duplicate_rows: list[dict] = []
    for rec in raw_records:
        if not rec.get('title'):
            continue
        key = dedupe_key(rec)
        if key not in grouped:
            r = dict(rec)
            r['sources'] = rec.get('source', '')
            r['id'] = ''
            r['screening_decision'] = 'Pending'
            r['screening_reason'] = ''
            r['fulltext_decision'] = 'Not assessed'
            r['fulltext_reason'] = ''
            r['quality_note'] = ''
            r['reviewer_note'] = ''
            grouped[key] = r
        else:
            previous = grouped[key]
            duplicate_rows.append({
                'title': rec.get('title', ''), 'doi': rec.get('doi', ''),
                'source': rec.get('source', ''), 'matched_to_key': key,
                'search_query': rec.get('search_query', ''),
            })
            current_sources = [s for s in previous['sources'].split('; ') if s]
            if rec.get('source') not in current_sources:
                current_sources.append(rec['source'])
                previous['sources'] = '; '.join(current_sources)
            if len(rec.get('abstract', '')) > len(previous.get('abstract', '')):
                previous['abstract'] = rec['abstract']
                previous['abstract_source'] = rec.get('abstract_source','')
            for field in ('authors','venue','doi','year','url'):
                if not previous.get(field) and rec.get(field):
                    previous[field] = rec[field]
            previous['cited_by_count'] = max(int(previous.get('cited_by_count') or 0), int(rec.get('cited_by_count') or 0))
    unique = list(grouped.values())
    for record in unique:
        record['relevance_score'] = relevance(topic, record)
    unique.sort(key=lambda x: (-x['relevance_score'], -int(x.get('cited_by_count') or 0), str(x['title'])))
    for idx, record in enumerate(unique, 1):
        record['id'] = f'P{idx:04d}'
    for record in duplicate_rows:
        found = grouped.get(record['matched_to_key'])
        if found:
            record['kept_id'] = found['id']
    return unique, duplicate_rows


def review_counts(records: list[dict], raw_n: int, duplicate_n: int) -> dict:
    screening = Counter(r.get('screening_decision') for r in records)
    fulltext = Counter(r.get('fulltext_decision') for r in records)
    return {
        'retrieved_records': raw_n,
        'duplicates_removed': duplicate_n,
        'unique_records': len(records),
        'pending_title_abstract': screening['Pending'],
        'screened_by_reviewer': screening['Advance to full text'] + screening['Exclude at title/abstract'],
        'title_abstract_excluded': screening['Exclude at title/abstract'],
        'fulltext_sought': screening['Advance to full text'],
        'fulltext_assessed': fulltext['Include'] + fulltext['Exclude after full text'],
        'fulltext_excluded': fulltext['Exclude after full text'],
        'confirmed_included': fulltext['Include'],
        'remaining_fulltext': sum(1 for r in records if r.get('screening_decision') == 'Advance to full text' and r.get('fulltext_decision') == 'Not assessed'),
    }
