"""
Сопоставление публикаций: идентификаторы, затем точное название с подтверждением
авторами и журналом. Похожее название только предлагает пару на ручную проверку.
"""
import re
import unicodedata

import pandas as pd
from fuzzywuzzy import fuzz

IDENTIFIERS = {'DOI': r'10\.\d{4,9}/\S+', 'EID': r'2-s2\.0-\d+'}
LOCATORS = ('Volume', 'Issue', 'Page start', 'Art. No.')
# «Editorial», «Preface» и подобные названия повторяются в одном журнале у разных статей
SHORT_TITLE_WORDS = 5


def normalize_title(title):
    """
    Нормализует название для сравнения: регистр, пробелы, пунктуация, варианты символов Unicode.
    """
    if pd.isna(title):
        return ''
    return re.sub(r'[\W_]+', ' ', unicodedata.normalize('NFKC', str(title)).casefold()).strip()


def _identifier(value, pattern):
    match = None if pd.isna(value) else re.search(pattern, str(value).lower())
    return match.group().rstrip('.,;') if match else ''


def _locator(value):
    if pd.isna(value):
        return ''
    return re.sub(r'\.0$', '', str(value).strip().lower()).lstrip('0')


def _surnames(authors):
    if pd.isna(authors):
        return set()
    text = unicodedata.normalize('NFKD', str(authors).casefold()).replace('ı', 'i')
    text = ''.join(char for char in text if not unicodedata.combining(char))
    surnames = set()
    for author in re.sub(r'\(\d+\)', '', text).split(';'):
        if ',' in author:
            surname = author.split(',')[0]
        else:  # "Фамилия И.О." без запятой
            surname = ''.join(word for word in author.split() if '.' not in word and len(word) > 1)
        surnames.add(re.sub(r'\W+', '', surname))
    return surnames - {''}


def make_records(df):
    """
    Готовит строки DataFrame к сравнению. Порядок строк сохраняется.
    """
    records = []
    for (_, row), year in zip(df.iterrows(), pd.to_numeric(df['Year'], errors='coerce')):
        # В United полный список авторов лежит во втором столбце Authors
        authors = row.get('Authors.1')
        if pd.isna(authors):
            authors = row.get('Authors')
        record = {
            'title': normalize_title(row['Title']),
            'journal': normalize_title(row.get('Source title')),
            'year': None if pd.isna(year) else int(year),
            'author_ids': set(re.findall(r'\((\d{6,})\)', f"{row.get('Author full names')} {authors}")),
            'surnames': _surnames(authors),
        }
        record.update({name: _identifier(row.get(name), pattern) for name, pattern in IDENTIFIERS.items()})
        record.update({name: _locator(row.get(name)) for name in LOCATORS})
        records.append(record)
    return records


def _same_authors(a, b):
    return any(
        a[key] and b[key] and 2 * len(a[key] & b[key]) >= max(len(a[key]), len(b[key]))
        for key in ('author_ids', 'surnames')
    )


def _same_journal(a, b):
    return bool(a['journal']) and a['journal'] == b['journal']


def _shared(a, b, names):
    return [name for name in names if a[name] and a[name] == b[name]]


def _conflicts(a, b, names):
    return [name for name in names if a[name] and b[name] and a[name] != b[name]]


def _year_gap(a, b):
    return 0 if a['year'] is None or b['year'] is None else abs(a['year'] - b['year'])


def _title_doubts(a, b):
    """Что мешает считать одинаковое название доказательством."""
    doubts = [f'different {name}' for name in _conflicts(a, b, (*IDENTIFIERS, *LOCATORS))]
    if _year_gap(a, b) > 1:
        doubts.append('years differ by more than 1')
    if not _same_journal(a, b):
        doubts.append('journal not confirmed')
    if not _same_authors(a, b):
        doubts.append('authors not confirmed')
    if len(a['title'].split()) <= SHORT_TITLE_WORDS:
        place = _shared(a, b, LOCATORS)
        # Страница не доказательство: многие номера начинаются с редакционной статьи на странице 1
        if 'Art. No.' not in place and not {'Volume', 'Issue'} <= set(place):
            doubts.append('short title, issue or article number not confirmed')
    return doubts


def compare(a, b, threshold):
    """
    Сравнивает две записи из make_records.

    Возвращает None, если записи не похожи, иначе dict:
    - verdict: 'same' - одна публикация, 'review' - решает человек, 'different' - похожи, но разные
    - reason: причина для отчёта
    - by_id: совпал ли DOI или EID
    """
    similarity = fuzz.ratio(a['title'], b['title']) if a['title'] and b['title'] else 0
    shared_ids = _shared(a, b, IDENTIFIERS)
    if not shared_ids and similarity < threshold:
        return None

    other_ids = [f'different {name}' for name in _conflicts(a, b, IDENTIFIERS)]
    if shared_ids:
        fact = 'Same ' + ' and '.join(shared_ids)
        doubts = other_ids
        if a['title'] and b['title'] and similarity < threshold:
            doubts = doubts + ['titles differ']
        verdict = 'review' if doubts else 'same'
    elif a['title'] == b['title']:
        fact = 'Same title'
        doubts = _title_doubts(a, b)
        verdict = 'review' if doubts else 'same'
        if not doubts:
            fact = 'Same title, authors and journal'
    else:
        if _year_gap(a, b) > 1:
            return None
        fact = f'Similar title ({similarity}%)'
        doubts = other_ids
        mistyped = _same_authors(a, b) and _same_journal(a, b) and _shared(a, b, ('Page start', 'Art. No.'))
        verdict = 'different' if other_ids and not mistyped else 'review'

    return {
        'verdict': verdict,
        'reason': ', '.join([fact, *doubts]),
        'by_id': bool(shared_ids),
    }


def _find(record, candidates, threshold):
    matches = []
    for row, candidate in candidates:
        match = compare(record, candidate, threshold)
        if match:
            matches.append({**match, 'row': row})
    return matches


def _prefer_same(matches):
    return [match for match in matches if match['verdict'] == 'same'] or matches


def match_united(source, united, threshold):
    """
    Ищет каждую запись Scopus во всей United. Возвращает список совпадений на каждую запись.
    """
    found = [_find(record, enumerate(united), threshold) for record in source]

    claims = {}
    for index, matches in enumerate(found):
        for match in matches:
            if match['verdict'] == 'same':
                claims.setdefault(match['row'], []).append((index, match))
    for claim in claims.values():
        # Разные публикации не могут обе быть одной строкой United
        if any(len({source[index][name] for index, _ in claim} - {''}) > 1 for name in IDENTIFIERS):
            for _, match in claim:
                if not match['by_id']:
                    match['verdict'] = 'review'
                    match['reason'] += ', but several different Scopus records match this row'

    return [_prefer_same(matches) for matches in found]


def match_within(records, known, rows, threshold):
    """
    Ищет повторы внутри Scopus: каждую запись из rows сравнивает с known и предыдущими из rows.
    """
    candidates = [(row, records[row]) for row in known]
    result = {}
    for row in rows:
        result[row] = _prefer_same(_find(records[row], candidates, threshold))
        candidates.append((row, records[row]))
    return result
