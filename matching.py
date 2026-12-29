"""
Сопоставление публикаций: идентификаторы, затем точное название с подтверждением
авторами и журналом. Похожее название только предлагает пару на ручную проверку.
"""
import itertools
import re
import unicodedata
from collections import Counter

import pandas as pd
from fuzzywuzzy import fuzz

IDENTIFIERS = {'DOI': r'10\.\d{4,9}/[^\s"]+', 'EID': r'2-s2\.0-\d+'}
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


def find_identifier(name, value):
    """
    Извлекает DOI или EID из текста, например из ссылки. Возвращает '', если его там нет.
    """
    match = None if pd.isna(value) else re.search(IDENTIFIERS[name], str(value), re.IGNORECASE)
    return match.group().rstrip('.,;') if match else ''


def _locator(value):
    if pd.isna(value):
        return ''
    return re.sub(r'\.0$', '', str(value).strip().lower()).lstrip('0')


def _surnames(authors):
    """Фамилия каждого автора; '' - фамилию выделить не удалось."""
    if pd.isna(authors):
        return []
    text = unicodedata.normalize('NFKD', str(authors).casefold()).replace('ı', 'i')
    text = ''.join(char for char in text if not unicodedata.combining(char))
    surnames = []
    for author in filter(str.strip, re.sub(r'\(\d+\)', '', text).split(';')):
        if ',' in author:
            surname = author.split(',')[0]
        else:  # "Фамилия И.О." без запятой
            surname = ''.join(word for word in author.split() if '.' not in word and len(word) > 1)
        surnames.append(re.sub(r'\W+', '', surname))
    return surnames


def _author_ids(full_names):
    """Scopus ID каждого автора; '' - ID не указан."""
    if pd.isna(full_names):
        return []
    found = [re.search(r'\((\d{6,})\)', author) for author in str(full_names).split(';') if author.strip()]
    return [match.group(1) if match else '' for match in found]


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
            # Полные имена с ID иногда сдвинуты в соседний столбец
            'author_ids': max(_author_ids(row.get('Author full names')), _author_ids(authors), key=any),
            'surnames': _surnames(authors),
        }
        record.update({name: find_identifier(name, row.get(name)).lower() for name in IDENTIFIERS})
        record.update({name: _locator(row.get(name)) for name in LOCATORS})
        records.append(record)
    return records


def _same_authors(a, b):
    for key in ('author_ids', 'surnames'):
        shared = Counter(filter(None, a[key])) & Counter(filter(None, b[key]))
        # Считаем от всех авторов, а не только от тех, у кого указан ID
        if shared and 2 * sum(shared.values()) >= max(len(a[key]), len(b[key])):
            return True
    return False


def _same_journal(a, b):
    return bool(a['journal']) and a['journal'] == b['journal']


def _shared(a, b, names):
    return [name for name in names if a[name] and a[name] == b[name]]


def _conflicts(a, b, names):
    return [name for name in names if a[name] and b[name] and a[name] != b[name]]


def _year_gap(a, b):
    return 0 if a['year'] is None or b['year'] is None else abs(a['year'] - b['year'])


def _different_ids(a, b):
    return [f'different {name}' for name in _conflicts(a, b, IDENTIFIERS)]


def _different_places(a, b):
    return [f'different {name} ({a[name]} / {b[name]})' for name in _conflicts(a, b, LOCATORS)]


def _title_doubts(a, b):
    """Что мешает считать одинаковое название доказательством."""
    doubts = _different_ids(a, b) + _different_places(a, b)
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


def _identifier_doubts(a, b, titles_differ):
    """Что мешает считать общий DOI или EID доказательством: его могли скопировать в чужую строку."""
    doubts = _different_ids(a, b)
    if titles_differ:
        doubts.append('titles differ')
    doubts += _different_places(a, b)
    if any(a['surnames']) and any(b['surnames']) and not _same_authors(a, b):
        doubts.append('different authors')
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

    if shared_ids:
        fact = 'Same ' + ' and '.join(shared_ids)
        # DOI, EID и название вместе надёжнее страниц, которые меняются после публикации
        certain = len(shared_ids) == len(IDENTIFIERS) and a['title'] and a['title'] == b['title']
        titles_differ = a['title'] and b['title'] and similarity < threshold
        doubts = [] if certain else _identifier_doubts(a, b, titles_differ)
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
        doubts = _different_ids(a, b)
        mistyped = _same_authors(a, b) and _same_journal(a, b) and _shared(a, b, ('Page start', 'Art. No.'))
        verdict = 'different' if doubts and not mistyped else 'review'

    return {
        'verdict': verdict,
        'reason': ', '.join([fact, *doubts]),
        'by_id': bool(shared_ids),
    }


def _contested(records, threshold):
    """
    Возвращает номера записей из групп, где запись без части данных связывает противоречащие друг другу.

    Пример: одинаковые названия с DOI a, без DOI и с DOI b. К какой из двух относится средняя, неизвестно.
    """
    groups = {}
    for index, record in enumerate(records):
        for name in ('title', *IDENTIFIERS):
            if record[name]:
                groups.setdefault((name, record[name]), []).append(index)
    links = {}
    for group in groups.values():
        for a, b in itertools.combinations(group, 2):
            match = compare(records[a], records[b], threshold)
            if match and match['verdict'] == 'same':
                links.setdefault(a, set()).add(b)
                links.setdefault(b, set()).add(a)

    contested, seen = set(), set()
    for start in links:
        if start in seen:
            continue
        linked, queue = set(), [start]
        while queue:
            index = queue.pop()
            if index not in linked:
                linked.add(index)
                queue.extend(links[index])
        seen |= linked
        if any(len({records[index][name] for index in linked} - {''}) > 1 for name in (*IDENTIFIERS, *LOCATORS)):
            contested |= linked
    return contested


def match_articles(source, united, threshold):
    """
    Ищет каждую запись Scopus во всей United и среди остальных записей Scopus.

    Возвращает на каждую запись список (где найдено, результат compare с номером строки row).
    """
    contested = _contested([*source, *united], threshold)
    found = [[] for _ in source]
    for index, record in enumerate(source):
        for where, candidates in (('United', united), ('Scopus', source[:index])):
            for row, candidate in enumerate(candidates):
                match = compare(record, candidate, threshold)
                if not match:
                    continue
                if match['verdict'] == 'same' and not match['by_id'] and index in contested:
                    match['verdict'] = 'review'
                    match['reason'] += ', but it also matches contradicting records'
                found[index].append((where, {**match, 'row': row}))
                if where == 'Scopus':
                    found[row].append((where, {**match, 'row': index}))
    return found
