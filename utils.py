"""
Утилиты для обработки данных Scopus
"""
import copy
import csv
import io
import re

import openpyxl
import pandas as pd
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import PatternFill

from matching import IDENTIFIERS, find_identifier, make_records, match_articles, normalize_title

# Решения человека по спорной паре; пустая строка - решения нет
SAME = 'Same publication'
DIFFERENT = 'Different publications'

OUTPUT_COLUMNS = [
    'Departament', 'Authors', 'Authors.1', 'Author full names', 'Title', 'Year', 'Source title', 'Volume', 'Issue',
    'Art. No.', 'Page start', 'Page end', 'Page count', 'Source', 'Təqdimat', 'Data', 'Amount', 'Quartil',
    'DOI', 'EID', '_highlight', '_highlight_reason'
]
PAIR_FIELDS = ['Title', 'Source title', 'Year', 'Authors', 'DOI', 'EID']
PAIR_COLUMNS = [
    'Decision', 'Reason', *[name for field in PAIR_FIELDS for name in (field, f'Matched {field}')],
    'Scopus row', 'Matched in', 'Matched row'
]


def _decode_csv(data):
    """
    Возвращает текст CSV и разделитель, определённый по строке заголовков.
    """
    try:
        text = data.decode('utf-8-sig')
    except UnicodeDecodeError:
        raise ValueError('The CSV file is not in UTF-8. In Excel, save it as "CSV UTF-8" or .xlsx') from None
    header = text.split('\n', 1)[0]
    return text, max(',;\t', key=header.count)


def _csv_value(value):
    # Ведущие нули ("012345") - часть номера статьи, такие значения остаются текстом
    if isinstance(value, str) and re.fullmatch(r'0|[1-9]\d{0,14}', value):
        return int(value)
    return value


def read_table(file, required, sheet_name=0):
    """
    Читает загруженный файл Excel или CSV.

    Параметры:
    - file: объект с name и getvalue() (UploadedFile из Streamlit)
    - required: обязательные колонки
    - sheet_name: лист Excel
    """
    data = file.getvalue()
    # Заголовки читаются отдельно: pandas переименовывает второй DOI в DOI.1
    if file.name.lower().endswith('.csv'):
        text, delimiter = _decode_csv(data)
        text = ILLEGAL_CHARACTERS_RE.sub(' ', text)  # Excel не принимает управляющие символы
        # Пустые строки сохраняются, чтобы номера строк совпадали с файлом.
        # Без index_col=False лишний разделитель в конце строк сдвигает столбцы
        df = pd.read_csv(io.StringIO(text), sep=delimiter, dtype=str, keep_default_na=False, na_values=[''],
                         skip_blank_lines=False, index_col=False)
        df = df.apply(lambda column: column.map(_csv_value))
        header = next(csv.reader(io.StringIO(text, newline=''), delimiter=delimiter))
    else:
        df = pd.read_excel(io.BytesIO(data), sheet_name=sheet_name)
        header = pd.read_excel(io.BytesIO(data), sheet_name=sheet_name, header=None, nrows=1).iloc[0]

    names = [str(name).strip().upper() for name in header]
    for name in IDENTIFIERS:
        if names.count(name) > 1:
            raise ValueError(f'{file.name}: more than one {name} column')

    df = df.rename(columns={
        name: str(name).strip().upper() for name in df.columns if str(name).strip().upper() in IDENTIFIERS
    })
    missing = [name for name in required if name not in df.columns]
    if missing:
        raise ValueError(f"{file.name}: missing columns {', '.join(missing)}. Check the file and the sheet name")
    return df


def extract_affiliation_authors(authors_with_affiliations, author_full_names, keywords, exclude_keywords=None):
    """
    Извлекает авторов из строки с аффилиациями, в именах которых есть слова из `keywords`.

    Параметры:
    - authors_with_affiliations: строка "LastName, FirstName, affiliation; LastName, FirstName, affiliation; ..."
    - author_full_names: строка с полными именами и ID "Name (ID); Name (ID); ..."
    - keywords: список ключевых слов для поиска университета
    - exclude_keywords: список ключевых слов для исключения из результатов (опционально)

    Возвращает:
    - dict с информацией об авторах искомых аффиляций:
        {
            'authors_short': 'LastName, F.; LastName2, F.',  # Краткие имена
            'authors_with_ids': 'Full Name (ID); Full Name2 (ID)',  # С ID
            'authors_full': 'Full Name; Full Name2',  # Полные имена
            'departments': ['Dept1', 'Dept2'],  # Департаменты авторов (может быть пустая строка)
            'count': 2  # Количество авторов
        }
    """
    if pd.isna(authors_with_affiliations):
        return {'authors_short': '', 'authors_with_ids': '', 'authors_full': '', 'departments': [], 'count': 0}

    # Разбиваем на отдельных авторов (разделитель - точка с запятой)
    author_blocks = str(authors_with_affiliations).split(';')

    affiliate_authors_short = []
    affiliate_authors_with_ids = []
    affiliate_authors_full = []
    affiliate_authors_departments = []

    # Парсим author_full_names для получения ID
    full_names_dict = {}
    if not pd.isna(author_full_names):
        # Формат: "LastName, FirstName (ID); LastName, FirstName (ID); ..."
        full_name_parts = str(author_full_names).split(';')
        for part in full_name_parts:
            part = part.strip()
            # Извлекаем имя и ID
            match = re.match(r'(.+?)\s*\((\d+)\)', part)
            if match:
                name = match.group(1).strip()
                author_id = match.group(2).strip()
                # Создаем ключ по фамилии для поиска
                name_parts = name.split(',')
                if len(name_parts) >= 1:
                    last_name = name_parts[0].strip()
                    full_names_dict[last_name] = {'full': name, 'id': author_id}

    # Проверяем каждого автора
    for block in author_blocks:
        block = block.strip()
        if not block:
            continue

        # Проверяем, содержит ли блок ключевые слова нужной аффиляции
        is_affiliated = any(keyword.lower() in block.lower() for keyword in keywords)

        # Проверяем исключения
        if is_affiliated and exclude_keywords:
            is_excluded = any(exclude_keyword.lower() in block.lower() for exclude_keyword in exclude_keywords)
            if is_excluded:
                is_affiliated = False

        if is_affiliated:
            # Извлекаем имя автора (формат: "LastName, FirstName, affiliation, affiliation, ...")
            # Имя автора - это первые две части до запятых
            parts = block.split(',')
            if len(parts) >= 2:
                # Извлекаем департамент - то что идет перед найденным ключевым словом
                department = ''
                for keyword in keywords:
                    # Ищем индекс части содержащей ключевое слово
                    for idx, part in enumerate(parts):
                        if keyword.lower() in part.lower():
                            # Берем предыдущую часть как департамент
                            if idx > 2:  # 0 и 1 - это имя автора, департамент начинается с 2
                                department = parts[idx - 1].strip()
                            break
                    if department:
                        break
                last_name = parts[0].strip()
                first_name = parts[1].strip()

                # Краткое имя: "LastName, F."
                first_initial = first_name[0] + '.' if first_name else ''
                short_name = f"{last_name}, {first_initial}"
                affiliate_authors_short.append(short_name)

                # Полное имя с ID из author_full_names
                if last_name in full_names_dict:
                    full_info = full_names_dict[last_name]
                    affiliate_authors_with_ids.append(f"{full_info['full']} ({full_info['id']})")
                    affiliate_authors_full.append(full_info['full'])
                else:
                    # Если ID не найден, используем имя без ID
                    full_name = f"{last_name}, {first_name}"
                    affiliate_authors_with_ids.append(full_name)
                    affiliate_authors_full.append(full_name)

                # Добавляем департамент
                affiliate_authors_departments.append(department)

    return {
        'authors_short': '; '.join(affiliate_authors_short),
        'authors_with_ids': '; '.join(affiliate_authors_with_ids),
        'authors_full': '; '.join(affiliate_authors_full),
        'departments': affiliate_authors_departments,
        'count': len(affiliate_authors_short)
    }


def _text(value):
    return '' if pd.isna(value) else str(value)


def _pair(source_row, article, match, matched_in, matched):
    pair = {'Decision': '', 'Reason': match['reason'], 'Scopus row': source_row + 2,
            'Matched in': matched_in, 'Matched row': match['row'] + 2}
    for field in PAIR_FIELDS:
        pair[field] = _text(article.get(field))
        pair[f'Matched {field}'] = _text(matched.get(field))
    # В United столбец Authors содержит только авторов университета, полный список - в Authors.1
    pair['Matched Authors'] = _text(matched.get('Authors.1')) or pair['Matched Authors']
    return pair


def process_scopus_data(df_source, df_existing, threshold=90, year=None, title_exclude_keywords=None,
                        affiliation_keywords=(), affiliation_exclude_keywords=None):
    """
    Сопоставляет выгрузку Scopus с United и отбирает пары, которые должен решить человек.

    Параметры:
    - df_source: DataFrame с исходными данными Scopus
    - df_existing: DataFrame с существующими данными United
    - threshold: порог сходства названий, с которого пара попадает на проверку
    - year: год(ы) для фильтрации статей Scopus. United не фильтруется
        None - без фильтрации (все годы)
        int - один год (например, 2025)
        list - несколько лет (например, [2024, 2025])
    - title_exclude_keywords: список подстрок для исключения статей по Title (case-insensitive)
    - affiliation_keywords: список ключевых слов для поиска авторов из аффилированных учреждений
    - affiliation_exclude_keywords: список ключевых слов для исключения из результатов поиска аффилиаций

    Возвращает dict для build_results и enrich_united:
    - source, existing: исходные таблицы
    - source_records, existing_records: записи для сравнения
    - found: [(где найдено, совпадение)] для каждой строки Scopus без учёта фильтров
    - excluded: {строка: статус} для отсеянных фильтрами
    - authors: {строка: результат extract_affiliation_authors}
    - matches: то же для статей, прошедших фильтры: {строка: [(где найдено, совпадение)]}
    - pairs: DataFrame со спорными парами
    """
    df_source = df_source.reset_index(drop=True)
    df_existing = df_existing.reset_index(drop=True)
    years = pd.to_numeric(df_source['Year'], errors='coerce')
    selected_years = [year] if isinstance(year, int) else year

    source_records = make_records(df_source)
    existing_records = make_records(df_existing)
    found = match_articles(source_records, existing_records, threshold)

    excluded, authors = {}, {}
    for row, article in df_source.iterrows():
        title = _text(article['Title']).lower()
        if selected_years is not None and years[row] not in selected_years:
            excluded[row] = 'Excluded by year'
        elif any(keyword.lower() in title for keyword in title_exclude_keywords or []):
            excluded[row] = 'Excluded by title'
        else:
            authors[row] = extract_affiliation_authors(
                article['Authors with affiliations'],
                article['Author full names'],
                affiliation_keywords,
                affiliation_exclude_keywords
            )
            if authors[row]['count'] == 0:
                excluded[row] = 'No affiliated authors'

    kept = [row for row in df_source.index if row not in excluded]
    # Повтор внутри Scopus ищется среди найденных в United и предыдущих строк, чтобы одна из копий осталась
    known = {row for row in kept if any(where == 'United' and match['verdict'] == 'same' for where, match in found[row])}
    order = {row: position for position, row in enumerate(sorted(kept, key=lambda row: row not in known))}

    matches, pairs = {}, []
    for row in kept:
        matches[row] = [
            (where, match) for where, match in found[row]
            if where == 'United' or (row not in known and order.get(match['row'], len(order)) < order[row])
        ]
        if any(match['verdict'] == 'same' for _, match in matches[row]):
            continue
        for matched_in, match in matches[row]:
            if match['verdict'] == 'review':
                table = df_existing if matched_in == 'United' else df_source
                pairs.append(_pair(row, df_source.loc[row], match, matched_in, table.loc[match['row']]))

    return {
        'source': df_source,
        'existing': df_existing,
        'source_records': source_records,
        'existing_records': existing_records,
        'found': found,
        'excluded': excluded,
        'authors': authors,
        'matches': matches,
        'pairs': pd.DataFrame(pairs, columns=PAIR_COLUMNS),
    }


def _article_status(matches, decisions):
    """
    Возвращает статус, причину и совпадения, на которых он основан.
    """
    same = [(where, match) for where, match in matches if match['verdict'] == 'same']
    if same:
        return 'Duplicate', same[0][1]['reason'], same

    review = [(where, match) for where, match in matches if match['verdict'] == 'review']
    marked_same = [pair for pair, decision in zip(review, decisions) if decision == SAME]
    if marked_same:
        return 'Duplicate', f"Marked as the same publication. {marked_same[0][1]['reason']}", marked_same
    unresolved = [pair for pair, decision in zip(review, decisions) if decision != DIFFERENT]
    if unresolved:
        return 'Needs review', unresolved[0][1]['reason'], unresolved
    if review:
        return 'New', f"Marked as different publications. {review[0][1]['reason']}", review
    if matches:
        return 'New', matches[0][1]['reason'], matches
    return 'New', '', []


def build_results(analysis, decisions=None):
    """
    Применяет решения человека к результату process_scopus_data.

    Параметры:
    - analysis: результат process_scopus_data
    - decisions: SAME, DIFFERENT или '' для каждой строки analysis['pairs']

    Возвращает:
    - df_result: DataFrame с новыми статьями в формате United
    - stats: словарь со статистикой обработки
    - df_report: DataFrame со статусом и причиной для каждой строки Scopus
    """
    df_source = analysis['source']
    years = pd.to_numeric(df_source['Year'], errors='coerce')
    row_decisions = {}
    for source_row, decision in zip(analysis['pairs']['Scopus row'], decisions or [''] * len(analysis['pairs'])):
        row_decisions.setdefault(source_row - 2, []).append(decision)

    result_data, report = [], []
    similar_but_new = duplicates_united = 0
    for row, article in df_source.iterrows():
        if row in analysis['excluded']:
            status, reason, found = analysis['excluded'][row], '', []
        else:
            status, reason, found = _article_status(analysis['matches'][row], row_decisions.get(row, []))

        matched_in = found[0][0] if found else ''
        matched_rows = [match['row'] for where, match in found if where == matched_in]
        matched_table = analysis['existing'] if matched_in == 'United' else df_source
        report.append({
            'Scopus row': row + 2,
            'Status': status,
            'Reason': reason,
            **{field: _text(article.get(field)) for field in PAIR_FIELDS},
            'Matched in': matched_in,
            'Matched row': ', '.join(str(matched_row + 2) for matched_row in matched_rows),
            'Matched Title': _text(matched_table['Title'][matched_rows[0]]) if matched_rows else '',
        })
        duplicates_united += status == 'Duplicate' and matched_in == 'United'
        if status != 'New':
            continue
        similar_but_new += any(match['verdict'] == 'different' for _, match in found)

        # Уникальные департаменты; пустой означает, что подразделение автора не найдено
        authors_info = analysis['authors'][row]
        departments = authors_info['departments']
        needs_highlight = '' in departments

        result_data.append({
            'Departament': '; '.join(dict.fromkeys(d for d in departments if d)),
            'Authors': authors_info['authors_short'],  # Только авторы из нужных аффилиаций
            'Authors.1': article.get('Authors', ''),  # ВСЕ авторы
            'Author full names': article['Author full names'],  # ВСЕ полные имена
            'Title': article['Title'],
            'Year': _text(article['Year']) if pd.isna(years[row]) else int(years[row]),
            'Source title': article.get('Source title', ''),
            'Volume': article.get('Volume', ''),
            'Issue': article.get('Issue', ''),
            'Art. No.': article.get('Art. No.', ''),
            'Page start': article.get('Page start', ''),
            'Page end': article.get('Page end', ''),
            'Page count': article.get('Page count', ''),
            'Source': 'Scopus',
            'Təqdimat': '',
            'Data': '',
            'Amount': '',
            'Quartil': '',
            'DOI': article.get('DOI', ''),
            'EID': article.get('EID', ''),
            '_highlight': needs_highlight,
            '_highlight_reason': 'not_found' if needs_highlight else None
        })

    df_result = pd.DataFrame(result_data, columns=OUTPUT_COLUMNS)
    df_report = pd.DataFrame(report, columns=[
        'Scopus row', 'Status', 'Reason', *PAIR_FIELDS, 'Matched in', 'Matched row', 'Matched Title'
    ])
    count = df_report['Status'].value_counts().to_dict()
    stats = {
        'original_scopus_count': len(df_source),
        'original_united_count': len(analysis['existing']),
        'after_year_filter_scopus': len(df_source) - count.get('Excluded by year', 0),
        'excluded_by_title': count.get('Excluded by title', 0),
        'no_affiliated_authors': count.get('No affiliated authors', 0),
        'affiliated_articles': len(analysis['matches']),
        'duplicates_united': duplicates_united,
        'duplicates_scopus': count.get('Duplicate', 0) - duplicates_united,
        'needs_review': count.get('Needs review', 0),
        'new_articles': len(df_result),
        'similar_but_new': similar_but_new,
        'highlighted_depts': int(df_result['_highlight'].sum()),
    }
    return df_result, stats, df_report


def _write_sheet(writer, df, sheet_name='Sheet1'):
    df.to_excel(writer, sheet_name=sheet_name, index=False)
    for row in writer.sheets[sheet_name].iter_rows(min_row=2):
        for cell in row:
            if isinstance(cell.value, str):
                cell.data_type = 's'  # текст вида "=1+1" не должен стать формулой


def export_to_excel_with_highlighting(df, output, highlight_color='FFFF00'):
    """
    Экспортирует DataFrame в Excel с желтой подсветкой проблемных ячеек.

    Параметры:
    - df: DataFrame с данными (должен содержать колонки _highlight и _highlight_reason)
    - output: путь к файлу или буфер
    - highlight_color: цвет подсветки в формате RGB hex (по умолчанию желтый)
    """
    yellow_fill = PatternFill(start_color=highlight_color, end_color=highlight_color, fill_type='solid')
    with pd.ExcelWriter(output, engine='openpyxl') as writer:
        _write_sheet(writer, df.drop(columns=['_highlight', '_highlight_reason']))
        for excel_row, highlight in enumerate(df['_highlight'], 2):
            if highlight:
                # Колонка Departament
                writer.book.active.cell(row=excel_row, column=1).fill = yellow_fill


def export_report(df_report, df_pairs, stats):
    """
    Возвращает книгу Excel с отчётом: статистика, решение по каждой статье, спорные пары.
    """
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine='openpyxl') as writer:
        _write_sheet(writer, pd.DataFrame(list(stats.items()), columns=['Metric', 'Value']), 'Summary')
        _write_sheet(writer, df_report, 'Articles')
        _write_sheet(writer, df_pairs, 'Pairs')
    return buffer.getvalue()


def _identifiers_to_fill(analysis, decisions):
    """
    Возвращает {строка United: {'DOI': ..., 'EID': ...}} для уверенных и подтверждённых человеком пар.
    """
    claims = {}
    for row, matches in enumerate(analysis['found']):
        for where, match in matches:
            if where == 'United' and match['verdict'] == 'same':
                claims.setdefault(match['row'], []).append(row)
    pairs = analysis['pairs']
    for source_row, matched_in, matched_row, decision in zip(
        pairs['Scopus row'], pairs['Matched in'], pairs['Matched row'], decisions or []
    ):
        if matched_in == 'United' and decision == SAME:
            claims.setdefault(matched_row - 2, []).append(source_row - 2)

    united_rows = {}
    for united_row, source_rows in claims.items():
        for row in source_rows:
            united_rows.setdefault(row, []).append(united_row)

    result = {}
    for united_row, source_rows in claims.items():
        # Идентификаторы разных публикаций не смешиваем: сверяем и другие строки United тех же записей Scopus
        known = [analysis['source_records'][row] for row in source_rows]
        known += [analysis['existing_records'][other] for row in source_rows for other in united_rows[row]]
        if any(len({record[name] for record in known} - {''}) > 1 for name in IDENTIFIERS):
            continue
        result[united_row] = {
            name: find_identifier(name, analysis['source'][name][row])
            for name in IDENTIFIERS for row in source_rows if analysis['source_records'][row][name]
        }
    return result


def enrich_united(data, filename, sheet_name, analysis, decisions=None):
    """
    Возвращает копию United с заполненными пустыми DOI и EID.

    Параметры:
    - data: содержимое исходного файла, не изменяется
    - filename: имя файла, по нему определяется формат
    - sheet_name: лист Excel
    - analysis: результат process_scopus_data
    - decisions: SAME, DIFFERENT или '' для каждой строки analysis['pairs']

    Возвращает:
    - содержимое нового файла в том же формате
    - dict: сколько заполнено DOI и EID, сколько ячеек занято посторонним текстом (skipped)
    """
    is_csv = filename.lower().endswith('.csv')
    if is_csv:
        text, delimiter = _decode_csv(data)
        rows = list(csv.reader(io.StringIO(text, newline=''), delimiter=delimiter))
        header = rows[0]
    else:
        # rich_text сохраняет форматирование части текста внутри ячейки
        book = openpyxl.load_workbook(io.BytesIO(data), rich_text=True)
        sheet = book[sheet_name]
        header = [cell.value for cell in sheet[1]]

    def read(row, column):
        if is_csv:
            return rows[row - 1][column - 1] if column <= len(rows[row - 1]) else ''
        value = sheet.cell(row, column).value
        return '' if value is None else str(value)

    def write(row, column, value):
        if is_csv:
            line = rows[row - 1]
            line.extend([''] * (column - len(line)))
            line[column - 1] = value
            return
        cell = sheet.cell(row, column, value)
        if not cell.has_style:
            cell._style = copy.copy(sheet.cell(row, title_column)._style)

    names = ['' if name is None else str(name).strip() for name in header]
    title_column = names.index('Title') + 1
    columns = {name.upper(): column for column, name in enumerate(names, 1) if name.upper() in IDENTIFIERS}
    # Сразу после последнего заголовка: там же DOI и EID стоят в файле с новыми статьями
    last_column = max(column for column, name in enumerate(names, 1) if name)
    for name in IDENTIFIERS:
        if name not in columns:
            last_column += 1
            columns[name] = last_column
            write(1, last_column, name)

    stats = {'DOI': 0, 'EID': 0, 'skipped': 0}
    for united_row, identifiers in _identifiers_to_fill(analysis, decisions).items():
        row = united_row + 2
        if normalize_title(read(row, title_column)) != analysis['existing_records'][united_row]['title']:
            continue  # строка файла не та, что была прочитана
        for name, value in identifiers.items():
            if not read(row, columns[name]).strip():
                write(row, columns[name], value)
                stats[name] += 1
            elif not analysis['existing_records'][united_row][name]:
                stats['skipped'] += 1

    if is_csv:
        output = io.StringIO(newline='')
        csv.writer(output, delimiter=delimiter).writerows(rows)
        return output.getvalue().encode('utf-8-sig'), stats
    output = io.BytesIO()
    book.save(output)
    return output.getvalue(), stats
