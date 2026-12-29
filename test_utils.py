"""
Тесты обработки, экспорта и обогащения. Запуск: python -m unittest
"""
import csv
import io
import itertools
import unittest

import openpyxl
import pandas as pd
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.styles import PatternFill

from utils import (
    DIFFERENT,
    SAME,
    build_results,
    enrich_united,
    export_report,
    export_to_excel_with_highlighting,
    process_scopus_data,
    read_table,
)

HEADERS = [
    'Departament', 'Authors', 'Authors.1', 'Author full names', 'Title', 'Year', 'Source title', 'Volume', 'Issue',
    'Art. No.', 'Page start', 'Page end', 'Page count', 'Source', 'Təqdimat', 'Data', 'Amount', 'Quartil', 'DOI', 'EID',
]
UNITED_HEADERS = ['Authors' if name == 'Authors.1' else name for name in HEADERS[:18]]
PHYSICS = 'Testov, Adam, Department of Physics, Khazar University, Baku, Azerbaijan'
NO_DEPARTMENT = 'Testov, Adam, Khazar University, Baku, Azerbaijan'


def article(number, **fields):
    """Строка Scopus с уникальными названием и идентификаторами."""
    names = ['one apple', 'second bridge over water', 'third', 'fourth castle in the northern mountains', 'fifth', 'sixth']
    return {
        'Authors': 'Testov, A.; Sample, B.',
        'Author full names': 'Testov, Adam (11111111); Sample, Bella (22222222)',
        'Authors with affiliations': f'{PHYSICS}; Sample, Bella, Other University, Oslo, Norway',
        'Title': f'A long enough study of {names[number]}',
        'Year': 2025,
        'Source title': 'Journal of Tests',
        'Volume': 10 + number,
        'DOI': f'10.1000/Test.{number}',
        'EID': f'2-s2.0-{number}',
        **fields,
    }


def united_row(number, **fields):
    """Та же публикация в старом формате United: без DOI и EID."""
    row = {**article(number), 'Authors.1': 'Testov A.; Sample B.', 'Authors': 'Testov, A.', 'Source': 'Scopus', **fields}
    return {name: row.get(name) for name in HEADERS[:18]}


def process(source, united, decisions=None, **options):
    options = {'affiliation_keywords': ['Khazar'], **options}
    united = pd.DataFrame(united, columns=HEADERS[:18]) if isinstance(united, list) else united
    analysis = process_scopus_data(pd.DataFrame(source), united, **options)
    return (analysis, *build_results(analysis, decisions))


def upload(name, data):
    file = io.BytesIO(data)
    file.name = name
    return file


def united_file(rows, headers=UNITED_HEADERS):
    """Книга United с оформлением, которое нельзя потерять."""
    book = openpyxl.Workbook()
    book.active.title = 'Notes'
    book.active['A1'] = 'keep me'
    sheet = book.create_sheet('Last')
    sheet.append(headers)
    for row in rows:
        sheet.append([] if row is None else [row.get(name) for name in HEADERS[:18]])
    sheet.auto_filter.ref = f'A1:Q{sheet.max_row}'
    return book, sheet


def saved(book):
    buffer = io.BytesIO()
    book.save(buffer)
    return buffer.getvalue()


class ProcessTest(unittest.TestCase):
    def test_department_is_not_the_first_name(self):
        _, result, stats, _ = process([article(0, **{'Authors with affiliations': NO_DEPARTMENT}), article(1)], [])
        self.assertEqual(result['Departament'].tolist(), ['', 'Department of Physics'])
        self.assertEqual(result['_highlight'].tolist(), [True, False])
        self.assertEqual(stats['highlighted_depts'], 1)

    def test_years_written_as_text(self):
        source = [article(0, Year='2025'), article(1, Year=' 2025.0 '), article(2, Year='2024'), article(3, Year=None)]
        _, result, stats, report = process(source, [], year=2025)
        self.assertEqual(result['Year'].tolist(), [2025, 2025])
        self.assertEqual(stats['after_year_filter_scopus'], 2)
        self.assertEqual(report['Status'].tolist(), ['New', 'New', 'Excluded by year', 'Excluded by year'])

    def test_year_filter_does_not_hide_united(self):
        _, result, stats, report = process([article(0), article(1)], [united_row(0, Year='2024')], year=[2025])
        self.assertEqual(result['DOI'].tolist(), ['10.1000/Test.1'])
        self.assertEqual(stats['duplicates_united'], 1)
        self.assertEqual(report.loc[0, ['Status', 'Matched in', 'Matched row']].tolist(), ['Duplicate', 'United', '2'])

    def test_repeat_inside_scopus(self):
        _, result, stats, report = process([article(0), article(0)], [])
        self.assertEqual(len(result), 1)
        self.assertEqual(stats['duplicates_scopus'], 1)
        self.assertEqual(report.loc[1, ['Status', 'Matched in', 'Matched row']].tolist(), ['Duplicate', 'Scopus', '2'])

    def test_repeat_before_a_row_found_in_united(self):
        source = [article(0, Title=None), article(0)]
        _, result, _, report = process(source, [united_row(0)])
        self.assertEqual(len(result), 0)
        self.assertEqual(report['Matched in'].tolist(), ['Scopus', 'United'])

    def test_row_without_identifiers_does_not_hide_different_articles(self):
        for order in itertools.permutations(['10.1000/a', None, '10.1000/b']):
            with self.subTest(order=order):
                _, result, stats, _ = process([article(0, DOI=doi, EID=None) for doi in order], [])
                self.assertEqual((len(result), stats['needs_review'], stats['duplicates_scopus']), (1, 2, 0))

    def test_reason_shows_contradicting_values(self):
        _, _, _, report = process([article(0)], [united_row(0, Volume=99)])
        self.assertIn('different Volume (10 / 99)', report['Reason'][0])

    def test_repeat_with_another_affiliation_is_not_lost(self):
        foreign = article(0, **{'Authors with affiliations': 'Testov, Adam, Other University, Oslo'})
        _, result, _, _ = process([foreign, article(0)], [])
        self.assertEqual(len(result), 1)

    def test_exclusions_are_explained(self):
        source = [
            article(0, Title='Correction: something'),
            article(1, **{'Authors with affiliations': 'Testov, Adam, Khazar Institute of X, Iran'}),
        ]
        _, result, stats, report = process(source, [], title_exclude_keywords=['correction:'],
                                           affiliation_exclude_keywords=['Khazar Institute of'])
        self.assertEqual(report['Status'].tolist(), ['Excluded by title', 'No affiliated authors'])
        self.assertEqual((stats['excluded_by_title'], stats['no_affiliated_authors']), (1, 1))
        self.assertEqual(result.drop(columns=['_highlight', '_highlight_reason']).columns.tolist(), HEADERS)
        self.assertEqual(len(result), 0)

    def test_decisions_on_ambiguous_pairs(self):
        source = [article(0, Title='Special issue on numerical modeling and control, Part II')]
        united = [united_row(0, Title=f'Special issue on numerical modeling and control, Part {part}') for part in ('I', 'III')]
        for decisions, status, exported in [
            (None, 'Needs review', 0),
            ([DIFFERENT, ''], 'Needs review', 0),
            ([DIFFERENT, DIFFERENT], 'New', 1),
            ([DIFFERENT, SAME], 'Duplicate', 0),
        ]:
            with self.subTest(decisions=decisions):
                analysis, result, stats, report = process(source, united, decisions)
                self.assertEqual(len(analysis['pairs']), 2)
                self.assertEqual(report['Status'].tolist(), [status])
                self.assertEqual((len(result), stats['new_articles']), (exported, exported))

    def test_decisions_stay_with_their_pairs(self):
        title = 'Special issue on numerical modeling and control, Part'
        source = [
            article(0, Title=f'{title} I'),
            article(1, Title=f'{title} II', DOI=None, EID=None),
        ]
        # Строка 2 непохожа, 3 похожа, но с другим DOI, 4 требует решения
        united = pd.DataFrame([
            united_row(5),
            {**united_row(0, Title=f'{title} III'), 'DOI': '10.1000/other'},
            united_row(0, Title=f'{title} IIII'),
        ])
        pairs = process(source, united)[0]['pairs']
        self.assertEqual(pairs[['Scopus row', 'Matched in', 'Matched row']].values.tolist(),
                         [[2, 'United', 4], [3, 'United', 3], [3, 'United', 4], [3, 'Scopus', 2]])
        analysis, _, _, report = process(source, united, [DIFFERENT, DIFFERENT, DIFFERENT, SAME])
        self.assertEqual(report['Status'].tolist(), ['New', 'Duplicate'])
        self.assertEqual(report.loc[1, ['Matched in', 'Matched row']].tolist(), ['Scopus', '2'])
        self.assertEqual(process(source, united, [DIFFERENT, SAME, DIFFERENT, DIFFERENT])[3]['Status'][1], 'Duplicate')
        data, _ = united_file([united_row(5)])
        self.assertEqual(
            enrich_united(saved(data), 'u.xlsx', 'Last', analysis, ['', '', '', SAME])[1],
            {'DOI': 0, 'EID': 0, 'skipped': 0}
        )

    def test_similar_title_with_another_doi_is_new_and_noted(self):
        source = [article(0, Title=f'Special issue on numerical modeling and control, Part {part}', DOI=f'10.1000/{part}',
                          EID=f'2-s2.0-{len(part)}') for part in ('I', 'II')]
        _, result, stats, report = process(source, [])
        self.assertEqual(len(result), 2)
        self.assertEqual(stats['similar_but_new'], 1)
        self.assertIn('different DOI', report['Reason'][1])


class ExportTest(unittest.TestCase):
    def test_main_file_keeps_the_transfer_format(self):
        source = [
            article(0),
            article(1, **{'Authors with affiliations': NO_DEPARTMENT, 'DOI': None}),
        ]
        _, result, _, _ = process(source, [])
        buffer = io.BytesIO()
        export_to_excel_with_highlighting(result, buffer)
        book = openpyxl.load_workbook(buffer)
        self.assertEqual(len(book.sheetnames), 1)
        sheet = book.active
        self.assertEqual([cell.value for cell in sheet[1]], HEADERS)
        self.assertEqual((sheet['S2'].value, sheet['T2'].value), ('10.1000/Test.0', '2-s2.0-0'))
        self.assertEqual((sheet['S3'].value, sheet['T3'].value), (None, '2-s2.0-1'))
        self.assertEqual([sheet[f'A{row}'].fill.fill_type for row in (2, 3)], [None, 'solid'])
        self.assertTrue(sheet['A3'].fill.start_color.rgb.endswith('FFFF00'))

    def test_report_contains_articles_and_pairs(self):
        analysis, _, stats, report = process([article(0)], [united_row(0, **{'Source title': 'Elsewhere'})], [SAME])
        book = openpyxl.load_workbook(io.BytesIO(export_report(report, analysis['pairs'].assign(Decision=[SAME]), stats)))
        self.assertEqual(book.sheetnames, ['Summary', 'Articles', 'Pairs'])
        self.assertEqual((book['Articles'].max_row, book['Pairs'].max_row), (2, 2))


    def test_imported_text_is_never_a_formula(self):
        source = [
            article(0, Title='=1+1', **{'Source title': '#N/A'}),
            article(1, Title='=2+2', **{'Source title': 'Elsewhere'}),
            article(2, Year=2020, Title='=3+3'),
        ]
        analysis, result, stats, report = process(source, [united_row(1, Title='=2+2')], year=2025)
        buffer = io.BytesIO()
        export_to_excel_with_highlighting(result, buffer)
        books = [buffer, io.BytesIO(export_report(report, analysis['pairs'], stats))]
        cells = [cell for book in books for sheet in openpyxl.load_workbook(book) for row in sheet for cell in row]
        texts = {cell.value: cell.data_type for cell in cells if str(cell.value)[:1] in '=#'}
        self.assertEqual(texts, {'=1+1': 's', '=2+2': 's', '=3+3': 's', '#N/A': 's'})


class ReadTableTest(unittest.TestCase):
    def test_csv_from_scopus_and_from_excel(self):
        for delimiter in ',;\t':
            for encoding in ('utf-8', 'utf-8-sig'):
                with self.subTest(delimiter=delimiter, encoding=encoding):
                    text = '\r\n'.join(delimiter.join(line) for line in [
                        ['Title', 'Year', 'Authors', 'Authors', 'Art. No.', 'doi'],
                        ['"Quoted, title; ə"', '2025', 'A', 'B', '012345', '10.1000/a'],
                        [],
                        ['Second', '2024', 'A', 'B', '7', ''],
                    ])
                    df = read_table(upload('a.CSV', text.encode(encoding)), ['Title', 'Year'])
                    self.assertEqual(df['Title'][0], 'Quoted, title; ə')
                    self.assertEqual(df['Title'][2], 'Second')
                    self.assertEqual(df['Year'][0], 2025)
                    self.assertEqual(df['Art. No.'][0], '012345')
                    self.assertEqual(df['Authors.1'][0], 'B')
                    self.assertEqual(df['DOI'][0], '10.1000/a')

    def test_extra_delimiter_does_not_shift_columns(self):
        df = read_table(upload('a.csv', b'Authors;Title;Year\nA;First;2025;\nB;Second;2025;\n'), ['Title', 'Year'])
        self.assertEqual(df['Title'].tolist(), ['First', 'Second'])

    def test_control_characters_do_not_break_export(self):
        df = read_table(upload('a.csv', b'Title,Year\nBroken\x0btitle,2025\n'), ['Title', 'Year'])
        self.assertEqual(df['Title'][0], 'Broken title')

    def test_problems_are_named(self):
        with self.assertRaisesRegex(ValueError, 'DOI'):
            read_table(upload('a.csv', b'Title,Year,DOI,doi\nx,2025,,\n'), ['Title', 'Year'])
        for name in ('DOI', 'EID'):
            with self.assertRaisesRegex(ValueError, name):
                read_table(upload('a.csv', f'Title,Year,{name},{name}\nx,2025,,\n'.encode()), ['Title', 'Year'])
            book, _ = united_file([], UNITED_HEADERS + [name, name])
            with self.assertRaisesRegex(ValueError, name):
                read_table(upload('a.xlsx', saved(book)), ['Title', 'Year'], 'Last')
        with self.assertRaisesRegex(ValueError, 'Title'):
            read_table(upload('a.csv', b'Name,Year\nx,2025\n'), ['Title', 'Year'])
        with self.assertRaisesRegex(ValueError, 'UTF-8'):
            read_table(upload('a.csv', 'Title,Year\nЖ,2025\n'.encode('cp1251')), ['Title', 'Year'])


class EnrichTest(unittest.TestCase):
    def enrich(self, data, source, name='united.xlsx', decisions=None):
        united = read_table(upload(name, data), ['Title', 'Year'], 'Last')
        analysis = process(source, united)[0]
        return enrich_united(data, name, 'Last', analysis, decisions)

    def test_copy_keeps_structure_and_formatting(self):
        book, sheet = united_file([united_row(0), None, united_row(1), united_row(2)])
        sheet['E2'].fill = PatternFill(start_color='FF00FF00', end_color='FF00FF00', fill_type='solid')
        sheet['A2'] = CellRichText('Center ', TextBlock(InlineFont(b=True), 'bold'))
        sheet.row_dimensions[4].hidden = True
        sheet['S5'] = 'a note without a header'
        original = saved(book)
        before = bytes(original)

        data, stats = self.enrich(original, [article(0), article(1), article(2), article(3)])

        self.assertEqual(original, before)
        self.assertEqual(stats, {'DOI': 2, 'EID': 3, 'skipped': 1})
        copy = openpyxl.load_workbook(io.BytesIO(data), rich_text=True)
        self.assertEqual(copy.sheetnames, ['Notes', 'Last'])
        self.assertEqual(copy['Notes']['A1'].value, 'keep me')
        last = copy['Last']
        self.assertEqual([[last.cell(row, col).value for col in (19, 20)] for row in range(1, 6)], [
            ['DOI', 'EID'],
            ['10.1000/Test.0', '2-s2.0-0'],
            [None, None],
            ['10.1000/Test.1', '2-s2.0-1'],
            ['a note without a header', '2-s2.0-2'],
        ])
        self.assertEqual([cell.value for cell in last[1]][:18], UNITED_HEADERS)
        self.assertIsInstance(last['A2'].value, CellRichText)
        self.assertEqual(last['S2'].fill.start_color.rgb, 'FF00FF00')
        self.assertTrue(last.row_dimensions[4].hidden)
        self.assertEqual(last.auto_filter.ref, 'A1:Q5')

    def test_enriched_copy_is_recognised_by_identifiers(self):
        book, _ = united_file([united_row(0)])
        data, _ = self.enrich(saved(book), [article(0)])
        united = read_table(upload('u.xlsx', data), ['Title', 'Year'], 'Last')
        _, result, _, report = process([article(0, Title='Completely renamed'), article(0)], united)
        self.assertEqual(report['Reason'][1], 'Same DOI and EID')
        self.assertEqual(self.enrich(data, [article(0)])[1], {'DOI': 0, 'EID': 0, 'skipped': 0})

    def test_existing_identifiers_are_not_replaced(self):
        book, sheet = united_file([united_row(0), united_row(1)], UNITED_HEADERS + ['EID', 'doi'])
        sheet['T2'] = '10.1000/TEST.0'
        sheet['T3'] = '10.1000/other'
        data, stats = self.enrich(saved(book), [article(0), article(1)], decisions=[SAME])
        last = openpyxl.load_workbook(io.BytesIO(data))['Last']
        self.assertEqual([[cell.value for cell in row] for row in last['S1:T3']],
                         [['EID', 'doi'], ['2-s2.0-0', '10.1000/TEST.0'], [None, '10.1000/other']])
        self.assertEqual(stats, {'DOI': 0, 'EID': 1, 'skipped': 0})

    def test_only_confident_or_confirmed_matches(self):
        book, _ = united_file([united_row(0, **{'Source title': 'Elsewhere'})])
        self.assertEqual(self.enrich(saved(book), [article(0)])[1]['DOI'], 0)
        self.assertEqual(self.enrich(saved(book), [article(0)], decisions=[DIFFERENT])[1]['DOI'], 0)
        self.assertEqual(self.enrich(saved(book), [article(0)], decisions=[SAME])[1]['DOI'], 1)

    def test_contradicting_rows_are_not_filled(self):
        headers = UNITED_HEADERS + ['DOI', 'EID']
        # Одна запись Scopus и две строки United с разными EID
        book, sheet = united_file([united_row(0), united_row(0)], headers)
        sheet['S2'], sheet['T2'], sheet['T3'] = '10.1000/Test.0', '2-s2.0-7', '2-s2.0-8'
        for decisions in (None, [SAME]):
            data, stats = self.enrich(saved(book), [article(0, EID=None)], decisions=decisions)
            self.assertEqual((stats['DOI'], stats['EID']), (0, 0))
        # Человек отнёс запись к обеим противоречащим строкам или только к одной
        book, sheet = united_file([united_row(0), united_row(0)], headers)
        sheet['T2'], sheet['T3'] = '2-s2.0-7', '2-s2.0-8'
        for decisions, filled in [([SAME, SAME], 0), ([SAME, DIFFERENT], 1)]:
            self.assertEqual(self.enrich(saved(book), [article(0, EID=None)], decisions=decisions)[1]['DOI'], filled)
        # DOI скопирован в строку другой статьи
        book, sheet = united_file([united_row(0, **{'Art. No.': 1})], headers)
        sheet['S2'] = '10.1000/Test.0'
        self.assertEqual(self.enrich(saved(book), [article(0, **{'Art. No.': 2})])[1]['EID'], 0)

    def test_formulas_stay_and_filled_cells_are_text(self):
        book, sheet = united_file([united_row(0)])
        sheet['Q2'] = '=1+1'
        doi = '=HYPERLINK("https://doi.org/10.1000/Test.0")'
        data, _ = self.enrich(saved(book), [article(0, DOI=doi)])
        last = openpyxl.load_workbook(io.BytesIO(data))['Last']
        self.assertEqual((last['Q2'].value, last['Q2'].data_type), ('=1+1', 'f'))
        self.assertEqual((last['S2'].value, last['S2'].data_type), ('10.1000/Test.0', 's'))

    def test_two_scopus_records_for_one_row(self):
        book, _ = united_file([united_row(0)])
        source = [article(0), article(0, DOI='10.1000/other', EID='2-s2.0-99')]
        for decisions in (None, [SAME] * 3):
            self.assertEqual(self.enrich(saved(book), source, decisions=decisions)[1]['DOI'], 0)

    def test_csv(self):
        buffer = io.StringIO()
        writer = csv.writer(buffer, delimiter=';')
        writer.writerow(UNITED_HEADERS)
        writer.writerow([])
        writer.writerow(['' if value is None else value for value in united_row(0, Departament='Mərkəz').values()])
        data, stats = self.enrich(buffer.getvalue().encode('utf-8-sig'), [article(0)], name='united.csv')
        rows = list(csv.reader(io.StringIO(data.decode('utf-8-sig')), delimiter=';'))
        self.assertEqual(rows[0], UNITED_HEADERS + ['DOI', 'EID'])
        self.assertEqual((rows[2][0], rows[2][18:]), ('Mərkəz', ['10.1000/Test.0', '2-s2.0-0']))
        self.assertTrue(data.startswith(b'\xef\xbb\xbf'))
        self.assertEqual(stats, {'DOI': 1, 'EID': 1, 'skipped': 0})


if __name__ == '__main__':
    unittest.main()
