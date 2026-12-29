"""
Тесты правил сопоставления. Запуск: python -m unittest
"""
import unittest

import pandas as pd

from matching import compare, make_records, match_united, match_within

BASE = {
    'Title': 'Heat transfer in layered porous media under load',
    'Year': 2025,
    'Source title': 'Journal of Heat',
    'Authors': 'Testov, A.; Sample, B.',
    'Author full names': 'Testov, Adam (11111111); Sample, Bella (22222222)',
}
PART_1 = 'Special Issue on Application of Fractional Calculus: Mathematical Modeling and Control — Part I'
PART_2 = 'Editorial: Special Issue on Application of Fractional Calculus: Mathematical Modeling and Control — Part II'


def records(*rows):
    return make_records(pd.DataFrame([{**BASE, **row} for row in rows]))


def verdict(a, b, threshold=90):
    """Вердикт для двух записей, отличающихся от BASE указанными полями."""
    match = compare(records(a)[0], records(b)[0], threshold)
    return match and match['verdict']


class CompareTest(unittest.TestCase):
    def test_same_doi_in_any_notation(self):
        self.assertEqual(verdict({'DOI': 'https://doi.org/10.1000/ABC'}, {'DOI': ' doi:10.1000/abc'}), 'same')

    def test_same_doi_when_eid_is_missing_on_one_side(self):
        self.assertEqual(verdict({'DOI': '10.1000/a', 'EID': '2-s2.0-1'}, {'DOI': '10.1000/a', 'EID': None}), 'same')

    def test_doi_match_ignores_year_and_journal(self):
        self.assertEqual(verdict({'DOI': '10.1000/a'}, {'DOI': '10.1000/a', 'Year': 2020, 'Source title': 'J. Heat'}), 'same')

    def test_contradicting_identifiers(self):
        self.assertEqual(verdict({'DOI': '10.1000/a', 'EID': '2-s2.0-1'}, {'DOI': '10.1000/a', 'EID': '2-s2.0-2'}), 'review')

    def test_same_doi_with_unrelated_title(self):
        self.assertEqual(verdict({'DOI': '10.1000/a'}, {'DOI': '10.1000/a', 'Title': 'Poetry of the XIX century'}), 'review')

    def test_same_title_with_different_doi(self):
        self.assertEqual(verdict({'DOI': '10.1000/a'}, {'DOI': '10.1000/b'}), 'review')

    def test_exact_title_confirmed_by_authors_and_journal(self):
        self.assertEqual(verdict({}, {'Title': ' Heat  transfer in layered POROUS media under load', 'Year': 2024}), 'same')

    def test_exact_title_unconfirmed(self):
        for field, value in [
            ('Source title', 'Annals of Physics'),
            ('Source title', None),
            ('Year', 2023),
            ('Volume', 12),
            ('Issue', 4),
            ('Page start', 50),
            ('Art. No.', 205),
        ]:
            with self.subTest(field=field, value=value):
                source = {'Volume': 11, 'Issue': 3, 'Page start': 40, 'Art. No.': 101}
                self.assertEqual(verdict(source, {**source, field: value}), 'review')
        strangers = {'Authors': 'Other, C.; Another, D.', 'Author full names': None}
        self.assertEqual(verdict({}, strangers), 'review')

    def test_number_notation_is_not_a_contradiction(self):
        self.assertEqual(verdict({'Volume': '7', 'Page start': '03011'}, {'Volume': 7.0, 'Page start': 3011}), 'same')

    def test_short_title_needs_the_same_place_in_the_journal(self):
        source = {'Title': 'Editorial', 'Volume': 33, 'Issue': 3, 'Art. No.': 101}
        self.assertEqual(verdict(source, {'Title': 'Editorial', 'Volume': 33}), 'review')
        self.assertEqual(verdict(source, {'Title': 'Editorial', 'Volume': 33, 'Issue': 3}), 'same')
        self.assertEqual(verdict(source, {'Title': 'Editorial', 'Art. No.': '101'}), 'same')
        # Многие номера начинаются с редакционной статьи на странице 1
        first_page = {'Title': 'Editorial', 'Page start': 1}
        self.assertEqual(verdict({**source, **first_page}, first_page), 'review')

    def test_placeholders_are_not_identifiers(self):
        self.assertEqual(verdict({'DOI': '10.1000/a'}, {'DOI': '-', 'EID': 'n/a'}), 'same')
        self.assertIsNone(verdict({'DOI': '-'}, {'DOI': '-', 'Title': 'Poetry of the XIX century'}))

    def test_similar_title_goes_to_review_within_one_year(self):
        self.assertEqual(verdict({'Title': PART_2}, {'Title': PART_1}), 'review')
        self.assertEqual(verdict({'Title': PART_2}, {'Title': PART_1, 'Year': 2024}), 'review')
        self.assertEqual(verdict({'Title': PART_2}, {'Title': PART_1, 'Year': None}), 'review')
        self.assertIsNone(verdict({'Title': PART_2}, {'Title': PART_1, 'Year': 2023}))
        self.assertIsNone(verdict({'Title': PART_2}, {'Title': PART_1}, threshold=99))

    def test_similar_title_with_different_doi_is_another_publication(self):
        self.assertEqual(verdict({'Title': PART_2, 'DOI': '10.1000/b'}, {'Title': PART_1, 'DOI': '10.1000/a'}), 'different')

    def test_similar_title_at_the_same_page_with_mistyped_doi(self):
        source = {'Title': PART_2, 'DOI': '10.1000/b', 'Page start': 7}
        self.assertEqual(verdict(source, {'Title': PART_2 + 'I', 'DOI': '10.1000/a', 'Page start': 7}), 'review')

    def test_empty_titles_do_not_match(self):
        self.assertIsNone(verdict({'Title': None}, {'Title': None}))


class AuthorsTest(unittest.TestCase):
    def test_old_united_row_with_surnames_only(self):
        united = {'Authors': 'Testov A', 'Authors.1': 'TÉSTOV A.; Sample B.', 'Author full names': None}
        self.assertEqual(verdict({}, united), 'same')

    def test_full_names_shifted_to_the_neighbour_column(self):
        united = {'Authors': 'Testov', 'Authors.1': BASE['Author full names'], 'Author full names': None}
        self.assertEqual(verdict({}, united), 'same')

    def test_less_than_half_of_authors_is_not_enough(self):
        united = {'Authors': 'Testov, A.; B, X.; C, X.', 'Author full names': None}
        self.assertEqual(verdict({}, united), 'review')


class MatchTest(unittest.TestCase):
    def test_all_candidates_are_reported_not_only_the_first(self):
        [matches] = match_united(records({'Title': PART_2}), records({'Title': PART_1}, {'Title': PART_1 + 'I'}, {}), 90)
        self.assertEqual([(m['row'], m['verdict']) for m in matches], [(0, 'review'), (1, 'review')])

    def test_confirmed_match_wins_over_similar_titles(self):
        source = records({'Title': PART_2, 'DOI': '10.1000/b'})
        united = records({'Title': PART_1}, {'Title': PART_2, 'DOI': '10.1000/b'})
        [matches] = match_united(source, united, 90)
        self.assertEqual([(m['row'], m['verdict']) for m in matches], [(1, 'same')])

    def test_one_united_row_for_two_different_publications(self):
        source = records({'DOI': '10.1000/a'}, {'DOI': '10.1000/b'})
        result = match_united(source, records({}), 90)
        self.assertEqual([[m['verdict'] for m in matches] for matches in result], [['review'], ['review']])

    def test_identifier_match_survives_a_rival_title_match(self):
        source = records({'DOI': '10.1000/a', 'EID': '2-s2.0-1'}, {'EID': '2-s2.0-2'})
        result = match_united(source, records({'DOI': '10.1000/a'}), 90)
        self.assertEqual([[m['verdict'] for m in matches] for matches in result], [['same'], ['review']])

    def test_repeated_scopus_row_is_not_ambiguous(self):
        result = match_united(records({'DOI': '10.1000/a'}, {'DOI': '10.1000/a'}), records({}), 90)
        self.assertEqual([[m['verdict'] for m in matches] for matches in result], [['same'], ['same']])

    def test_repeat_inside_scopus(self):
        rows = records({'DOI': '10.1000/a'}, {'DOI': '10.1000/z', 'Title': 'Something else'}, {'DOI': '10.1000/a'})
        result = match_within(rows, [], [0, 1, 2], 90)
        self.assertEqual({row: [(m['row'], m['verdict']) for m in found] for row, found in result.items()},
                         {0: [], 1: [], 2: [(0, 'same')]})

    def test_repeat_of_a_row_already_found_in_united(self):
        rows = records({'DOI': '10.1000/a', 'Title': None}, {'DOI': '10.1000/a'})
        self.assertEqual(match_within(rows, [1], [0], 90)[0][0]['row'], 1)

    def test_ambiguity_does_not_hide_other_candidates(self):
        source = records({'DOI': '10.1000/a'}, {'DOI': '10.1000/b'})
        united = records({}, {'Source title': 'Annals of Physics'})
        self.assertEqual([m['row'] for m in match_united(source, united, 90)[0]], [0, 1])


if __name__ == '__main__':
    unittest.main()
