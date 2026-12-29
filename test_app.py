"""
Тесты сценария приложения. Запуск: python -m unittest
"""
import io
import os
import unittest
from datetime import datetime
from unittest import mock

import openpyxl
import pandas as pd
from streamlit.testing.v1 import AppTest

from test_utils import article, united_row
from utils import DIFFERENT, SAME


def upload(name, rows):
    """AppTest не умеет загружать файлы, поэтому st.file_uploader подменяется."""
    buffer = io.BytesIO()
    pd.DataFrame(rows).to_excel(buffer, index=False, sheet_name='Last')
    buffer.name = buffer.file_id = name
    return buffer


class AppScenarioTest(unittest.TestCase):
    def start(self, source, united):
        year = datetime.now().year  # фильтр года по умолчанию
        files = {
            'Scopus Export File': upload('scopus.xlsx', [{**row, 'Year': year} for row in source]),
            'United Database File': upload('united.xlsx', [{**row, 'Year': year} for row in united]),
        }
        self.replace('file_uploader', lambda label, **_: files[label])
        app = AppTest.from_file('app.py', default_timeout=30).run()
        return self.click(app, 'Process Data'), files

    def replace(self, name, function):
        patcher = mock.patch(f'streamlit.{name}', side_effect=function)
        patcher.start()
        self.addCleanup(patcher.stop)

    def click(self, app, label):
        next(button for button in app.button if label in button.label).click().run()
        self.assertFalse(app.exception)
        return app

    def metrics(self, app):
        return {metric.label: metric.value for metric in app.metric}

    def test_result_disappears_when_settings_or_files_change(self):
        before = set(os.listdir('.'))
        app, files = self.start([article(0), article(1)], [united_row(0)])
        self.assertEqual(self.metrics(app)['New Articles Found'], '1')
        self.assertEqual(set(os.listdir('.')) - before - {'__pycache__'}, set())

        app.slider[0].set_value(95).run()
        self.assertEqual(self.metrics(app), {})
        self.assertIn('changed', app.warning[0].value)

        self.click(app, 'Process Data')
        self.assertEqual(self.metrics(app)['New Articles Found'], '1')
        files['United Database File'].file_id = 'another upload'
        app.run()
        self.assertEqual(self.metrics(app), {})

    def test_every_setting_hides_the_old_result(self):
        app, _ = self.start([article(0)], [united_row(0)])
        for widget, value in [
            (lambda: app.text_input[0], 'First'),
            (lambda: app.text_area[0], 'Other'),
            (lambda: app.text_area[1], 'Other'),
            (lambda: app.text_area[2], 'Other'),
            (lambda: app.multiselect[0], [2020]),
        ]:
            old = widget().value
            widget().set_value(value).run()
            self.assertEqual(self.metrics(app), {})
            widget().set_value(old).run()
            self.assertNotEqual(self.metrics(app), {})

    def test_decisions_reach_the_files(self):
        downloads, keys, decision = {}, [], [SAME]
        self.replace('download_button', lambda label, data, file_name, **_: downloads.update({label[2:]: (file_name, data)}))

        def edit(pairs, key, **_):
            keys.append(key)
            return pairs.assign(Decision=decision[0])
        self.replace('data_editor', edit)

        app, _ = self.start([article(0)], [united_row(0, **{'Source title': 'Elsewhere'})])
        self.assertEqual(self.metrics(app)['New Articles Found'], '0')
        self.assertNotIn('Download Excel with Results', downloads)
        self.click(app, 'Prepare United Copy')
        name, data = downloads.pop('Download United Copy')
        self.assertEqual(name, 'united_with_DOI_EID.xlsx')
        self.assertIn('10.1000/Test.0', [cell.value for cell in openpyxl.load_workbook(io.BytesIO(data))['Last'][2]])

        decision[0] = DIFFERENT
        app.run()
        self.assertEqual(self.metrics(app)['New Articles Found'], '1')
        self.assertNotIn('Download United Copy', downloads)  # копия собрана с другим решением
        name, data = downloads['Download Excel with Results']
        self.assertRegex(name, rf'^new_articles_{datetime.now().year}_[\d-]+_[\d-]+\.xlsx$')
        self.assertEqual(openpyxl.load_workbook(io.BytesIO(data)).active['S2'].value, '10.1000/Test.0')

        self.click(app, 'Process Data')
        self.assertEqual(len(set(keys)), 2)  # решения не переходят в новый запуск

    def test_no_new_articles_is_not_an_error(self):
        app, _ = self.start([article(0)], [united_row(0)])
        self.assertEqual(self.metrics(app)['New Articles Found'], '0')
        self.assertFalse(app.error)
        self.assertTrue(any('No new articles' in info.value for info in app.info))

    def test_unresolved_pair_is_announced(self):
        app, _ = self.start([article(0)], [united_row(0, **{'Source title': 'Elsewhere'})])
        self.assertEqual(self.metrics(app)['Need a Decision'], '1')
        self.assertTrue(any('need a decision' in warning.value for warning in app.warning))

    def test_united_copy_is_prepared(self):
        app, _ = self.start([article(0)], [united_row(0)])
        self.click(app, 'Prepare United Copy')
        self.assertTrue(any('DOI 1, EID 1' in success.value for success in app.success))

    def test_year_must_be_selected(self):
        app, _ = self.start([article(0)], [united_row(0)])
        app.multiselect[0].set_value([]).run()
        self.click(app, 'Process Data')
        self.assertIn('year', app.error[0].value)
        self.assertEqual(self.metrics(app), {})


if __name__ == '__main__':
    unittest.main()
