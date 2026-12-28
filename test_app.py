"""
Тесты сценария приложения. Запуск: python -m unittest
"""
import io
import os
import unittest
from datetime import datetime
from unittest import mock

import pandas as pd
from streamlit.testing.v1 import AppTest

from test_utils import article, united_row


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
        patcher = mock.patch('streamlit.file_uploader', side_effect=lambda label, **_: files[label])
        patcher.start()
        self.addCleanup(patcher.stop)
        app = AppTest.from_file('app.py', default_timeout=30).run()
        return self.click(app, 'Process Data'), files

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
