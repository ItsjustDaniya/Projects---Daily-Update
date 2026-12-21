import sys
import unittest
from pathlib import Path

import pandas as pd

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / 'scripts'))
from common.batch_scope import batch_start_year, filter_eligible_batches


class BatchScopeTests(unittest.TestCase):
    def test_production_label_formats(self):
        expected = {
            'DS Certification - August 2023': 2023,
            'EDA Sep, Oct & Nov\'23': 2023,
            'DS EDA2-Oct-Nov-24': 2024,
            'DS EDA2- Dec 24-Jan 25': 2024,
            'DS Spreadsheets - January 2025': 2025,
            'DS Power BI - November 25': 2025,
            'DS EDA2- Feb -Mar 25': 2025,
            'DS Spreadsheets - July A 2026': 2026,
            'DS SQL - July B 2027': 2027,
            'DS 02 Spreadsheets': None,
            'DS EDA2- Mar-Apr-May': None,
            None: None,
        }
        for batch, year in expected.items():
            with self.subTest(batch=batch):
                self.assertEqual(batch_start_year(batch), year)

    def test_eligibility_does_not_use_submission_date(self):
        df = pd.DataFrame({'Batch': ['DS SQL - 2023', 'DS SQL - 2024',
                                   'DS SQL - 2025', 'DS SQL - 2026',
                                   'DS SQL - 2027', 'DS EDA2- Dec 24-Jan 25', None],
                           'Submission Time': ['2026-12-20'] * 7,
                           'user_id': list(range(7))})
        kept = filter_eligible_batches(df)
        self.assertEqual(kept.user_id.tolist(), [2, 3, 4])
        self.assertEqual(kept.columns.tolist(), df.columns.tolist())
        self.assertEqual(len(df), 7)
        self.assertTrue(filter_eligible_batches(df.iloc[:2]).empty)

    def test_missing_year_column_fails_closed(self):
        with self.assertRaises(KeyError):
            filter_eligible_batches(pd.DataFrame({'Submission Time': ['2026-12-20']}))


if __name__ == '__main__':
    unittest.main()
