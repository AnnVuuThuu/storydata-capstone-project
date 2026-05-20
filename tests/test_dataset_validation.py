import io
import os
import tempfile
import unittest

import pandas as pd

import app as app_module


class DatasetValidationTests(unittest.TestCase):
    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.original_database = app_module.DATABASE
        app_module.DATABASE = os.path.join(self.temp_dir.name, "test_storydata.db")
        app_module.app.config.update(TESTING=True)
        app_module.ensure_projects_schema()
        self.client = app_module.app.test_client()

    def tearDown(self):
        app_module.DATABASE = self.original_database
        self.temp_dir.cleanup()

    def post_manual(self, text):
        return self.client.post("/visualize", data={"manual_data": text})

    def post_csv(self, content, filename="data.csv"):
        return self.client.post(
            "/visualize",
            data={"file": (io.BytesIO(content.encode("utf-8")), filename)},
            content_type="multipart/form-data"
        )

    def test_empty_file_upload_has_actionable_feedback(self):
        response = self.post_csv("")

        self.assertEqual(response.status_code, 200)
        self.assertIn(b"upload is empty", response.data)

    def test_empty_manual_upload_has_actionable_feedback(self):
        response = self.post_manual("Label,Value")

        self.assertEqual(response.status_code, 200)
        self.assertIn(b"header row and at least one data row", response.data)

    def test_nonnumeric_selected_value_column_names_the_column(self):
        df = pd.DataFrame({
            "Label": ["A", "B"],
            "Status": ["Good", "Bad"]
        })

        cleaned_df, meta = app_module.analyze_and_clean_dataframe(df, selected_columns=["Label", "Status"])

        self.assertIsNone(cleaned_df)
        self.assertIn("Status", meta["error"])
        self.assertIn("does not contain numbers", meta["error"])

    def test_missing_headers_are_rejected(self):
        response = self.post_csv("100,200\n300,400")

        self.assertEqual(response.status_code, 200)
        self.assertIn(b"missing headers", response.data)

    def test_malformed_manual_entry_identifies_bad_rows(self):
        response = self.post_manual("Label,Value\nSales,120\nCosts,80,extra")

        self.assertEqual(response.status_code, 200)
        self.assertIn(b"do not all have 2 values", response.data)
        self.assertIn(b"row 3", response.data)

    def test_oversized_dataset_is_rejected(self):
        df = pd.DataFrame({
            "Label": [f"Item {index}" for index in range(app_module.MAX_DATASET_ROWS + 1)],
            "Value": list(range(app_module.MAX_DATASET_ROWS + 1))
        })

        with self.assertRaises(app_module.DatasetValidationError) as context:
            app_module.validate_dataset_frame(df, "large dataset")

        self.assertIn("larger than", str(context.exception))

    def test_mixed_format_columns_show_preview_warning(self):
        df = pd.DataFrame({
            "Label": ["A", "B", "C"],
            "Value": ["10", "unknown", "30"]
        })

        cleaned_df, meta = app_module.analyze_and_clean_dataframe(df)

        self.assertIsNotNone(cleaned_df)
        self.assertTrue(meta["validation_warnings"])
        self.assertIn("mixes numbers with text", meta["validation_warnings"][0])


if __name__ == "__main__":
    unittest.main()
