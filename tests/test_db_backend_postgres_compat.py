from __future__ import annotations

import os
import unittest


class PostgresCompatTests(unittest.TestCase):
    def setUp(self):
        self._original_database_url = os.environ.get("DATABASE_URL")

    def tearDown(self):
        if self._original_database_url is None:
            os.environ.pop("DATABASE_URL", None)
        else:
            os.environ["DATABASE_URL"] = self._original_database_url

    def test_backend_detects_postgres_via_database_url(self):
        os.environ["DATABASE_URL"] = (
            "postgresql://demo_user:secret123@example.com:26257/defaultdb?sslmode=verify-full"
        )

        from outlook_web.db_backend import get_database_backend_name

        self.assertEqual(get_database_backend_name(), "postgres")

    def test_display_target_masks_password(self):
        os.environ["DATABASE_URL"] = (
            "postgresql://demo_user:secret123@example.com:26257/defaultdb?sslmode=verify-full"
        )

        from outlook_web.db_backend import get_database_display_target

        masked = get_database_display_target()
        self.assertIn("demo_user:***@", masked)
        self.assertNotIn("secret123", masked)
        self.assertIn("sslmode=verify-full", masked)

    def test_translate_insert_or_replace_settings(self):
        from outlook_web.db_backend import _translate_sql

        plan = _translate_sql(
            """
            INSERT OR REPLACE INTO settings (key, value, updated_at)
            VALUES (?, ?, CURRENT_TIMESTAMP)
            """,
            ("login_password", "hashed-value"),
        )

        self.assertIn("ON CONFLICT (key) DO UPDATE SET", plan.sql)
        self.assertEqual(plan.params, ("login_password", "hashed-value"))

    def test_translate_sqlite_master_index_lookup(self):
        from outlook_web.db_backend import _translate_sql

        plan = _translate_sql(
            "SELECT name FROM sqlite_master WHERE type='index' AND name='idx_temp_emails_task_token_unique'",
            None,
        )

        self.assertIn("FROM pg_indexes", plan.sql)
        self.assertEqual(plan.params, ("idx_temp_emails_task_token_unique",))


if __name__ == "__main__":
    unittest.main()
