import os
import tempfile
import unittest
from datetime import timedelta
from unittest.mock import patch

import app as app_module


class PasswordResetTests(unittest.TestCase):
    def setUp(self):
        self.temp_dir = tempfile.TemporaryDirectory()
        self.original_database = app_module.DATABASE
        app_module.DATABASE = os.path.join(self.temp_dir.name, "test_storydata.db")
        app_module.app.config.update(TESTING=True, SERVER_NAME="localhost")
        app_module.ensure_projects_schema()

        conn = app_module.get_db_connection()
        cursor = conn.execute("""
            INSERT INTO users (name, email, password_hash, created_at)
            VALUES (?, ?, ?, ?)
        """, (
            "Test User",
            "test@example.com",
            app_module.hash_password("OldPass123!"),
            app_module.now_display()
        ))
        self.user_id = cursor.lastrowid
        conn.commit()
        conn.close()
        self.client = app_module.app.test_client()

    def tearDown(self):
        app_module.DATABASE = self.original_database
        self.temp_dir.cleanup()

    def login(self, password):
        return self.client.post("/login", data={
            "email": "test@example.com",
            "password": password
        })

    def test_valid_token_reset_allows_login_with_new_password(self):
        token = app_module.create_password_reset_token(self.user_id)

        response = self.client.post(f"/reset-password/{token}", data={
            "password": "NewPass123!",
            "confirm_password": "NewPass123!"
        })

        self.assertEqual(response.status_code, 200)
        self.assertIn(b"Your password has been updated", response.data)

        login_response = self.login("NewPass123!")
        self.assertEqual(login_response.status_code, 302)
        self.assertEqual(login_response.headers["Location"], "/")

    def test_invalid_token_is_rejected(self):
        response = self.client.post("/reset-password/not-a-real-token", data={
            "password": "NewPass123!",
            "confirm_password": "NewPass123!"
        })

        self.assertEqual(response.status_code, 200)
        self.assertIn(b"invalid or has expired", response.data)
        self.assertIn(b"We couldn&#39;t sign you in", self.login("NewPass123!").data)

    def test_expired_token_is_rejected(self):
        token = "expired-token"
        expired_at = app_module.utc_now() - timedelta(minutes=1)
        conn = app_module.get_db_connection()
        conn.execute("""
            INSERT INTO password_reset_tokens (user_id, token_hash, expires_at, created_at)
            VALUES (?, ?, ?, ?)
        """, (
            self.user_id,
            app_module.reset_token_hash(token),
            expired_at.isoformat(timespec="seconds"),
            (expired_at - timedelta(minutes=30)).isoformat(timespec="seconds")
        ))
        conn.commit()
        conn.close()

        response = self.client.post(f"/reset-password/{token}", data={
            "password": "NewPass123!",
            "confirm_password": "NewPass123!"
        })

        self.assertEqual(response.status_code, 200)
        self.assertIn(b"invalid or has expired", response.data)
        self.assertIn(b"We couldn&#39;t sign you in", self.login("NewPass123!").data)

    def test_forgot_password_does_not_reset_with_email_only(self):
        sent_links = []

        def capture_email(email, reset_url):
            sent_links.append((email, reset_url))

        with patch.object(app_module, "send_password_reset_email", side_effect=capture_email):
            response = self.client.post("/forgot-password", data={
                "email": "test@example.com",
                "password": "NewPass123!",
                "confirm_password": "NewPass123!"
            })

        self.assertEqual(response.status_code, 200)
        self.assertIn(b"password reset link has been sent", response.data)
        self.assertEqual(len(sent_links), 1)
        self.assertIn(b"We couldn&#39;t sign you in", self.login("NewPass123!").data)


if __name__ == "__main__":
    unittest.main()
