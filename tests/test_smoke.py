import unittest

from app import app


class ApplicationSmokeTests(unittest.TestCase):
    def setUp(self):
        app.config["TESTING"] = True

    def test_login_page(self):
        client = app.test_client()
        response = client.get("/login")
        self.assertEqual(response.status_code, 200)

    def test_protected_dashboard_redirects_to_login(self):
        client = app.test_client()
        response = client.get("/", follow_redirects=False)
        self.assertEqual(response.status_code, 302)
        self.assertIn("/login", response.location)


if __name__ == "__main__":
    unittest.main()
