"""Offline contract checks for the Android legal report client. Run python -m unittest test_mobile_contract."""
import os
import unittest
from unittest.mock import patch

import app


class MobileReportTests(unittest.TestCase):
    def setUp(self):
        self.client = app.app.test_client()
        self.auth = {"Authorization": "Bearer ls-offline-test"}
        self.url = "/api/mobile/respond"
        env = patch.dict(os.environ, LEGAL_APP_TOKEN="ls-offline-test", OPENAI_API_KEY="offline")
        env.start()
        self.addCleanup(env.stop)
        mock = patch.object(app.requests, "post")
        self.http = mock.start()
        self.addCleanup(mock.stop)
        slots = patch.object(app, "_mobile_times", [])
        slots.start()
        self.addCleanup(slots.stop)
        self.http.return_value.status_code = 200
        self.http.return_value.json.return_value = {"status": "completed", "output": []}

    def send(self, **data):
        return self.client.post(self.url, json=data, headers=self.auth)

    def test_requires_activation(self):
        self.assertEqual(self.client.post(self.url, json={"input": "test"}).status_code, 401)
        self.http.assert_not_called()

    def test_requires_input(self):
        self.assertEqual(self.send(foo=True).status_code, 400)
        self.http.assert_not_called()

    def test_text_only(self):
        fmt = {"format": {"type": "json_object"}}
        self.assertEqual(self.send(input="test", text=fmt, max_output_tokens=6500).status_code, 200)
        payload = self.http.call_args.kwargs["json"]
        self.assertEqual(payload["text"], fmt)
        self.assertEqual(payload["max_output_tokens"], 6500)
        self.assertIs(payload["store"], False)
        self.assertNotIn("tools", payload)

    def test_web_sources_are_preserved(self):
        refs = [{"type": "web_search_call", "action": {"sources": [{"url": "https://qavanin.ir/example"}]}}]
        self.http.return_value.json.return_value = {"status": "completed", "output": refs}
        response = self.send(input="test", tools=[{"type": "web_search"}])
        self.assertEqual(response.json["output"], refs)
        payload = self.http.call_args.kwargs["json"]
        self.assertIn("web_search_call.action.sources", payload["include"])
        self.assertIn("ara.jri.ac.ir", payload["tools"][0]["filters"]["allowed_domains"])

    def test_upstream_unavailable(self):
        self.http.side_effect = app.requests.Timeout()
        self.assertEqual(self.send(input="test").status_code, 502)
        self.http.side_effect = None
        self.assertEqual(self.send(input="test").status_code, 200)

    def test_budget_limit(self):
        self.send(input="test", max_output_tokens=15000)
        self.assertEqual(self.http.call_args.kwargs["json"]["max_output_tokens"], 14000)

    def test_handles_rate_limit(self):
        self.http.return_value.status_code = 429
        self.assertEqual(self.send(input="test").status_code, 429)


if __name__ == "__main__":
    unittest.main()
