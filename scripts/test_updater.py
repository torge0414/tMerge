import io
import json
import sys
import unittest
from pathlib import Path
from unittest.mock import patch

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "desktop"))
from updater import AppUpdater


def release(tag, assets=True):
    asset = {"name": "tMerge.exe", "browser_download_url": "https://example.org/tMerge.exe"}
    return io.BytesIO(json.dumps({"tag_name": tag, "assets": [asset] if assets else []}).encode())


class UpdateCheckTests(unittest.TestCase):
    @patch("updater.urllib.request.urlopen")
    def test_transient_failures_are_retryable(self, request):
        request.side_effect = [TimeoutError(), release("v0.2.3", False), release("v0.2.3")]
        updater = AppUpdater("0.2.2")
        self.assertIsNone(updater.check_for_update())
        self.assertIsNone(updater.check_for_update())
        self.assertEqual(updater.check_for_update()["latestVersion"], "v0.2.3")
        self.assertTrue(updater.check_for_update()["hasUpdate"])
        self.assertEqual(request.call_count, 3)

    @patch("updater.urllib.request.urlopen")
    def test_current_version_is_cached_temporarily(self, request):
        request.side_effect = [release("v0.2.2"), release("v0.2.3")]
        updater = AppUpdater("0.2.2")
        with patch("updater.time.monotonic", return_value=100):
            self.assertFalse(updater.check_for_update()["hasUpdate"])
            self.assertFalse(updater.check_for_update()["hasUpdate"])
            self.assertEqual(request.call_count, 1)
        with patch("updater.time.monotonic", return_value=161):
            self.assertTrue(updater.check_for_update()["hasUpdate"])


if __name__ == "__main__":
    unittest.main()
