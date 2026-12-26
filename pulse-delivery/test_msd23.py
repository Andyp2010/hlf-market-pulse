"""Test Housing Register discovery, retry limits and source attribution offline."""
from pathlib import Path
import sys
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import Mock, patch
from urllib.error import HTTPError
import zipfile

import msd23


def error(code):
    return HTTPError("https://www.msd.govt.nz/", code, "MSD error", {}, None)


class HousingRegister(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        tmp = TemporaryDirectory()
        cls.addClassCleanup(tmp.cleanup)
        lib = Path(tmp.name)
        with zipfile.ZipFile(Path(__file__).with_name("engine.zip")) as archive:
            archive.extractall(lib)
        msd23.install(lib)
        sys.path.insert(0, tmp.name)
        cls.addClassCleanup(sys.path.remove, tmp.name)
        import download82, msd62, renew84
        cls.msd = msd62
        cls.reader = download82
        cls.collector = renew84

    def setUp(self):
        timer = patch.object(msd23, "sleep")
        self.sleep = timer.start()
        self.addCleanup(timer.stop)

    def test_index_failure_still_discovers_newest_release(self):
        html = (b'<a href="/housing-register-september-2026.xlsx">Sep</a>'
                b'<a href="/housing-register-december-2026.xlsx">Dec</a>')
        grab = Mock(side_effect=[error(400), html, b"newest"])
        url, body = msd23.register(self.msd.BOOKS[0], grab)
        self.assertEqual(url, "https://msd.govt.nz/housing-register-december-2026.xlsx")
        self.assertEqual(body, b"newest")
        self.assertEqual(grab.call_count, 3)
        self.sleep.assert_called_once()

    def test_archive_fallback_keeps_path_and_records_actual_url(self):
        for key in self.msd.BOOKS[1:]:
            grab = Mock(side_effect=[error(400), b"archive"])
            actual, data = msd23.register(key, grab)
            original = self.collector.S[key]["urls"][0]
            self.assertEqual(actual, original.replace("https://www.", "https://"))
            self.assertEqual(data, b"archive")
            self.assertEqual([c.args[0] for c in grab.call_args_list], [original, actual])

    def test_failure_of_both_hosts_propagates(self):
        grab = Mock(side_effect=[error(400), error(503)])
        with self.assertRaises(HTTPError):
            msd23.register(self.msd.BOOKS[0], grab)
        self.assertEqual(grab.call_count, 2)

    def test_denials_missing_files_and_bad_origins_stop(self):
        for code in (401, 403, 404, 429):
            grab = Mock(side_effect=error(code))
            with self.assertRaises(HTTPError):
                msd23.fetch(self.msd.PAGE, grab)
            grab.assert_called_once()
        for url in ("http://msd.govt.nz/", "https://msd.govt.nz.example.org/"):
            with self.assertRaises(ValueError):
                msd23.fetch(url, self.fail)
        self.sleep.assert_not_called()

    def test_invalid_content_is_not_accepted(self):
        with self.assertRaisesRegex(ValueError, "No matching published link"):
            msd23.register(self.msd.BOOKS[0], lambda _: b"<html>No files</html>")
        with self.assertRaises(zipfile.BadZipFile):
            self.reader.inspect(b"<html>Unavailable</html>", ".xlsx")
        self.sleep.assert_not_called()


if __name__ == "__main__":
    unittest.main()
