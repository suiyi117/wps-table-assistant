"""仅使用临时目录，不访问真实 WPS 配置。"""
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch
from xml.etree import ElementTree as ET

import wps_mac as mac


class RegistrationTests(unittest.TestCase):
    def setUp(self):
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.base = Path(tmp.name)
        self.xml = self.base / "jsplugins.xml"
        self.original = b'<jsplugins>\r\n  <jsplugin name="existing" type="wps"/>\r\n</jsplugins>\r\n'
        self.xml.write_bytes(self.original)
        self.dest = self.base / mac.FOLDER

    def test_round_trip(self):
        mac.run("install", self.base)
        root = ET.parse(self.xml).getroot()
        self.assertEqual([n.get("type") for n in root], ["wps", "et"])
        self.assertEqual(root[1].get("name"), mac.NAME)
        for name in mac.FILES:
            self.assertEqual((self.dest / name).read_bytes(), (mac.SOURCE / name).read_bytes())
        mac.run("restore", self.base)
        self.assertEqual(self.xml.read_bytes(), self.original)
        self.assertFalse(self.dest.exists())

    def test_duplicate(self):
        mac.run("install", self.base)
        with self.assertRaises(ValueError):
            mac.run("install", self.base)
        mac.run("restore", self.base)
        self.assertEqual(self.xml.read_bytes(), self.original)

    def test_external_edit(self):
        mac.run("install", self.base)
        changed = self.xml.read_bytes() + b"<!--other-->"
        self.xml.write_bytes(changed)
        with self.assertRaises(ValueError):
            mac.run("restore", self.base)
        self.assertEqual(self.xml.read_bytes(), changed)
        self.assertTrue(self.dest.exists())

    def test_failed_registration(self):
        with patch.object(mac, "replace", side_effect=OSError), self.assertRaises(OSError):
            mac.run("install", self.base)
        self.assertEqual(list(self.base.iterdir()), [self.xml])
        self.assertEqual(self.xml.read_bytes(), self.original)

    def test_existing_folder(self):
        self.dest.mkdir()
        with self.assertRaises(ValueError):
            mac.run("install", self.base)
        self.assertTrue(self.dest.exists())
        self.assertEqual(self.xml.read_bytes(), self.original)


if __name__ == "__main__":
    unittest.main()
