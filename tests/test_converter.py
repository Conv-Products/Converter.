"""Автотесты. Запуск из папки проекта:  python -m unittest discover -s tests -v"""
import os
import subprocess
import sys
import tempfile
import time
import unittest
from pathlib import Path

os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")
sys.path.insert(0, str(Path(__file__).resolve().parent.parent))

import imageio_ffmpeg
from PIL import Image
from PySide6.QtCore import QSettings
from PySide6.QtWidgets import QApplication

# настройки тестов хранятся во временной папке, а не в настройках приложения
QSettings.setDefaultFormat(QSettings.IniFormat)
QSettings.setPath(QSettings.IniFormat, QSettings.UserScope, tempfile.mkdtemp())
app = QApplication.instance() or QApplication([])

import converter as C  # noqa: E402

FFMPEG = imageio_ffmpeg.get_ffmpeg_exe()


def convert(src, fmt):
    worker = C.Worker([Path(src)], fmt)
    report = {}
    worker.done.connect(lambda count, errors: report.update(count=count, errors=errors))
    worker.run()
    return worker.outputs, report


def ffmpeg(*args):
    subprocess.run([FFMPEG, "-y", "-loglevel", "error", *args], check=True)


class Conversion(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.dir = Path(tempfile.mkdtemp())
        Image.new("RGBA", (40, 30), (200, 20, 20, 128)).save(cls.dir / "pic.png")
        (cls.dir / "shape.svg").write_text(
            '<svg xmlns="http://www.w3.org/2000/svg" width="64" height="64">'
            '<circle cx="32" cy="32" r="20" fill="red"/></svg>', encoding="utf-8")
        (cls.dir / "note.md").write_text("# Title\n\nHello **world** привет", encoding="utf-8")
        ffmpeg("-f", "lavfi", "-i", "sine=duration=1", str(cls.dir / "tone.wav"))
        ffmpeg("-f", "lavfi", "-i", "testsrc=duration=1:size=128x96:rate=10",
               "-f", "lavfi", "-i", "sine=duration=1", "-pix_fmt", "yuv420p",
               "-shortest", str(cls.dir / "clip.mp4"))

    def check(self, name, fmt):
        outputs, report = convert(self.dir / name, fmt)
        self.assertEqual(report["errors"], [], f"{name} -> {fmt}")
        self.assertTrue(outputs and outputs[0].stat().st_size > 0, f"{name} -> {fmt}")
        return outputs[0]

    def test_images(self):
        for fmt in ("JPEG", "WEBP", "BMP", "TIFF"):
            self.check("pic.png", fmt)

    def test_text(self):
        for fmt in ("TXT", "HTML", "DOCX", "PDF", "RTF"):
            self.check("note.md", fmt)

    def test_audio(self):
        for fmt in ("MP3", "FLAC", "OGG", "M4A"):
            self.check("tone.wav", fmt)

    def test_video_and_audio_extraction(self):
        for fmt in ("MKV", "MOV", "MP3"):
            self.check("clip.mp4", fmt)

    def test_svg_gif_heic_avif(self):
        self.check("shape.svg", "PNG")
        self.check("clip.mp4", "GIF")
        for fmt in ("HEIC", "AVIF"):
            self.check(self.check("pic.png", fmt).name, "JPEG")

    def test_existing_files_are_not_overwritten(self):
        self.assertNotEqual(self.check("pic.png", "JPEG"), self.check("pic.png", "JPEG"))

    def test_broken_file_gives_friendly_error(self):
        bad = self.dir / "bad.png"
        bad.write_bytes(b"this is not an image")
        outputs, report = convert(bad, "JPEG")
        self.assertEqual(outputs, [])
        self.assertTrue(report["errors"][0].endswith("|broken"))


class Interface(unittest.TestCase):
    def test_menus_theme_and_effects(self):
        win = C.Window()
        win.show()
        app.processEvents()
        win.open("settings")
        for page in ("look", "files"):
            win.overlay.go(page)
            app.processEvents()
        for what in ("theme", "lang", "events"):
            win.toggle(what)
            app.processEvents()
        win.open("settings")
        win.overlay.go("look")
        win.overlay.pick_language()
        app.processEvents()
        win.overlay.dropdown.close()
        win.open("info")
        for page in ("help", "about", "credits"):
            win.overlay.go(page)
            app.processEvents()
        win.overlay.contact()
        app.processEvents()
        win.overlay.dropdown.close()
        win.overlay.go("credits")
        win.overlay.contact()
        app.processEvents()
        win.overlay.dropdown.close()
        for is_source in (True, False):
            win.menu(is_source)
            app.processEvents()
            win.dropdown.close()
        self.assertFalse(win.grab().isNull())
        win.close()

    def test_adding_a_file_converts_and_saves_history(self):
        folder = Path(tempfile.mkdtemp())
        Image.new("RGB", (20, 20), "red").save(folder / "x.png")
        win = C.Window()
        win.target = "JPEG"
        win.add([str(folder / "x.png")])
        deadline = time.time() + 20
        while win.worker and time.time() < deadline:
            app.processEvents()
            time.sleep(0.02)
        app.processEvents()
        self.assertTrue((folder / "x.jpg").exists())
        self.assertEqual(win.history[0]["s"], ".png")
        win.close()

    def test_date_labels(self):
        t = C.TEXT["en"]
        today = C.QDate.currentDate()
        self.assertEqual(C.day_label(today.toString(C.Qt.ISODate), t), "today")
        self.assertEqual(C.day_label(today.addDays(-1).toString(C.Qt.ISODate), t), "yesterday")
        self.assertNotIn(C.day_label(today.addDays(-5).toString(C.Qt.ISODate), t), ("today", "yesterday"))


class Locales(unittest.TestCase):
    def test_every_language_has_every_key(self):
        base = set(C.TEXT["en"].keys())
        for code, strings in C.TEXT.items():
            self.assertEqual(base - set(strings.keys()), set(), f"missing keys in {code}.json")


class Release(unittest.TestCase):
    def test_license_is_bundled_and_version_is_semver(self):
        text = C.resource("LICENSE.txt").read_text(encoding="utf-8")
        self.assertIn("GNU GENERAL PUBLIC LICENSE", text)
        self.assertRegex(C.APP_VERSION, r"^\d+\.\d+\.\d+$")


if __name__ == "__main__":
    unittest.main()
