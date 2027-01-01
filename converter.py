"""Конвертер: изображения, видео и тексты. Всё локально."""
import io, json, math, random, re, subprocess, sys, tempfile
from pathlib import Path

from PIL import Image, ImageOps
try:  # HEIC (фото с iPhone) и AVIF
    import pillow_heif
    pillow_heif.register_heif_opener()
    if hasattr(pillow_heif, "register_avif_opener"):
        pillow_heif.register_avif_opener()
except ImportError:
    pass
import imageio_ffmpeg
from PySide6.QtCore import *
from PySide6.QtGui import *
from PySide6.QtWidgets import *
from PySide6.QtSvg import QSvgRenderer

GROUPS = {"image": ["PNG", "JPEG", "WEBP", "BMP", "TIFF", "HEIC", "AVIF", "SVG"],
          "video": ["MP4", "MOV", "MKV", "WEBM", "AVI", "GIF"],
          "text": ["TXT", "MD", "HTML", "DOCX", "RTF", "PDF"],
          "audio": ["MP3", "WAV", "FLAC", "M4A", "OGG"]}
ALIASES = {"JPG": "JPEG", "TIF": "TIFF", "HTM": "HTML", "MARKDOWN": "MD", "AAC": "M4A", "HEIF": "HEIC"}

THEMES = {
    "dark": dict(bg="#191919", zone="#353535", pill="#292929", mid="#333333",
                 small="#2a2a2a", top="#3d3d3d", text="#ffffff", muted="#a0a0a0",
                 label="#bdbdbd", panel="#1f1f1f", side="#282828", row="#4d4d4d", ptext="#ffffff"),
    "light": dict(bg="#c7c7c7", zone="#979797", pill="#8e8e8e", mid="#8e8e8e",
                  small="#a4a4a4", top="#727272", text="#383838", muted="#505050",
                  label="#e6e6e6", panel="#535353", side="#373737", row="#969696", ptext="#ffffff"),
}


APP_VERSION = "1.0.0"

# Ссылки на поддержку: впишите свои имена пользователей
SUPPORT_LINKS = {"telegram": "https://t.me/DISNEYYYYYYY", "messenger": "https://m.me/ArsAinsworth"}


def resource(path):
    """Файл рядом с программой или внутри собранного приложения."""
    return Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent)) / path


class Strings(dict):
    """Тексты одного языка: чего не хватает, берётся из английского."""
    def __missing__(self, key):
        return ENGLISH.get(key, key)


def load_languages():
    """Каждый языковой файл locales/xx.json это отдельный язык."""
    found = {f.stem: json.loads(f.read_text(encoding="utf-8"))
             for f in sorted(resource("locales").glob("*.json"))}
    order = ["en", "ru", "zh", "es", "de", "fr", "ja", "hi"]
    return {code: found[code] for code in sorted(found, key=lambda c: (order.index(c) if c in order else 99, c))}


_LANGS = load_languages()
ENGLISH = _LANGS["en"]
TEXT = {code: Strings(data) for code, data in _LANGS.items()}


def kind_of(fmt):
    return next((k for k, v in GROUPS.items() if fmt in v), None)


def targets(kind):
    """Видео можно ещё и переводить в звук."""
    return GROUPS[kind] + (GROUPS["audio"] if kind == "video" else [])


def fmt_of(path):
    name = path.suffix[1:].upper()
    return ALIASES.get(name, name)


def free_name(source, fmt, folder=None):
    ext = ".jpg" if fmt == "JPEG" else "." + fmt.lower()
    base = Path(folder) / source.name if folder else source
    target, n = base.with_suffix(ext), 1
    while target.exists():
        target, n = base.with_name(f"{base.stem}_{n}{ext}"), n + 1
    return target


def load_svg(src):
    """SVG рисуется средствами Qt и отдаётся Pillow как обычная картинка."""
    renderer = QSvgRenderer(str(src))
    size = renderer.defaultSize()
    if size.isEmpty():
        size = QSize(512, 512)
    size = size * (2 if max(size.width(), size.height()) < 800 else 1)
    image = QImage(size, QImage.Format_ARGB32_Premultiplied)
    image.fill(Qt.transparent)
    painter = QPainter(image)
    renderer.render(painter)
    painter.end()
    buffer = QBuffer()
    buffer.open(QIODevice.WriteOnly)
    image.save(buffer, "PNG")
    return Image.open(io.BytesIO(bytes(buffer.data())))


def convert_image(src, dst, fmt):
    with (load_svg(src) if src.suffix.lower() == ".svg" else Image.open(src)) as original:
        img = ImageOps.exif_transpose(original)
        alpha = "A" in img.getbands() or "transparency" in img.info
        img = img.convert("RGBA" if alpha else "RGB")
        if alpha and fmt in ("JPEG", "BMP"):
            flat = Image.new("RGB", img.size, "white")
            flat.paste(img, mask=img.getchannel("A"))
            img = flat
        options = {"quality": 90} if fmt in ("JPEG", "WEBP", "HEIC", "AVIF") else {}
        img.save(dst, {"HEIC": "HEIF"}.get(fmt, fmt), **options)


def textutil(*args):
    if sys.platform != "darwin":
        raise RuntimeError("DOCX/RTF: only on macOS")
    return subprocess.run(["textutil", *map(str, args)], check=True, capture_output=True).stdout


def read_office(src, kind, doc):
    if sys.platform == "darwin":
        doc.setHtml(textutil("-convert", "html", "-stdout", src).decode("utf-8", "replace"))
    elif kind == "DOCX":
        import mammoth
        with open(src, "rb") as stream:
            doc.setHtml(mammoth.convert_to_html(stream).value)
    else:
        from striprtf.striprtf import rtf_to_text
        doc.setPlainText(rtf_to_text(src.read_text(encoding="cp1251", errors="replace")))


def write_docx(doc, dst):
    from docx import Document
    result = Document()
    block = doc.begin()
    while block.isValid():
        level = block.blockFormat().headingLevel()
        if level:
            paragraph = result.add_heading(level=level)
        else:
            paragraph = result.add_paragraph(style="List Bullet" if block.textList() else None)
        it = block.begin()
        while not it.atEnd():
            piece = it.fragment()
            style = piece.charFormat()
            run = paragraph.add_run(piece.text().replace("\ufffc", "").replace("\u2028", "\n"))
            run.bold = style.fontWeight() >= QFont.Bold or None
            run.italic = style.fontItalic() or None
            it += 1
        block = block.next()
    result.save(str(dst))


def write_rtf(text, dst):
    out = []
    for char in text:
        if char == "\n":
            out.append("\\par\n")
        elif char in "\\{}":
            out.append("\\" + char)
        elif ord(char) < 128:
            out.append(char)
        else:
            data = char.encode("utf-16-le")
            for i in range(0, len(data), 2):
                code = int.from_bytes(data[i:i + 2], "little", signed=True)
                out.append(f"\\u{code}?")
    dst.write_text("{\\rtf1\\ansi\\uc1 " + "".join(out) + "}", encoding="ascii")


def convert_text(src, dst, fmt):
    kind = fmt_of(src)
    doc = QTextDocument()
    if kind in ("DOCX", "RTF"):
        read_office(src, kind, doc)
    else:
        raw = src.read_bytes()
        try:
            content = raw.decode("utf-8-sig")
        except UnicodeDecodeError:
            content = raw.decode("cp1251", "replace")
        {"HTML": doc.setHtml, "MD": doc.setMarkdown}.get(kind, doc.setPlainText)(content)
    if fmt == "PDF":
        writer = QPdfWriter(str(dst))
        writer.setPageSize(QPageSize(QPageSize.A4))
        doc.print_(writer)
    elif fmt == "DOCX" and sys.platform != "darwin":
        write_docx(doc, dst)
    elif fmt == "RTF" and sys.platform != "darwin":
        write_rtf(doc.toPlainText(), dst)
    elif fmt in ("DOCX", "RTF"):
        with tempfile.TemporaryDirectory() as folder:
            temp = Path(folder) / "doc.html"
            temp.write_text(doc.toHtml(), encoding="utf-8")
            textutil("-convert", fmt.lower(), "-output", dst, temp)
    else:
        out = {"HTML": doc.toHtml, "MD": doc.toMarkdown}.get(fmt, doc.toPlainText)()
        dst.write_text(out, encoding="utf-8")


def error_code(error):
    """Короткий код вместо технического текста FFmpeg."""
    text = str(error).lower()
    if isinstance(error, PermissionError) or "permission denied" in text:
        return "perm"
    if "no space" in text:
        return "space"
    keys = ("invalid data", "cannot identify", "moov atom", "not supported", "truncated",
            "corrupt", "does not contain any stream", "unrecognized")
    return "broken" if any(k in text for k in keys) else "other"


class Worker(QThread):
    progress = Signal(float)
    item = Signal(int, float)
    done = Signal(int, list)

    def __init__(self, files, fmt, folder=None):
        super().__init__()
        self.files, self.fmt, self.folder = files, fmt, folder
        self.process, self.stop, self.outputs, self.sources = None, False, [], []

    def media(self, src, dst, index):
        f = self.fmt
        if kind_of(f) == "audio":
            codec = {"MP3": ["-c:a", "libmp3lame", "-q:a", "2"], "WAV": ["-c:a", "pcm_s16le"],
                     "FLAC": ["-c:a", "flac"], "M4A": ["-c:a", "aac", "-b:a", "192k"],
                     "OGG": ["-c:a", "libvorbis", "-q:a", "5"]}[f]
            args = ["-vn", *codec]
        elif f == "GIF":
            args = ["-an", "-vf", "fps=12,scale='min(480,iw)':-1:flags=lanczos,split[a][b];"
                    "[a]palettegen[p];[b][p]paletteuse", "-loop", "0"]
        else:
            if f == "WEBM":
                codec = ["-c:v", "libvpx-vp9", "-crf", "32", "-b:v", "0", "-c:a", "libopus"]
            elif f == "AVI":
                codec = ["-c:v", "mpeg4", "-q:v", "4", "-c:a", "libmp3lame"]
            else:
                codec = ["-c:v", "libx264", "-crf", "22", "-c:a", "aac"]
            args = ["-map", "0:v:0", "-map", "0:a?", "-vf", "scale=trunc(iw/2)*2:trunc(ih/2)*2",
                    "-pix_fmt", "yuv420p", *codec]
        command = [imageio_ffmpeg.get_ffmpeg_exe(), "-n", "-i", str(src), *args, str(dst)]
        self.process = subprocess.Popen(command, stdin=subprocess.DEVNULL, stderr=subprocess.PIPE,
                                        text=True, errors="replace",
                                        creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        total, last = 0, ""
        for line in self.process.stderr:
            last = line.strip() or last
            found = re.search(r"(Duration: |time=)(\d+):(\d+):([\d.]+)", line)
            if found:
                seconds = int(found[2]) * 3600 + int(found[3]) * 60 + float(found[4])
                if found[1] == "Duration: ":
                    total = seconds
                elif total:
                    self.progress.emit((index + min(seconds / total, 1)) / len(self.files))
                    self.item.emit(index, min(seconds / total, 1))
        if self.process.wait() != 0:
            raise RuntimeError(last)

    def run(self):
        count, errors = 0, []
        for i, src in enumerate(self.files):
            if self.stop:
                break
            dst = free_name(src, self.fmt, self.folder)
            self.item.emit(i, 0.0)
            try:
                kind = kind_of(self.fmt)
                if kind in ("video", "audio"):
                    self.media(src, dst, i)
                else:
                    (convert_image if kind == "image" else convert_text)(src, dst, self.fmt)
                count += 1
                self.outputs.append(dst)
                self.sources.append(src.suffix.lower())
                self.item.emit(i, 1.0)
            except Exception as error:
                dst.unlink(missing_ok=True)
                if not self.stop:
                    errors.append(f"{src.name}|{error_code(error)}")
                    self.item.emit(i, -1.0)
            self.progress.emit((i + 1) / len(self.files))
        self.done.emit(count, errors)














def system_theme():
    scheme = getattr(QGuiApplication.styleHints(), "colorScheme", None)
    if scheme:
        value = scheme()
        if value == Qt.ColorScheme.Dark:
            return "dark"
        if value == Qt.ColorScheme.Light:
            return "light"
    return "dark" if QGuiApplication.palette().window().color().lightness() < 128 else "light"


_LOGOS = {}
APPLE_PATH = ("M12.152 6.896c-.948 0-2.415-1.078-3.96-1.04-2.04.027-3.91 1.183-4.961 3.014-2.117 3.675-.546 9.103 1.519 12.09 1.013 1.454 2.208 3.09 3.792 3.039 1.52-.065 2.09-.987 3.935-.987 1.831 0 2.35.987 3.96.948 1.637-.026 2.676-1.48 3.676-2.948 1.156-1.688 1.636-3.325 1.662-3.415-.039-.013-3.182-1.221-3.22-4.857-.026-3.04 2.48-4.494 2.597-4.559-1.429-2.09-3.623-2.324-4.39-2.376-2-.156-3.675 1.09-4.61 1.09zM15.53 3.83c.843-1.012 1.4-2.427 1.245-3.83-1.207.052-2.662.805-3.532 1.818-.78.896-1.454 2.338-1.273 3.714 1.338.104 2.715-.688 3.559-1.701z")
WINDOWS_PATH = "M0 3.449L9.75 2.1v9.451H0zM10.949 1.949L24 0v11.4H10.949zM0 12.6h9.75v9.451L0 20.699zM10.949 12.6H24V24l-12.9-1.801z"


def draw_os_logo(p, x, y, color, size=20):
    d = {"darwin": APPLE_PATH, "win32": WINDOWS_PATH}.get(sys.platform)
    if not d:
        return
    key = (d, QColor(color).name())
    if key not in _LOGOS:
        width = 1.5 if d is APPLE_PATH else 1.2
        svg = ('<svg xmlns="http://www.w3.org/2000/svg" viewBox="-1 -1 26 26"><path d="%s" '
               'fill="none" stroke="%s" stroke-width="%s" stroke-linejoin="round"/></svg>'
               % (d, QColor(color).name(), width))
        _LOGOS[key] = QSvgRenderer(svg.encode())
    _LOGOS[key].render(p, QRectF(x - size / 2, y - size / 2, size, size))


def day_label(iso, t):
    """Сегодня, вчера или дата в формате системы."""
    day = QDate.fromString(iso, Qt.ISODate)
    delta = day.daysTo(QDate.currentDate())
    if delta <= 0:
        return t["today"]
    if delta == 1:
        return t["yesterday"]
    fmt = QLocale.system().dateFormat(QLocale.ShortFormat)
    return day.toString(fmt if "yyyy" in fmt else fmt.replace("yy", "yyyy"))


def font(size, weight=QFont.Medium):
    f = QApplication.font()
    f.setPixelSize(size)
    f.setWeight(weight)
    return f


def alpha(color, value):
    c = QColor(color)
    c.setAlpha(value)
    return c


def glass(p, rect, color, radius, opacity=235):
    """Тень, полупрозрачная заливка с бликом и тонкая светлая кромка."""
    rect = QRectF(rect)
    p.setPen(Qt.NoPen)
    for i in range(6, 0, -1):
        p.setBrush(QColor(0, 0, 0, 7))
        p.drawRoundedRect(rect.adjusted(-i, -i + 4, i, i + 4), radius + i, radius + i)
    base = alpha(color, opacity)
    fill = QLinearGradient(rect.topLeft(), rect.bottomLeft())
    fill.setColorAt(0, base.lighter(114))
    fill.setColorAt(0.35, base)
    fill.setColorAt(1, base.darker(106))
    p.setBrush(fill)
    edge = QLinearGradient(rect.topLeft(), rect.bottomRight())
    edge.setColorAt(0, QColor(255, 255, 255, 60))
    edge.setColorAt(0.5, QColor(255, 255, 255, 8))
    edge.setColorAt(1, QColor(255, 255, 255, 28))
    p.setPen(QPen(edge, 1))
    p.drawRoundedRect(rect, radius, radius)


def icon(p, name, x, y, color, angle=0, scale=1.0):
    p.save()
    p.translate(x, y)
    p.rotate(angle)
    p.scale(scale, scale)
    p.setBrush(Qt.NoBrush)
    p.setPen(QPen(QColor(color), 1.6, Qt.SolidLine, Qt.RoundCap, Qt.RoundJoin))
    P = QPointF
    def line(*pts):
        p.drawPolyline([P(a, b) for a, b in pts])
    def ring(r, cx=0, cy=0):
        p.drawEllipse(P(cx, cy), r, r)
    if name == "gear":
        ring(3)
        line(*[((8 if i % 4 < 2 else 6) * math.cos(i * math.pi / 16),
                (8 if i % 4 < 2 else 6) * math.sin(i * math.pi / 16)) for i in range(33)])
    elif name == "lifebuoy":
        ring(10), ring(4.5)
        for s, t in ((1, 1), (1, -1), (-1, 1), (-1, -1)):
            line((3.2 * s, 3.2 * t), (7 * s, 7 * t))
    elif name == "code":
        ring(10), line((-3, -3), (-6, 0), (-3, 3)), line((3, -3), (6, 0), (3, 3)), line((1, -4), (-1, 4))
    elif name == "user":
        ring(10), ring(3.3, 0, -2.5), p.drawArc(QRectF(-6, 2, 12, 10), 20 * 16, 140 * 16)
    elif name == "bucket":
        ring(10), line((-5, 0), (0, -5), (5, 0), (0, 5), (-5, 0), (5, 0)), ring(1, 6, 4)
    elif name == "moon":
        path = QPainterPath()
        path.moveTo(-2, -9)
        path.cubicTo(-13, -6, -11, 10, 2, 9)
        path.quadTo(7, 8, 9, 3)
        path.cubicTo(0, 7, -7, -1, -2, -9)
        p.drawPath(path)
    elif name == "sun":
        ring(4.5)
        for i in range(8):
            c, s = math.cos(i * math.pi / 4), math.sin(i * math.pi / 4)
            line((8 * c, 8 * s), (10 * c, 10 * s))
    elif name == "globe":
        ring(10), p.drawEllipse(P(0, 0), 4.5, 10), line((-10, 0), (10, 0))
    elif name == "monitor":
        p.drawRoundedRect(QRectF(-11, -10, 22, 16), 3.5, 3.5)
        line((-11, 2), (11, 2)), line((0, 6), (0, 10)), line((-4, 10), (4, 10))
    elif name == "copy":
        p.drawRoundedRect(QRectF(-11, -3, 14, 14), 4, 4)
        p.drawRoundedRect(QRectF(-3, -11, 14, 14), 4, 4)
    elif name == "bubbles":
        ring(5.5, 3, -4), ring(2.8, -6, 2), ring(2.2, 4, 8)
    elif name == "chevron":
        line((-2.5, -5), (2.5, 0), (-2.5, 5))
    elif name == "help":
        path = QPainterPath()
        path.moveTo(-4.5, -4.5)
        path.cubicTo(-4.5, -12, 5.5, -12, 5.5, -4.5)
        path.cubicTo(5.5, 0, 0.5, 0.5, 0.5, 4)
        p.drawPath(path)
        p.setPen(QPen(QColor(color), 2.8, Qt.SolidLine, Qt.RoundCap))
        p.drawPoint(P(0.5, 9))
    elif name == "table":
        p.drawRoundedRect(QRectF(-10, -10, 20, 20), 6, 6)
        line((-10, -3), (10, -3)), line((-3, -10), (-3, 10)), line((-10, 3), (3, 3))
        line((4, 9), (5, 4), (9, 0), (11, 2), (7, 7), (4, 9))
    elif name == "columns":
        p.drawRoundedRect(QRectF(-11, -11, 9, 22), 3, 3)
        p.drawRoundedRect(QRectF(2, -11, 9, 22), 3, 3)
    elif name == "sticker":
        p.drawRoundedRect(QRectF(-10, -10, 20, 20), 7, 7)
        line((3, -10), (3, -4), (10, -4)), ring(3.2, 0, 3)
    elif name == "folder":
        line((-10, -6), (-10, 8), (10, 8), (10, -4), (2, -4), (-1, -7), (-10, -7), (-10, -6))
    elif name in ("term", "pen"):
        p.drawRoundedRect(QRectF(-12, -12, 24, 24), 7, 7)
        if name == "term":
            line((-6, -4), (-2, 0), (-6, 4)), line((1, 4), (6, 4))
        else:
            line((-6, 6), (-4, -2), (2, -5), (6, -1), (2, 5), (-6, 6), (0, 0))
    p.restore()


class Hover(QAbstractButton):
    def __init__(self, win, parent):
        super().__init__(parent)
        self.win, self.hover = win, 0.0
        self.anim = QVariantAnimation(self, duration=260)
        self.anim.setEasingCurve(QEasingCurve.OutCubic)
        self.anim.valueChanged.connect(self.set_hover)
        self.setCursor(Qt.PointingHandCursor)

    def set_hover(self, value):
        self.hover = value
        self.update()

    def glow(self, end):
        self.anim.stop()
        self.anim.setStartValue(self.hover)
        self.anim.setEndValue(end)
        self.anim.start()

    def enterEvent(self, _):
        self.glow(1.0)

    def leaveEvent(self, _):
        if not getattr(self, "hold", False):
            self.glow(0.0)


class Pill(Hover):
    def __init__(self, win, parent, rect, key, size=16, radius=None, symbol=None):
        super().__init__(win, parent)
        self.key, self.size_, self.radius, self.symbol = key, size, radius, symbol
        self.value, self.chip, self.soft, self.left = None, None, False, False
        if symbol == "chevron":
            self.anim.setDuration(170)
        self.setGeometry(rect[0] - 7, rect[1] - 7, rect[2] + 14, rect[3] + 14)

    def paintEvent(self, _):
        c = self.win.c
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        grow = 2 * self.hover - (3 if self.isDown() else 0)
        r = QRectF(self.rect()).adjusted(7 - grow, 7 - grow, grow - 7, grow - 7)
        radius = self.radius or r.height() / 2
        glass(p, r, c[self.key], radius)
        p.setPen(Qt.NoPen)
        p.setBrush(QColor(255, 255, 255, int(24 * self.hover)))
        p.drawRoundedRect(r, radius, radius)
        r = QRectF(self.rect()).adjusted(7, 7, -7, -7)
        color = c["ptext" if self.key in ("row", "side") else "label"]
        p.setPen(QColor(color))
        p.setFont(font(self.size_))
        area = r.adjusted(16, 0, -16, 0)
        if self.value is not None:
            p.setPen(alpha(color, 170 if self.soft else 255))
            p.drawText(area, Qt.AlignLeft | Qt.AlignVCenter, self.text())
            p.setPen(QColor(color))
            right = area.right() - 38
            if self.chip:
                width = p.fontMetrics().horizontalAdvance(self.chip) + 34
                chip = QRectF(right - width, r.center().y() - 18, width, 36)
                glass(p, chip, c["side"], 18)
                p.setPen(QColor(color))
                p.drawText(chip, Qt.AlignCenter, self.chip)
                right -= width + 14
            p.drawText(QRectF(area.left(), r.top(), right - area.left(), r.height()),
                       Qt.AlignRight | Qt.AlignVCenter, self.value)
        elif (self.symbol or self.left) and self.text():
            p.drawText(area, Qt.AlignLeft | Qt.AlignVCenter, self.text())
        else:
            p.drawText(r, Qt.AlignCenter, self.text())
        if self.symbol:
            x = r.right() - 25 if self.text() else r.center().x()
            h = self.hover
            angle = {"gear": 60 * h, "help": 16 * math.sin(2 * math.pi * h), "chevron": 90 * h}.get(self.symbol, 0)
            icon(p, self.symbol, x, r.center().y(), color, angle,
                 1 + 0.14 * h if self.symbol == "help" else 1)


class Zone(Hover):
    def __init__(self, win):
        super().__init__(win, win)
        self.setGeometry(31, 131, 772, 199)
        self.setMouseTracking(True)
        self.mouse = QPointF(386, 99)

    def mouseMoveEvent(self, event):
        self.mouse = event.position()

    def draw_chips(self, p):
        w, c = self.win, self.win.c
        p.setFont(font(15))
        fm = p.fontMetrics()
        names = [fm.elidedText(f.name, Qt.ElideMiddle, 170) for f in w.files[:3]]
        if len(w.files) > 3:
            names.append(f"+{len(w.files) - 3}")
        widths = [fm.horizontalAdvance(n) + 30 for n in names]
        x = 386 - (sum(widths) + 10 * (len(names) - 1)) / 2
        for i, (name, width) in enumerate(zip(names, widths)):
            e = min(1.0, max(0.0, w.chips * (len(names) + 1) - i))
            e = 1 - (1 - e) ** 3
            p.setOpacity(e)
            r = QRectF(x, 62 + 16 * (1 - e), width, 40)
            glass(p, r, c["pill"], 20, 235)
            p.setPen(QColor(c["label"]))
            p.drawText(r, Qt.AlignCenter, name)
            x += width + 10
        p.setOpacity(1)

    def draw_rows(self, p):
        w, c = self.win, self.win.c
        n = len(w.files)
        start = max(0, min(w.current - 1, n - 4)) if n > 4 else 0
        p.setFont(font(15))
        for k, i in enumerate(range(start, min(n, start + 4))):
            y = 44 + k * 29
            val = w.items_shown[i]
            p.setPen(QColor(c["label"]))
            name = p.fontMetrics().elidedText(w.files[i].name, Qt.ElideMiddle, 250)
            p.drawText(QRectF(110, y, 250, 24), Qt.AlignLeft | Qt.AlignVCenter, name)
            p.setPen(Qt.NoPen)
            p.setBrush(alpha(c["label"], 50))
            p.drawRoundedRect(QRectF(380, y + 9, 230, 6), 3, 3)
            p.setBrush(QColor(c["label"]))
            p.drawRoundedRect(QRectF(380, y + 9, 230 * max(0.0, val), 6), 3, 3)
            p.setPen(QColor(c["muted"]))
            label = "!" if w.items[i] < 0 else f"{int(val * 100)}%"
            p.drawText(QRectF(622, y, 60, 24), Qt.AlignLeft | Qt.AlignVCenter, label)

    def paintEvent(self, _):
        w, c, h = self.win, self.win.c, self.hover
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        p.translate(386, 99)
        k = 1 - w.fx
        p.scale(1 + 0.028 * h * k, 1 + 0.06 * h * k)
        p.translate(-386, -99)
        rect = QRectF(20, 18, 732, 163)
        glass(p, rect, c["zone"], 35, 225)
        clip = QPainterPath()
        clip.addRoundedRect(rect, 35, 35)
        p.save()
        p.setClipPath(clip)
        light = QRadialGradient(self.mouse, 260)
        light.setColorAt(0, QColor(255, 255, 255, int(38 * h)))
        light.setColorAt(1, QColor(255, 255, 255, 0))
        p.fillRect(rect, light)
        p.restore()
        p.setPen(QColor(c["muted"]))
        if w.files and w.worker:
            self.draw_rows(p)
        elif w.files:
            self.draw_chips(p)
            p.setPen(QColor(c["muted"]))
            p.setFont(font(16))
            p.drawText(QRectF(20, 128, 732, 30), Qt.AlignCenter, w.message())
        else:
            text = w.message()
            p.setFont(font(31 if len(text) < 34 else 19))
            text = p.fontMetrics().elidedText(text, Qt.ElideMiddle, 670)
            p.drawText(QRectF(20, 48, 732, 50), Qt.AlignCenter, text)
            p.setPen(QPen(QColor(c["muted"]), 4, Qt.SolidLine, Qt.RoundCap, Qt.RoundJoin))
            p.setBrush(Qt.NoBrush)
            if isinstance(w.result, tuple) and not w.result[1]:
                t = w.check
                p.drawArc(QRectF(366, 106, 40, 40), 90 * 16, int(-360 * 16 * min(1, t * 1.4)))
                a, b = min(1, max(0, (t - 0.3) / 0.35)), min(1, max(0, (t - 0.6) / 0.4))
                A, B, C = QPointF(375, 126), QPointF(383, 134), QPointF(398, 118)
                p.drawLine(A, A + (B - A) * a)
                if b:
                    p.drawLine(B, B + (C - B) * b)
            else:
                y = 3 * math.sin(w.phase * 6) + 3 * h
                p.drawRoundedRect(QRectF(356, 101 - 3 * h, 60, 9), 3, 3)
                p.drawRoundedRect(QRectF(360, 110, 52, 33), 5, 5)
                p.drawLine(QPointF(386, 116 + y), QPointF(386, 131 + y))
                p.drawPolyline([QPointF(378, 125 + y), QPointF(386, 132 + y), QPointF(394, 125 + y)])


class Dropdown(QWidget):
    """Всплывающий список: скруглённая стеклянная панель, кнопки в несколько рядов."""
    def __init__(self, win, sections, columns, item_w, current, callback, align=False):
        super().__init__(win, Qt.Popup | Qt.FramelessWindowHint | Qt.NoDropShadowWindowHint)
        self.setAttribute(Qt.WA_TranslucentBackground)
        self.setAttribute(Qt.WA_DeleteOnClose)
        self.win, self.callback, self.labels = win, callback, []
        titled = any(label for label, _ in sections)
        pad, gap, height = 12, 6, 34
        left = 10 + pad + (96 if titled else 0)
        y = 10 + pad
        for label, items in sections:
            if label:
                self.labels.append((label, y))
            for i, (text, value) in enumerate(items):
                row, col = divmod(i, columns)
                pill = Pill(win, self, (left + col * (item_w + gap), y + row * (height + gap),
                                        item_w, height), "row" if value == current else "side", 15, 12)
                pill.left = align
                pill.setText(text)
                pill.clicked.connect(lambda _=False, v=value: self.pick(v))
            y += -(-len(items) // columns) * (height + gap) + 6
        self.resize(left + columns * item_w + (columns - 1) * gap + pad + 10, y - gap - 6 + pad + 10)

    def pick(self, value):
        callback = self.callback
        self.close()
        QTimer.singleShot(0, lambda: callback(value))

    def paintEvent(self, _):
        c = self.win.c
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        glass(p, QRectF(10, 10, self.width() - 20, self.height() - 20), c["panel"], 22, 250)
        p.setPen(alpha(c["ptext"], 150))
        p.setFont(font(12))
        for label, y in self.labels:
            p.drawText(QRectF(22, y, 92, 34), Qt.AlignLeft | Qt.AlignVCenter, label)

    def popup(self, pos):
        screen = QGuiApplication.screenAt(pos) or QGuiApplication.primaryScreen()
        area = screen.availableGeometry()
        self.move(max(area.left(), min(pos.x(), area.right() - self.width())),
                  max(area.top(), min(pos.y(), area.bottom() - self.height())))
        self.setWindowOpacity(0)
        self.show()
        fade = QPropertyAnimation(self, b"windowOpacity", self)
        fade.setDuration(160)
        fade.setEndValue(1.0)
        fade.start(QAbstractAnimation.DeleteWhenStopped)


def blurred(pixmap):
    image = pixmap.scaled(834, 536, Qt.IgnoreAspectRatio, Qt.SmoothTransformation)
    image.setDevicePixelRatio(1)
    scene = QGraphicsScene()
    effect = QGraphicsBlurEffect()
    effect.setBlurRadius(32)
    scene.addPixmap(image).setGraphicsEffect(effect)
    out = QPixmap(834, 536)
    out.fill(Qt.black)
    p = QPainter(out)
    scene.render(p, QRectF(out.rect()), QRectF(out.rect()))
    p.end()
    return out


class Overlay(QWidget):
    def __init__(self, win, kind):
        super().__init__(win)
        self.win, self.kind, self.page, self.t, self.asked = win, kind, None, 1.0, False
        self.setGeometry(win.rect())
        self.shoot()
        items = ([("look", "bucket"), ("files", "table")] if kind == "settings" else
                 [("help", "lifebuoy"), ("about", "code"), ("credits", "user")])
        self.tabs = {}
        for i, (name, symbol) in enumerate(items):
            tab = Pill(win, self, (63, 108 + i * 58, 173, 43), "row", 16, 13, symbol)
            tab.clicked.connect(lambda _=False, n=name: self.go(n))
            self.tabs[name] = tab
        self.theme = Pill(win, self, (284, 120, 466, 46), "row", 16, 13, "moon")
        self.lang = Pill(win, self, (284, 178, 466, 46), "row", 16, 13, "globe")
        self.folder = Pill(win, self, (284, 120, 466, 46), "row", 16, 13, "columns")
        self.write = Pill(win, self, (416, 212, 178, 31), "row", 16, 11)
        self.events = Pill(win, self, (284, 236, 466, 46), "row", 16, 13, "bubbles")
        self.events.clicked.connect(lambda: win.toggle("events"))
        self.hist_pills = []
        for i in range(3):
            pill = Pill(win, self, (494, 232 + i * 41, 112, 21), "side", 12, 10.5)
            pill.clicked.connect(lambda _=False, i=i: self.show_entry(i))
            self.hist_pills.append(pill)
        self.clear = Pill(win, self, (442, 358, 150, 31), "row", 15)
        self.clear.clicked.connect(self.wipe)
        self.upd = Pill(win, self, (463, 218, 308, 38), "side", 17, 11)
        self.upd.setEnabled(False)
        self.licence = Pill(win, self, (585, 317, 156, 28), "side", 15, 10)
        self.licence.clicked.connect(self.open_license)
        self.theme.clicked.connect(lambda: win.toggle("theme"))
        self.lang.clicked.connect(self.pick_language)
        self.folder.clicked.connect(win.pick_folder)
        self.write.clicked.connect(self.contact)
        self.anim = QVariantAnimation(self, startValue=0.0, endValue=1.0, duration=320)
        self.anim.setEasingCurve(QEasingCurve.OutCubic)
        self.anim.valueChanged.connect(self.step)
        self.effect = QGraphicsOpacityEffect(self)
        self.effect.setOpacity(0)
        self.setGraphicsEffect(self.effect)
        self.refresh()
        self.show()
        self.anim.finished.connect(self.finished_)
        self.anim.start()

    def step(self, value):
        self.effect.setOpacity(value)
        self.move(0, int(16 * (1 - value)))

    def finished_(self):
        if self.anim.direction() == QAbstractAnimation.Backward:
            self.deleteLater()

    def dismiss(self):
        self.win.overlay = None
        self.anim.setDirection(QAbstractAnimation.Backward)
        self.anim.start()

    def shoot(self):
        self.back = blurred(self.win.grab())

    def go(self, page):
        self.page, self.asked = page, False
        self.refresh()

    def pick_language(self):
        win = self.win
        items = [(strings["name"], code) for code, strings in TEXT.items()]
        sections = [(None, items)]
        self.dropdown = Dropdown(win, sections, 2, 190, win.lang, lambda code: win.toggle("lang", code),
                                 align=True)
        right = self.lang.mapToGlobal(QPoint(self.lang.width() - 7, 0)).x()
        top = self.lang.mapToGlobal(QPoint(0, self.lang.height() - 7)).y() - 6
        self.dropdown.popup(QPoint(right - self.dropdown.width() + 10, top))

    def show_entry(self, i):
        if i < len(self.win.history):
            self.win.reveal_path(self.win.history[i]["p"])

    def wipe(self):
        self.win.history = []
        self.win.store.setValue("history", "[]")
        self.refresh()

    def open_license(self):
        QDesktopServices.openUrl(QUrl.fromLocalFile(str(resource("LICENSE.txt"))))

    def contact(self):
        sections = [(None, [("Telegram", "telegram"), ("Facebook Messenger", "messenger")])]
        self.dropdown = Dropdown(self.win, sections, 1, 230, None, self.open_support, align=True)
        centre = self.write.mapToGlobal(QPoint(self.write.width() // 2, 0)).x()
        top = self.write.mapToGlobal(QPoint(0, self.write.height() - 7)).y() - 6
        self.dropdown.popup(QPoint(centre - self.dropdown.width() // 2, top))

    def open_support(self, kind):
        link = SUPPORT_LINKS.get(kind, "")
        if link:
            QDesktopServices.openUrl(QUrl(link))
        else:
            self.asked = True
            self.refresh()

    def refresh(self):
        t, win = TEXT[self.win.lang], self.win
        for name, tab in self.tabs.items():
            tab.setText(t["look" if name == "look" else name])
            tab.key = "side" if name == self.page else "row"
            tab.update()
        self.theme.setText(t["theme"])
        self.theme.value = t[win.mode]
        self.theme.symbol = {"dark": "moon", "light": "sun", "system": "monitor"}[win.mode]
        self.lang.setText(t["lang"])
        self.lang.value = t["code"]
        self.events.setText(t["events"])
        self.events.value = t["on" if win.events else "off"]
        for i, pill in enumerate(self.hist_pills):
            pill.setText(t["show_s" if sys.platform == "darwin" else "show_w"])
            pill.setVisible(self.page == "files" and i < len(win.history))
        self.clear.setText(t["delhist"])
        self.clear.setVisible(self.page == "files" and bool(win.history))
        self.upd.setText(t["na"])
        self.licence.setText(t["lic_open"])
        self.licence.setVisible(self.page == "about")
        self.upd.setVisible(self.page == "about")
        name = Path(win.out).name if win.out else ""
        self.folder.setText(t["where"])
        self.folder.soft = True
        self.folder.value = t["into"] if name else t["nextto"]
        self.folder.chip = (name[:14] + ("…" if len(name) > 14 else "")) if name else None
        self.folder.symbol = "sticker" if name else "columns"
        self.folder.update()
        self.write.setText(t["write"])
        self.theme.setVisible(self.page == "look")
        self.lang.setVisible(self.page == "look")
        self.events.setVisible(self.page == "look")
        self.folder.setVisible(self.page == "files")
        self.write.setVisible(self.page == "credits")
        self.update()

    def mousePressEvent(self, event):
        if not QRect(46, 48, 740, 440).contains(event.position().toPoint()):
            self.dismiss()

    def keyPressEvent(self, event):
        if event.key() == Qt.Key_Escape:
            self.dismiss()

    def paintEvent(self, _):
        c, t = self.win.c, TEXT[self.win.lang]
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        p.drawPixmap(0, 0, self.back)
        p.fillRect(self.rect(), QColor(0, 0, 0, 100))
        panel = QRectF(46, 48, 740, 440)
        glass(p, panel, c["panel"], 35, 225)
        path = QPainterPath()
        path.addRoundedRect(panel, 35, 35)
        p.setClipPath(path)
        p.fillRect(46, 48, 208, 440, alpha(c["side"], 210))
        p.setPen(QColor(c["ptext"]))
        title = t["settings" if self.kind == "settings" else "info"]
        size = 24
        while size > 16 and QFontMetrics(font(size)).horizontalAdvance(title) > 168:
            size -= 1
        p.setFont(font(size))
        p.drawText(70, 90, title)
        p.setPen(QColor(255, 255, 255, 70))
        p.drawLine(63, 97, 236, 97)

        def text(y, value, size, x=288, width=465, soft=False, h=120,
                 flags=Qt.AlignLeft | Qt.TextWordWrap):
            p.setPen(alpha(c["ptext"], (185 if soft is True else soft) if soft else 255))
            p.setFont(font(size))
            p.drawText(QRectF(x, y, width, h), flags, value)

        p.setOpacity(self.t)
        p.translate(30 * (1 - self.t), 0)
        center = Qt.AlignCenter | Qt.TextWordWrap
        if self.page is None:
            text(200, t["ask" if self.kind == "settings" else "interest"], 23,
                 270, 500, True, 130, center)
            return
        text(72, t["look" if self.page == "look" else self.page], 31, soft=True, h=44)
        if self.page == "help":
            first = QFontMetrics(font(15)).boundingRect(QRect(0, 0, 465, 2000), Qt.TextWordWrap, t["a1"])
            second = 168 + first.height() + 26
            text(136, t["q1"], 17)
            text(168, t["a1"], 15, soft=True)
            text(second, t["q2"], 17)
            text(second + 32, t["a2"], 15, soft=True)
        elif self.page == "about":
            for y, key, value in ((120, "desc", t["descv"]), (169, "ver", APP_VERSION), (218, "updates", None)):
                for x, w, v in ((286, 170, t[key]), (463, 308, value)):
                    if v is None:
                        continue
                    glass(p, QRectF(x, y, w, 38), c["row"], 11)
                    if isinstance(v, (tuple, list)):
                        bold, plain = font(17, QFont.Bold), font(17)
                        p.setFont(bold)
                        wb = p.fontMetrics().horizontalAdvance(v[0])
                        p.setFont(plain)
                        wp = p.fontMetrics().horizontalAdvance(v[1])
                        start = x + (w - wb - wp) / 2
                        p.setPen(QColor(c["ptext"]))
                        p.setFont(bold)
                        p.drawText(QPointF(start, y + 24), v[0])
                        p.setFont(plain)
                        p.drawText(QPointF(start + wb, y + 24), v[1])
                    else:
                        text(y, v, 17, x, w, h=38, flags=center)
                    if key == "ver" and x == 463:
                        draw_os_logo(p, 747, y + 19, c["label"])
            text(272, t["lic"], 23, h=34)
            glass(p, QRectF(284, 312, 466, 38), c["row"], 11)
            text(312, "GNU GPL v3", 17, 300, 200, h=38, flags=Qt.AlignLeft | Qt.AlignVCenter)
        elif self.page == "credits":
            text(122, t["support"], 23, h=34)
            text(160, t["contact"], 15, soft=True, h=46)
            text(274, t["devs"], 23, h=34)
            for y, name, role, symbol in zip((316, 375), t["names"],
                    ("Core & Backend", "UI & Frontend"), ("term", "pen")):
                for x, w, s in ((288, 213, name), (508, 213, role), (728, 47, "")):
                    glass(p, QRectF(x, y, w, 47), c["row"], 12)
                    text(y, s, 17, x, w, x != 288, 47, center)
                icon(p, symbol, 751, y + 23, c["ptext"])
        elif self.page == "files":
            glass(p, QRectF(284, 178, 466, 168), c["row"], 15)
            text(178, t["hist"], 16, 300, 380, True, 44, Qt.AlignLeft | Qt.AlignVCenter)
            icon(p, "copy", 727, 200, c["ptext"])
            if not self.win.history:
                text(224, t["nohist"], 15, 284, 466, True, 120, center)
            fm = QFontMetrics(font(16))
            for i, e in enumerate(self.win.history):
                y = 222 + i * 41
                p.setPen(QColor(255, 255, 255, 40))
                p.drawLine(292, y, 742, y)
                name = fm.elidedText(f"{Path(e['p']).name} ({e['s']})", Qt.ElideMiddle, 188)
                text(y, name, 16, 300, 190, h=41, flags=Qt.AlignLeft | Qt.AlignVCenter)
                glass(p, QRectF(614, y + 10, 116, 21), c["side"], 10.5)
                text(y + 10, day_label(e["d"], t), 13, 614, 116, h=21, flags=center)


class Snow(QWidget):
    """Снегопад, сугробы поверх заголовка и шапочка. Мыши не мешает."""
    def __init__(self, win):
        super().__init__(win)
        self.win = win
        self.setAttribute(Qt.WA_TransparentForMouseEvents)
        self.setGeometry(win.rect())

    def hat(self, p):
        fm = QFontMetrics(font(47))
        left = (834 - fm.horizontalAdvance("Converter.")) / 2
        top = 72 + (65 - fm.height()) / 2 + fm.ascent() - fm.capHeight()
        p.save()
        p.translate(left + 14, top + 2)
        p.rotate(-26)
        red = QColor(184, 0, 0)
        body = QPainterPath()
        body.moveTo(-17, -4)
        body.cubicTo(-17, -14, -10, -24, 2, -26)
        body.cubicTo(12, -27, 18, -16, 17, -4)
        body.closeSubpath()
        tail = QPainterPath()
        tail.moveTo(2, -23)
        tail.quadTo(-6, -33, -13, -19)
        p.setPen(Qt.NoPen)
        p.setBrush(red)
        p.drawPath(body)
        p.setBrush(Qt.NoBrush)
        p.setPen(QPen(red, 7, Qt.SolidLine, Qt.RoundCap))
        p.drawPath(tail)
        p.setPen(Qt.NoPen)
        p.setBrush(QColor(214, 214, 214))
        p.drawEllipse(QPointF(-14, -18), 5.2, 5.2)
        p.setBrush(QColor(222, 222, 222))
        p.drawRoundedRect(QRectF(-20, -4.5, 40, 9), 4.5, 4.5)
        p.restore()

    def cover(self, p, top):
        w = self.win
        k = min(1.0, w.snow * 5)
        upper, lower = [], []
        for x in range(56, 779, 4):
            d = x < 86 and 86 - x or x > 748 and x - 748 or 0
            edge = 35 - math.sqrt(max(0, 35 * 35 - d * d)) if d else 0
            upper.append(QPointF(x, top + edge - w.drift(x)))
            lower.append(QPointF(x, top + edge + (6 + math.sin(x * 0.05)) * k))
        path = QPainterPath(upper[0])
        for pt in upper[1:] + lower[::-1]:
            path.lineTo(pt)
        path.closeSubpath()
        p.setPen(Qt.NoPen)
        p.translate(0, 2)
        p.setBrush(QColor(0, 0, 0, 55))
        p.drawPath(path)
        p.translate(0, -2)
        fill = QLinearGradient(0, top - 40, 0, top + 6)
        fill.setColorAt(0, QColor(246, 246, 246))
        fill.setColorAt(1, QColor(222, 222, 222))
        p.setBrush(fill)
        p.drawPath(path)

    def paintEvent(self, _):
        w = self.win
        if w.fx < 0.01:
            return
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        p.setOpacity(w.fx)
        self.hat(p)
        if w.snow > 0.01:
            self.cover(p, 149)
        p.setPen(Qt.NoPen)
        for x, y, size, _s, phase, _d in w.flakes:
            p.setBrush(QColor(236, 236, 236, 80 + int(size * 45)))
            p.drawEllipse(QPointF(x, y), size, size * (1.35 if phase > 3.2 else 1.0))


class Window(QWidget):
    def __init__(self):
        super().__init__()
        self.store = QSettings("LocalTools", "Converter")
        self.mode = self.store.value("mode", self.store.value("theme", "system"))
        if self.mode not in ("system", "dark", "light"):
            self.mode = "system"
        self.theme = system_theme() if self.mode == "system" else self.mode
        self.lang = self.store.value("lang", QLocale.system().name()[:2])
        if self.lang not in TEXT:
            self.lang = "en"
        self.c = THEMES[self.theme]
        self.files, self.worker, self.result, self.overlay = [], None, None, None
        self.phase, self.shown = 0.0, 0.0
        self.source, self.target = "JPEG", "PNG"
        self.dragging, self.last, self.chips, self.check = False, [], 1.0, 0.0
        self.out = self.store.value("out", "") or None
        self.events = self.store.value("events", True, type=bool)
        try:
            self.history = json.loads(self.store.value("history", "[]"))[:3]
        except (ValueError, TypeError):
            self.history = []
        self.items, self.items_shown, self.current, self.cancelled = [], [], 0, False
        self.fx, self.snow, self.idle, self.last_pos = 0.0, 0.0, 0.0, QPoint()
        self.flakes = [self.new_flake(True) for _ in range(80)]
        self.setFixedSize(834, 536)
        self.setWindowTitle("Converter")
        self.setAcceptDrops(True)
        self.zone = Zone(self)
        self.zone.clicked.connect(lambda: self.convert() if self.files else self.choose())
        self.from_ = Pill(self, self, (156, 296, 146, 53), "pill", 31)
        self.mid = Pill(self, self, (386, 296, 67, 53), "mid", 31)
        self.to_ = Pill(self, self, (533, 296, 146, 53), "pill", 31)
        arrows = [Pill(self, self, (x, 354, 78, 23), "small", 20, None, "chevron") for x in (190, 566)]
        for button in (self.from_, arrows[0]):
            button.clicked.connect(lambda _=False: self.menu(True))
        for button in (self.to_, arrows[1]):
            button.clicked.connect(lambda _=False: self.menu(False))
        self.arrows = arrows
        self.mid.clicked.connect(self.swap)
        self.top = [Pill(self, self, (12, 7, 28, 28), "top", symbol="help"),
                    Pill(self, self, (39, 7, 28, 28), "top", symbol="gear")]
        self.top[0].clicked.connect(lambda: self.open("info"))
        self.top[1].clicked.connect(lambda: self.open("settings"))
        self.reveal = Pill(self, self, (297, 410, 240, 44), "top", 16)
        self.reveal.clicked.connect(self.reveal_files)
        self.cancel = Pill(self, self, (357, 410, 120, 38), "top", 16)
        self.cancel.clicked.connect(self.cancel_job)
        self.cancel.hide()
        self.reveal.hide()
        self.snow_layer = Snow(self)
        timer = QTimer(self)
        timer.timeout.connect(self.tick)
        timer.start(16)
        self.refresh()

    def new_flake(self, anywhere=False):
        r = random
        return [r.uniform(0, 834), r.uniform(0, 140) if anywhere else -6, r.uniform(0.8, 2.6),
                r.uniform(14, 34), r.uniform(0, 6.3), r.uniform(4, 14)]

    def drift(self, x):
        """Высота сугроба в точке x: ровный слой и три широких плавных холма."""
        if not 56 < x < 778:
            return 0.0
        taper = min(1.0, (x - 56) / 70, (778 - x) / 70)
        taper = taper * taper * (3 - 2 * taper)
        h = 14 + 3 * math.sin(x * 0.017 + 0.6) + 2 * math.sin(x * 0.036 + 2.0)
        for centre, amount, width in ((190, 11, 130), (417, 22, 150), (650, 13, 130)):
            h += amount * math.exp(-((x - centre) / width) ** 2)
        return min(h, 50.0) * taper * self.snow ** 0.85

    def step_snow(self, dt):
        pos = QCursor.pos()
        if self.isActiveWindow() and pos != self.last_pos:
            self.idle = 0.0
        self.last_pos = pos
        self.idle += dt
        if self.events and self.idle < 60:
            self.snow = min(1.0, self.snow + dt / 55)
        else:  # нет действий или эффекты выключены: сугробы тают
            self.snow = max(0.0, self.snow - dt / (5 if self.events else 2))
        top = 149
        for f in self.flakes:
            f[1] += f[3] * dt
            f[0] += math.sin(self.phase * 40 + f[4]) * f[5] * dt
            landed = 56 < f[0] < 778 and top - self.drift(f[0]) <= f[1] < top + 30
            if f[1] > 540 or landed:
                f[:] = self.new_flake()

    def tick(self):
        self.phase += 0.004
        if self.mode == "system" and int(self.phase * 250) % 60 == 0 and system_theme() != self.theme:
            self.set_theme(system_theme())
        self.fx += ((1.0 if self.events else 0.0) - self.fx) * 0.05
        for i, v in enumerate(self.items):
            self.items_shown[i] += (max(v, 0.0) - self.items_shown[i]) * 0.2
        if not self.overlay:
            self.step_snow(0.016)
            self.snow_layer.update()
            self.update()
            self.zone.update()

    def message(self):
        t = TEXT[self.lang]
        if self.dragging:
            return t["release"]
        if self.worker:
            return t["busy"].format(int(self.shown * 100))
        if self.result == "skip":
            return t["skip"]
        if self.result == "cancel":
            return t["cancelled"]
        if self.result:
            count, errors = self.result
            if errors:
                name, code = errors[0].rsplit("|", 1)
                return t["err_" + code].format(name)
            return t["done"].format(count, 0)
        return t["wait" if self.files else "drop"]

    def refresh(self):
        self.from_.setText(self.source)
        self.to_.setText(self.target)
        self.mid.setText(TEXT[self.lang]["to"])
        self.reveal.setText(TEXT[self.lang]["show" if sys.platform == "darwin" else "showw"])
        self.cancel.setText(TEXT[self.lang]["cancel"])
        for widget in (self.from_, self.to_, self.mid, self.zone):
            widget.setEnabled(not self.worker)
            widget.update()
        self.update()

    def set_format(self, fmt, is_source):
        if is_source:
            if kind_of(fmt) != kind_of(self.source):
                self.files = []
            self.source = fmt
            if self.target not in targets(kind_of(fmt)) or self.target == fmt:
                self.target = next(f for f in GROUPS[kind_of(fmt)] if f != fmt)
        else:
            self.target = fmt
        self.result = None
        self.refresh()

    def menu(self, is_source):
        t = TEXT[self.lang]
        if is_source:
            sections = [(t["kind_" + k], [(f, f) for f in GROUPS[k] if f != "PDF"]) for k in GROUPS]
            columns, current = 6, self.source
        else:
            kinds = [kind_of(self.source)] + (["audio"] if kind_of(self.source) == "video" else [])
            sections = [(t["kind_" + k] if len(kinds) > 1 else None,
                         [(f, f) for f in GROUPS[k] if f != "SVG"]) for k in kinds]
            columns, current = 4, self.target
        self.dropdown = Dropdown(self, sections, columns, 74, current,
                                 lambda f: self.set_format(f, is_source))
        arrow = self.arrows[0 if is_source else 1]
        arrow.hold = True
        arrow.glow(1.0)
        self.dropdown.destroyed.connect(lambda *_: self.release_arrow(arrow))
        button = self.from_ if is_source else self.to_
        middle = (self.mapToGlobal(QPoint(417, 0)) if is_source
                  else button.mapToGlobal(QPoint(button.width() // 2, 0))).x()
        top = button.mapToGlobal(QPoint(0, button.height())).y() + 6
        self.dropdown.popup(QPoint(middle - self.dropdown.width() // 2, top))

    def release_arrow(self, arrow):
        arrow.hold = False
        arrow.glow(1.0 if arrow.underMouse() else 0.0)

    def swap(self):
        if self.target != "PDF" and self.source != "SVG":
            old = self.source
            self.set_format(self.target, True)
            self.set_format(old, False)

    def add(self, names):
        good = [Path(n) for n in names if Path(n).is_file()]
        good = [p for p in good if fmt_of(p) != "PDF" and kind_of(fmt_of(p))]
        if not good:
            self.files, self.result = [], "skip"
            return self.refresh()
        kind = kind_of(fmt_of(good[0]))
        self.source = fmt_of(good[0])
        ready = self.target in targets(kind) and self.target != self.source
        if not ready:
            self.target = next(f for f in GROUPS[kind] if f != self.source)
        self.files = [p for p in good if kind_of(fmt_of(p)) == kind]
        self.result = None
        self.hide_reveal()
        self.refresh()
        self.animate("chips", 900)
        if ready:
            self.convert()

    def choose(self):
        kind = kind_of(self.source)
        masks = " ".join(f"*.{f.lower()}" for f in GROUPS[kind] if f != "PDF")
        extra = {"image": " *.jpg *.tif *.heif", "text": " *.htm *.markdown", "video": "", "audio": " *.aac"}[kind]
        names, _ = QFileDialog.getOpenFileNames(self, "Converter", "", f"Files ({masks}{extra})")
        if names:
            self.add(names)

    def convert(self):
        self.shown, self.result = 0.0, None
        self.hide_reveal()
        self.items = [0.0] * len(self.files)
        self.items_shown = [0.0] * len(self.files)
        self.current, self.cancelled = 0, False
        self.cancel.show()
        self.worker = Worker(list(self.files), self.target, self.out)
        self.worker.progress.connect(lambda v: setattr(self, "shown", v))
        self.worker.item.connect(self.on_item)
        self.worker.done.connect(lambda n, e: setattr(self, "result", (n, e)))
        self.worker.finished.connect(self.finished_)
        self.worker.start()
        self.refresh()

    def animate(self, name, ms):
        setattr(self, name, 0.0)
        a = QVariantAnimation(self, startValue=0.0, endValue=1.0, duration=ms)
        a.valueChanged.connect(lambda v: setattr(self, name, v))
        a.start(QAbstractAnimation.DeleteWhenStopped)

    def hide_reveal(self):
        self.reveal.hide()
        self.last = []

    def show_reveal(self):
        self.reveal.show()
        effect = QGraphicsOpacityEffect(self.reveal)
        self.reveal.setGraphicsEffect(effect)
        a = QVariantAnimation(self, startValue=0.0, endValue=1.0, duration=450)
        a.setEasingCurve(QEasingCurve.OutBack)
        a.valueChanged.connect(lambda v: (effect.setOpacity(min(v, 1.0)),
                                          self.reveal.move(290, 423 - int(20 * v))))
        a.start(QAbstractAnimation.DeleteWhenStopped)

    def on_item(self, i, value):
        self.items[i] = value
        if value >= 0:
            self.current = i

    def cancel_job(self):
        if self.worker:
            self.cancelled = True
            self.worker.stop = True
            if self.worker.process:
                self.worker.process.kill()

    def reveal_path(self, path):
        path = Path(path)
        if not path.exists():
            path = path.parent
        if sys.platform == "darwin":
            subprocess.run(["open", "-R", str(path)] if path.is_file() else ["open", str(path)])
        elif sys.platform == "win32":
            subprocess.run(["explorer", f"/select,{path}"] if path.is_file() else ["explorer", str(path)])
        else:
            QDesktopServices.openUrl(QUrl.fromLocalFile(str(path if path.is_dir() else path.parent)))

    def reveal_files(self):
        if self.last:
            self.reveal_path(self.last[0])

    def pick_folder(self):
        t = TEXT[self.lang]
        sections = [(None, [(t["choose"], "choose"), (t["nextto"], "next")])]
        self.dropdown = Dropdown(self, sections, 1, 250, "choose" if self.out else "next",
                                 self.folder_action)
        pill = self.overlay.folder
        right = pill.mapToGlobal(QPoint(pill.width() - 7, 0)).x()
        top = pill.mapToGlobal(QPoint(0, pill.height() - 7)).y() - 6
        self.dropdown.popup(QPoint(right - self.dropdown.width() + 10, top))

    def folder_action(self, value):
        if value == "choose":
            self.choose_folder()
        else:
            self.set_out(None)

    def choose_folder(self):
        path = QFileDialog.getExistingDirectory(self, "Converter", self.out or str(Path.home()))
        if path:
            self.set_out(path)

    def set_out(self, path):
        self.out = path
        self.store.setValue("out", path or "")
        if self.overlay:
            self.overlay.refresh()

    def finished_(self):
        worker = self.worker
        self.last = list(worker.outputs)
        today = QDate.currentDate().toString(Qt.ISODate)
        for dst, ext in zip(worker.outputs, worker.sources):
            self.history.insert(0, {"p": str(dst), "s": ext, "d": today})
        self.history = self.history[:3]
        self.store.setValue("history", json.dumps(self.history))
        if self.cancelled:
            self.result, self.cancelled = "cancel", False
        self.cancel.hide()
        self.worker, self.files = None, []
        self.animate("check", 900)
        self.refresh()
        if self.last:
            self.show_reveal()

    def open(self, kind):
        self.snow = 0.0
        if self.overlay:
            same = self.overlay.kind == kind
            self.overlay.dismiss()
            if same:
                return
        self.overlay = Overlay(self, kind)
        self.overlay.setFocus()
        for button in self.top:
            button.raise_()

    def set_theme(self, name):
        self.theme, self.c = name, THEMES[name]
        if self.overlay:
            self.overlay.hide()
        self.refresh()
        if self.overlay:
            self.overlay.shoot()
            self.overlay.show()
            self.overlay.refresh()
        for button in self.top:
            button.update()

    def toggle(self, what, value=None):
        if what == "theme":
            self.mode = {"system": "dark", "dark": "light", "light": "system"}[self.mode]
            self.theme = system_theme() if self.mode == "system" else self.mode
        elif what == "lang":
            codes = list(TEXT)
            self.lang = value or codes[(codes.index(self.lang) + 1) % len(codes)]
        else:
            self.events = not self.events
        self.store.setValue("mode" if what == "theme" else what,
                            self.mode if what == "theme" else getattr(self, what))
        self.c = THEMES[self.theme]
        self.overlay.hide()
        self.refresh()
        self.overlay.shoot()
        self.overlay.show()
        self.overlay.refresh()
        for button in self.top:
            button.update()

    def paintEvent(self, _):
        p = QPainter(self)
        p.setRenderHint(QPainter.Antialiasing)
        p.fillRect(self.rect(), QColor(self.c["bg"]))
        p.setPen(Qt.NoPen)
        glass(p, QRectF(11, 6, 57, 30), self.c["top"], 15)
        p.setFont(font(47))
        p.setPen(QColor(0, 0, 0, 45))
        p.drawText(QRect(0, 75, 834, 65), Qt.AlignCenter, "Converter.")
        p.setPen(QColor(self.c["text"]))
        p.drawText(QRect(0, 72, 834, 65), Qt.AlignCenter, "Converter.")

    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls() and not self.worker and not self.overlay:
            event.acceptProposedAction()
            self.dragging = True
            self.zone.glow(1.0)

    def dragLeaveEvent(self, _):
        self.dragging = False
        self.zone.glow(0.0)

    def dropEvent(self, event):
        self.dragging = False
        self.zone.glow(0.0)
        self.add([u.toLocalFile() for u in event.mimeData().urls() if u.isLocalFile()])
        event.acceptProposedAction()

    def closeEvent(self, event):
        if self.worker:
            self.worker.stop = True
            if self.worker.process:
                self.worker.process.kill()
            self.worker.wait()
        event.accept()


if __name__ == "__main__":
    app = QApplication(sys.argv)
    import base64
    from app_icon import ICON_PNG
    logo = QPixmap()
    logo.loadFromData(base64.b64decode(ICON_PNG))
    app.setWindowIcon(QIcon(logo))
    window = Window()
    window.setWindowOpacity(0)
    window.show()
    fade = QPropertyAnimation(window, b"windowOpacity")
    fade.setDuration(600)
    fade.setEndValue(1.0)
    fade.start()
    sys.exit(app.exec())
