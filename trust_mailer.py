#!/usr/bin/env python3
"""Trust Mailer — gửi mail hàng loạt từ danh sách Google Sheet (giao diện tkinter).

Chạy:  python3 trust_mailer.py
Chỉ dùng thư viện có sẵn của Python, không cần cài thêm gì.
"""

import base64
import csv
import ctypes
import functools
import hashlib
import imaplib
import io
import json
import os
import queue
import random
import re
import smtplib
import socket
import ssl
import struct
import subprocess
import sys
import tempfile
import threading
import time
import urllib.error
import urllib.request
import webbrowser
from email.message import EmailMessage
from email.utils import formataddr, formatdate, make_msgid
from pathlib import Path

APP_VERSION = "1.0.0"   # workflow build tự thay bằng 1.0.<số lượt build>
UPDATE_REPO = ""        # repo GitHub công khai chứa các bản phát hành, dạng "chủ/tên-repo"
UPDATE_ASSET = "TrustMailer.exe"
IS_WINDOWS_EXE = bool(getattr(sys, "frozen", False)) and sys.platform == "win32"

if getattr(sys, "frozen", False):
    # Chạy dạng file .exe (PyInstaller): cấu hình và dữ liệu nằm cạnh file .exe,
    # còn tài nguyên đóng gói sẵn nằm trong thư mục tạm của PyInstaller.
    ROOT = Path(sys.executable).resolve().parent
    BUNDLE_DIR = Path(getattr(sys, "_MEIPASS", ROOT))
else:
    ROOT = Path(__file__).resolve().parent
    BUNDLE_DIR = ROOT

DATA_DIR = Path(os.environ.get("DATA_DIR") or ROOT / "data")
ENV_FILE = ROOT / ".env"
LOG_FILE = DATA_DIR / "sent-log.json"
TEMPLATE_FILE = DATA_DIR / "template.json"
PREVIEW_FILE = DATA_DIR / "preview.html"
# Hình đặt cạnh chương trình (assets/banner.jpg) được ưu tiên hơn hình đóng gói sẵn.
BANNER_FILE = ROOT / "assets" / "banner.jpg"
if not BANNER_FILE.exists():
    BANNER_FILE = BUNDLE_DIR / "assets" / "banner.jpg"
BANNER_REF = "@banner"                      # tên ảnh đặc biệt trỏ tới hình banner đi kèm
IMAGES_DIR = DATA_DIR / "images"            # nơi lưu các ảnh người dùng chèn vào nội dung
IMAGE_TYPES = {".jpg": "jpeg", ".jpeg": "jpeg", ".png": "png", ".gif": "gif"}
MAIL_IMAGE_WIDTH = 650                      # bề rộng cột nội dung mail = bề rộng tối đa của ảnh
MAIL_FONT = "font-family:Arial,Helvetica,sans-serif;font-size:14px;line-height:1.6;color:#1a1a1a"
TEXT_COLORS = [                             # bảng màu chữ có sẵn trong trình soạn thảo
    ("Đỏ", "#ff0000"), ("Đỏ đậm", "#c00000"), ("Cam", "#ed7d31"), ("Xanh lá", "#00a651"),
    ("Xanh dương", "#0070c0"), ("Xanh đậm", "#1f3864"), ("Tím", "#7030a0"), ("Xám", "#7f7f7f"),
]
MIN_IMAGE_WIDTH = 16                        # bề rộng nhỏ nhất khi kéo thu ảnh
MAX_STORED_WIDTH = 1300                     # ảnh rộng hơn mức này được thu nhỏ khi chèn

CONFIG_DEFAULTS = {
    "SMTP_HOST": "pro02.emailserver.vn",
    "SMTP_PORT": "465",
    "SMTP_USER": "info@trustnetwork.vn",
    "SMTP_PASS": "",
    "FROM_NAME": "Trust Logistics Network",
    "FROM_EMAIL": "info@trustnetwork.vn",
    "SHEET_ID": "",   # mỗi máy dán link Google Sheet trong «Cài đặt»; không ghi sẵn vào mã công khai
    "SHEET_GID": "0",
    "LOCAL_CSV": "",
    # Chép mỗi mail đã gửi vào thư mục «Đã gửi» của hộp thư (qua IMAP, cùng tài khoản và mật khẩu).
    "SAVE_SENT": "1",
    "IMAP_HOST": "",          # để trống = dùng luôn máy chủ SMTP
    "IMAP_PORT": "993",
    "SENT_FOLDER": "",        # để trống = tự tìm thư mục Đã gửi
}

DEFAULT_SUBJECT = "Join Trust Logistics Network – More Connections, Bigger Opportunities"
# Nội dung mẫu: **...** là chữ đậm; hình banner được chèn ở cuối (xem legacy_to_doc).
DEFAULT_BODY = """Greetings to {{Company}},

Are you looking to expand your international business network, connect with reliable logistics partners, and unlock new business opportunities worldwide?
Join Trust Logistics Network and become part of a growing community of logistics professionals across 20+ countries worldwide.

**Why Join Trust?**
• 🌍 Global Connections: Build relationships with logistics partners and members across 20+ countries.
• 🤝 Trusted Network: Connect with members who belong to at least 1–2 established and reputable international networks.
• 🌐 Experienced Community: Build long-term partnerships with members who have been part of Trust for 1–3 years.

**Join Trust as a Basic Member for just:**
• Basic Membership: USD 200/First Year
• Includes financial protection coverage of up to USD 1,000 per year.

Don't miss the opportunity to grow your business through stronger international connections.
We welcome you visit our website at: https://trustnetwork.vn/
Join Trust today and take your business further!

Best regards,
**Ms. Sunny – Business Development Officer**
**TRUST LOGISTICS NETWORK**
Head office: 55/1 Ho Van Hue Street, Duc Nhuan Ward, Ho Chi Minh City, Vietnam
Branch: 39 Nguyen Quy Duc Street, Binh Trung Ward, HCM City
Hai Phong Branch: Room 416, 441 Da Nang Street, Dong Hai Ward, Hai Phong City
Da Nang R.O.: 10th Floor, ACB Building, 218 Bach Dang Street, Hai Chau Ward, Da Nang City
Tel : (+84-28) 62813317
Mobile phone: +84 974 881 705
Email: info@trustnetwork.vn
https://trustnetwork.vn/"""

STATUS_LABEL = {
    "pending": "Chờ gửi",
    "sending": "Đang gửi…",
    "sent": "✓ Đã gửi",
    "tested": "Đã chạy thử",
    "failed": "✗ Lỗi",
    "invalid": "Không hợp lệ",
    "duplicate": "Trùng",
}
SENDABLE = ("pending", "failed", "tested")
EMAIL_RE = re.compile(r'^[^\s@<>(),;:"]+@[^\s@<>(),;:"]+\.[a-z]{2,}$', re.I)


class MailerError(Exception):
    """Lỗi có nội dung hiển thị thẳng cho người dùng."""


# ====================================================================== cấu hình

def parse_env(path):
    values = {}
    try:
        text = Path(path).read_text(encoding="utf-8")
    except OSError:
        return values
    for line in text.splitlines():
        m = re.match(r"^\s*([A-Za-z0-9_]+)\s*=\s*(.*)$", line)
        if not m or line.lstrip().startswith("#"):
            continue
        value = m.group(2).strip()
        if len(value) >= 2 and value[0] == value[-1] and value[0] in "\"'":
            value = value[1:-1]
        values[m.group(1)] = value
    return values


def load_config():
    cfg = dict(CONFIG_DEFAULTS)
    cfg.update(parse_env(ENV_FILE))
    for key in CONFIG_DEFAULTS:
        if os.environ.get(key):
            cfg[key] = os.environ[key]
    if not cfg.get("FROM_EMAIL"):
        cfg["FROM_EMAIL"] = cfg["SMTP_USER"]
    return cfg


def save_config(updates):
    """Ghi các giá trị vào .env, giữ nguyên những dòng khác."""
    try:
        lines = ENV_FILE.read_text(encoding="utf-8").splitlines()
    except OSError:
        lines = []
    remaining = dict(updates)
    for i, line in enumerate(lines):
        m = re.match(r"^\s*([A-Za-z0-9_]+)\s*=", line)
        if m and m.group(1) in remaining and not line.lstrip().startswith("#"):
            lines[i] = "%s=%s" % (m.group(1), remaining.pop(m.group(1)))
    lines.extend("%s=%s" % item for item in remaining.items())
    ENV_FILE.write_text("\n".join(lines) + "\n", encoding="utf-8")
    try:
        os.chmod(ENV_FILE, 0o600)
    except OSError:
        pass


def smtp_ready(cfg):
    return bool(cfg["SMTP_HOST"] and cfg["SMTP_USER"] and cfg["SMTP_PASS"])


def sheet_url(cfg):
    if not cfg["SHEET_ID"]:
        return ""
    return "https://docs.google.com/spreadsheets/d/%s/edit#gid=%s" % (cfg["SHEET_ID"], cfg["SHEET_GID"] or "0")


def parse_sheet_link(text):
    """Nhận link Google Sheet (hoặc ID trần), trả về (sheet_id, gid)."""
    text = text.strip()
    if not text:
        return "", "0"
    m = re.search(r"/spreadsheets/d/([A-Za-z0-9_-]+)", text)
    sheet_id = m.group(1) if m else text
    if not re.match(r"^[A-Za-z0-9_-]{20,}$", sheet_id):
        raise MailerError("Link Google Sheet không hợp lệ.")
    g = re.search(r"[#?&]gid=(\d+)", text)
    return sheet_id, (g.group(1) if g else "0")


# ====================================================================== lưu trữ

def read_json(path, fallback):
    try:
        return json.loads(Path(path).read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return fallback


def write_json(path, value):
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    tmp = Path(str(path) + ".tmp")
    tmp.write_text(json.dumps(value, ensure_ascii=False, indent=2), encoding="utf-8")
    os.replace(tmp, path)


# ====================================================================== danh sách

def fetch_csv(cfg):
    if cfg["LOCAL_CSV"]:
        path = Path(cfg["LOCAL_CSV"])
        if not path.is_absolute():
            path = ROOT / path
        try:
            return path.read_text(encoding="utf-8-sig")
        except OSError:
            raise MailerError("Không đọc được file danh sách: %s" % cfg["LOCAL_CSV"])
    if not cfg["SHEET_ID"]:
        raise MailerError("Chưa có link Google Sheet — bấm «Cài đặt» để dán link danh sách.")
    url = "https://docs.google.com/spreadsheets/d/%s/export?format=csv&gid=%s" % (
        cfg["SHEET_ID"], cfg["SHEET_GID"] or "0")
    try:
        with urllib.request.urlopen(url, timeout=20) as res:
            content_type = res.headers.get("Content-Type", "")
            data = res.read()
    except urllib.error.HTTPError:
        content_type, data = "", b""
    except ssl.SSLCertVerificationError:
        raise MailerError("Python trên máy thiếu chứng chỉ SSL nên không mở được Google Sheet.")
    except (urllib.error.URLError, OSError):
        raise MailerError("Không kết nối được Google Sheet — kiểm tra mạng rồi thử lại.")
    if "csv" not in content_type:
        raise MailerError(
            'Không đọc được Google Sheet. Hãy bật chia sẻ "Bất kỳ ai có đường liên kết đều xem được".')
    return data.decode("utf-8-sig", errors="replace")


def find_column(header, names):
    for i, cell in enumerate(header):
        if any(n in cell for n in names):
            return i
    return -1


def parse_recipients(csv_text, sent_log):
    table = list(csv.reader(io.StringIO(csv_text)))
    if not table:
        raise MailerError("Sheet đang trống.")
    header = [h.strip().lower() for h in table[0]]
    # Cột CC: tiêu đề có chữ "cc" đứng riêng ("Mail CC", "CC", "Email CC"). Tìm trước, để cột này
    # không bị nhận nhầm là cột Email.
    i_cc = next((i for i, h in enumerate(header) if re.search(r"(?<![a-z0-9])cc(?![a-z0-9])", h)), -1)
    i_email = find_column([("" if i == i_cc else h) for i, h in enumerate(header)], ("email", "e-mail", "mail"))
    i_company = find_column(header, ("company", "công ty", "cong ty", "name", "tên"))
    i_status = find_column(header, ("status", "trạng thái", "trang thai"))
    if i_email < 0:
        raise MailerError('Sheet thiếu cột "Email" ở dòng tiêu đề.')

    def cell(row, index):
        return row[index].strip() if 0 <= index < len(row) else ""

    seen = set()
    rows = []
    for n, raw in enumerate(table[1:], start=2):
        raw_email = cell(raw, i_email)
        company = cell(raw, i_company)
        sheet_status = cell(raw, i_status)
        if not raw_email and not company:
            continue
        emails = [e for e in re.split(r"[\s;,]+", raw_email) if e]
        key = ",".join(sorted(e.lower() for e in emails))
        # Mail CC: nhiều địa chỉ ngăn bằng dấu phẩy. Bỏ địa chỉ lặp lại và địa chỉ đã nằm ở cột Email.
        cc, known = [], {e.lower() for e in emails}
        for address in re.split(r"[\s;,]+", cell(raw, i_cc)):
            if address and address.lower() not in known:
                known.add(address.lower())
                cc.append(address)
        bad_cc = [e for e in cc if not EMAIL_RE.match(e)]
        row = {
            "id": "r%d" % n, "rowNumber": n, "email": ", ".join(emails), "emails": emails, "cc": cc,
            "key": key, "company": company, "status": "pending", "note": "", "at": None,
        }
        logged = sent_log.get(key)
        if not emails or not all(EMAIL_RE.match(e) for e in emails):
            row["status"] = "invalid"
            row["note"] = "Email sai định dạng" if emails else "Thiếu email"
        elif bad_cc:
            row["status"], row["note"] = "invalid", "Mail CC sai định dạng: " + ", ".join(bad_cc)
        elif not company:
            row["status"], row["note"] = "invalid", "Thiếu tên công ty"
        elif key in seen:
            row["status"], row["note"] = "duplicate", "Trùng email với dòng phía trên"
        elif logged and logged.get("status") == "sent":
            row["status"], row["at"] = "sent", logged.get("at")
        elif re.search(r"sent|đã gửi|da gui|done", sheet_status, re.I):
            row["status"], row["note"] = "sent", "Sheet ghi: %s" % sheet_status
        elif logged and logged.get("status") == "failed":
            row["status"], row["note"], row["at"] = "failed", logged.get("error", ""), logged.get("at")
        if emails:
            seen.add(key)
        rows.append(row)
    return rows


# ====================================================================== nội dung mail

def fill(text, row):
    def repl(match):
        name = match.group(1).lower()
        if name == "company":
            return row["company"]
        if name == "email":
            return row["email"]
        return match.group(0)
    return re.sub(r"\{\{\s*([A-Za-z_]+)\s*\}\}", repl, text)


def escape_html(text):
    return (text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;"))


def text_to_html(text):
    h = escape_html(text)
    h = re.sub(r"(https?://[^\s<]*[^\s<.,;:!?)])", r'<a href="\1" style="color:#0b4ea2">\1</a>', h)
    h = re.sub(r"(^|[\s:(])([a-z0-9._%+-]+@[a-z0-9.-]+\.[a-z]{2,})",
               r'\1<a href="mailto:\2" style="color:#0b4ea2">\2</a>', h, flags=re.I | re.M)
    return h.replace("\t", "&nbsp;&nbsp;&nbsp;").replace("\r\n", "\n").replace("\n", "<br>\n")


# ---------------------------------------------------------------------- tài liệu soạn thảo
#
# Nội dung mail là một danh sách các mẩu ("doc"), theo đúng thứ tự xuất hiện:
#   {"text": "...", "b": True, "i": True, "u": True, "c": "#ff0000"}
#                                                      đoạn chữ, kèm định dạng và màu chữ nếu có
#   {"image": "<tên ảnh>"}                             một ảnh chèn tại vị trí đó
# Tên ảnh là tên file trong data/images, riêng "@banner" là hình banner đi kèm chương trình.

def legacy_to_doc(body, with_banner=True):
    """Chuyển nội dung kiểu cũ (chữ thuần, **đậm**, banner ở cuối) sang doc."""
    doc = []
    for n, piece in enumerate(re.split(r"\*\*(.+?)\*\*", str(body))):
        if piece:
            doc.append({"text": piece, "b": True} if n % 2 else {"text": piece})
    if with_banner:
        doc.append({"text": "\n\n"})
        doc.append({"image": BANNER_REF})
    return normalize_doc(doc)


def clean_color(value):
    """Màu dạng #rrggbb (chữ thường), hoặc None nếu không hợp lệ."""
    value = str(value or "").strip().lower()
    return value if re.fullmatch(r"#[0-9a-f]{6}", value) else None


def same_style(a, b):
    return all(bool(a.get(f)) == bool(b.get(f)) for f in "biu") and a.get("c") == b.get("c")


def normalize_doc(doc):
    """Giữ lại những mẩu hợp lệ và gộp các đoạn chữ liền nhau có cùng định dạng."""
    clean = []
    for item in doc if isinstance(doc, list) else []:
        if not isinstance(item, dict):
            continue
        if isinstance(item.get("image"), str) and item["image"]:
            image = {"image": item["image"]}
            if isinstance(item.get("w"), (int, float)) and item["w"] > 0:
                image["w"] = clamp_width(item["w"])      # bề rộng người dùng đã kéo chỉnh
            clean.append(image)
        elif isinstance(item.get("text"), str) and item["text"]:
            piece = {"text": item["text"]}
            for flag in "biu":
                if item.get(flag):
                    piece[flag] = True
            if clean_color(item.get("c")):
                piece["c"] = clean_color(item["c"])
            last = clean[-1] if clean else None
            if last and "text" in last and same_style(last, piece):
                last["text"] += piece["text"]
            else:
                clean.append(piece)
    return clean


def default_template():
    return {"subject": DEFAULT_SUBJECT, "doc": legacy_to_doc(DEFAULT_BODY)}


def load_template():
    saved = read_json(TEMPLATE_FILE, {})
    if not isinstance(saved, dict):
        saved = {}
    template = default_template()
    if isinstance(saved.get("subject"), str):
        template["subject"] = saved["subject"]
    if isinstance(saved.get("doc"), list):
        template["doc"] = normalize_doc(saved["doc"])
    elif isinstance(saved.get("body"), str):          # file lưu từ bản cũ
        template["doc"] = legacy_to_doc(saved["body"], saved.get("attachBanner", True))
    return template


def resolve_image(ref):
    if ref == BANNER_REF:
        return BANNER_FILE
    return IMAGES_DIR / Path(str(ref)).name     # chỉ lấy tên file, không cho trỏ ra ngoài thư mục


def purge_image_variants():
    """Xoá các bản thu nhỏ tạo cho lần gửi trước; cần thì chúng được tạo lại."""
    try:
        for path in IMAGES_DIR.iterdir():
            if re.fullmatch(r"[0-9a-f]{12}-w\d+\.(png|jpg)", path.name):
                path.unlink()
    except OSError:
        pass


def clamp_width(value):
    return max(MIN_IMAGE_WIDTH, min(MAIL_IMAGE_WIDTH, int(round(value))))


def image_width(item):
    """Bề rộng hiển thị của ảnh trong mail: số người dùng đã chỉnh, hoặc cỡ gốc (tối đa 650px)."""
    if item.get("w"):
        return clamp_width(item["w"])
    return clamp_width(image_size(resolve_image(item["image"]))[0] or MAIL_IMAGE_WIDTH)


def doc_images(doc):
    """Các cặp (tên ảnh, bề rộng) đang dùng, mỗi cặp một lần, bỏ ảnh đã mất file, theo thứ tự xuất hiện."""
    found = []
    for item in doc:
        ref = item.get("image")
        if ref and resolve_image(ref).is_file():
            key = (ref, image_width(item))
            if key not in found:
                found.append(key)
    return found


def image_for_mail(ref, width):
    """File thực sự đi kèm mail cho ảnh hiển thị ở bề rộng `width`.

    Ảnh gốc lớn hơn nhiều so với cỡ hiển thị thì dùng một bản thu nhỏ (gấp đôi bề rộng
    hiển thị để vẫn nét trên màn hình mật độ cao), cho mail nhẹ hơn.
    """
    path = resolve_image(ref)
    ext = path.suffix.lower()
    target = width * 2
    data = _read_image_bytes(str(path))
    if ext == ".gif" or image_size(data)[0] <= target * 1.25 or image_engine() == "none":
        return path
    variant = IMAGES_DIR / ("%s-w%d%s" % (hashlib.sha1(data).hexdigest()[:12], target,
                                          ".png" if ext == ".png" else ".jpg"))
    if not variant.exists():
        smaller = _resize_image(data, ext, target)
        if not smaller or len(smaller[0]) >= len(data):
            return path
        IMAGES_DIR.mkdir(parents=True, exist_ok=True)
        variant.write_bytes(smaller[0])
    return variant


def doc_text(doc, row=None):
    text = "".join(item.get("text", "") for item in doc)
    return fill(text, row) if row else text


def image_size(source):
    """Đọc (rộng, cao) từ phần đầu file PNG / GIF / JPEG; (0, 0) nếu không phải ảnh hợp lệ."""
    data = source if isinstance(source, bytes) else _read_image_bytes(str(source))
    if data[:8] == b"\x89PNG\r\n\x1a\n" and len(data) >= 24:
        return struct.unpack(">II", data[16:24])
    if data[:6] in (b"GIF87a", b"GIF89a") and len(data) >= 10:
        return struct.unpack("<HH", data[6:10])
    if data[:2] == b"\xff\xd8":
        i = 2
        while i + 9 < len(data):
            if data[i] != 0xFF:
                i += 1
                continue
            marker = data[i + 1]
            if marker == 0xFF:
                i += 1
            elif marker in (0x01, 0xD8) or 0xD0 <= marker <= 0xD7:
                i += 2
            elif 0xC0 <= marker <= 0xCF and marker not in (0xC4, 0xC8, 0xCC):
                height, width = struct.unpack(">HH", data[i + 5:i + 9])
                return width, height
            else:
                i += 2 + struct.unpack(">H", data[i + 2:i + 4])[0]
    return 0, 0


@functools.lru_cache(maxsize=64)
def _read_image_bytes(path):
    try:
        return Path(path).read_bytes()
    except OSError:
        return b""


def image_engine():
    """Công cụ dùng để thu nhỏ / chuyển định dạng ảnh: 'pillow', 'sips' (macOS) hoặc 'none'."""
    try:
        import PIL.Image  # noqa: F401
        return "pillow"
    except ImportError:
        pass
    if sys.platform == "darwin" and Path("/usr/bin/sips").exists():
        return "sips"
    return "none"


def _resize_image(data, ext, max_width, as_png=False, exact=False):
    """Thu ảnh về bề rộng tối đa `max_width` (exact=True: đúng bằng bề rộng đó, kể cả phóng to).

    Trả về (bytes, đuôi file) hoặc None nếu không làm được.
    """
    engine = image_engine()
    if engine == "pillow":
        try:
            from PIL import Image, ImageOps
            with Image.open(io.BytesIO(data)) as im:
                im = ImageOps.exif_transpose(im)
                if im.width > max_width or exact:
                    im = im.resize((max_width, max(1, round(im.height * max_width / im.width))),
                                   Image.LANCZOS)
                out = io.BytesIO()
                if as_png or ext == ".png":
                    im.convert("RGBA" if "A" in im.getbands() or im.mode == "P" else "RGB").save(out, "PNG")
                    return out.getvalue(), ".png"
                im.convert("RGB").save(out, "JPEG", quality=85, optimize=True)
                return out.getvalue(), ".jpg"
        except Exception:
            return None
    if engine == "sips":
        with tempfile.TemporaryDirectory() as tmp:
            src = Path(tmp) / ("in" + ext)
            dst = Path(tmp) / ("out" + (".png" if as_png else ext))
            src.write_bytes(data)
            cmd = ["/usr/bin/sips"]
            if as_png:
                cmd += ["-s", "format", "png"]
            if exact or image_size(data)[0] > max_width:
                cmd += ["--resampleWidth", str(max_width)]
            if len(cmd) == 1:
                return data, ext
            result = subprocess.run(cmd + [str(src), "--out", str(dst)], capture_output=True)
            if result.returncode == 0 and dst.exists():
                return dst.read_bytes(), dst.suffix
    return None


def thumbnail_png(path, width, exact=False):
    """Ảnh dạng PNG để hiện trong trình soạn thảo (tkinter không tự đọc được JPEG)."""
    data = _read_image_bytes(str(path))
    if not data:
        return None
    result = _resize_image(data, Path(path).suffix.lower(), width, as_png=True, exact=exact)
    return result[0] if result else None


def import_image(source):
    """Chép ảnh người dùng chọn vào data/images (thu nhỏ nếu quá rộng), trả về tên ảnh."""
    source = Path(source)
    ext = source.suffix.lower()
    if ext not in IMAGE_TYPES:
        raise MailerError("Chỉ chèn được ảnh JPG, PNG hoặc GIF.")
    try:
        data = source.read_bytes()
    except OSError:
        raise MailerError("Không đọc được file ảnh.")
    width, _height = image_size(data)
    if not width:
        raise MailerError("File này không phải ảnh JPG, PNG hoặc GIF hợp lệ.")
    if width > MAX_STORED_WIDTH and ext != ".gif":     # GIF có thể là ảnh động, giữ nguyên
        smaller = _resize_image(data, ext, MAX_STORED_WIDTH)
        if smaller:
            data, ext = smaller
    name = hashlib.sha1(data).hexdigest()[:12] + (".jpg" if ext == ".jpeg" else ext)
    IMAGES_DIR.mkdir(parents=True, exist_ok=True)
    target = IMAGES_DIR / name
    if not target.exists():
        target.write_bytes(data)
    return name


def render_html(doc, row, src_for):
    """HTML của nội dung mail.

    src_for(tên ảnh, bề rộng) trả về địa chỉ ảnh: cid: khi gửi, file: khi xem trước.
    """
    parts = []
    for item in doc:
        ref = item.get("image")
        if ref:
            if resolve_image(ref).is_file():
                width = image_width(item)
                parts.append('<img src="%s" width="%d" alt="" style="max-width:100%%;height:auto;'
                             'border:0;vertical-align:middle">' % (src_for(ref, width), width))
            continue
        chunk = text_to_html(fill(item.get("text", ""), row))
        if item.get("b"):
            chunk = "<strong>%s</strong>" % chunk
        if item.get("i"):
            chunk = "<em>%s</em>" % chunk
        if item.get("u"):
            chunk = "<u>%s</u>" % chunk
        if item.get("c"):
            chunk = '<span style="color:%s">%s</span>' % (item["c"], chunk)
        parts.append(chunk)
    # Nội dung nằm trong một cột rộng đúng 650px, bằng bề rộng lớn nhất của ảnh: ảnh kéo hết ô soạn
    # thì cũng rộng hết phần nội dung mail. Outlook (Windows) bỏ qua max-width nên cần thêm một bảng
    # có bề rộng cố định, chỉ Outlook đọc ([if mso]); các trình mail khác dùng thẻ div co giãn được.
    return ('<!--[if mso]><table role="presentation" cellpadding="0" cellspacing="0" border="0" '
            'width="%(w)d" style="width:%(w)dpx"><tr><td style="%(font)s"><![endif]-->'
            '<div style="max-width:%(w)dpx;%(font)s">%(body)s</div>'
            '<!--[if mso]></td></tr></table><![endif]-->'
            % {"w": MAIL_IMAGE_WIDTH, "font": MAIL_FONT, "body": "".join(parts)})


def mail_document(html, subject):
    """Bọc nội dung thành trang HTML hoàn chỉnh để gửi đi.

    Phần OfficeDocumentSettings giúp Outlook trên màn hình phóng to (125%, 150%…) phóng cả chữ,
    bảng và ảnh theo cùng một tỉ lệ, để ảnh và cột nội dung luôn khớp nhau.
    """
    return ('<!DOCTYPE html>\n<html xmlns="http://www.w3.org/1999/xhtml" '
            'xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office">\n'
            '<head>\n<meta http-equiv="Content-Type" content="text/html; charset=utf-8">\n'
            '<meta name="viewport" content="width=device-width, initial-scale=1">\n'
            '<title>%s</title>\n'
            '<!--[if gte mso 9]><xml><o:OfficeDocumentSettings><o:AllowPNG/>'
            '<o:PixelsPerInch>96</o:PixelsPerInch></o:OfficeDocumentSettings></xml><![endif]-->\n'
            '</head>\n<body>\n%s\n</body>\n</html>\n' % (escape_html(subject), html))


def render_subject(tpl, row):
    return re.sub(r"[\r\n]+", " ", fill(tpl["subject"], row)).strip()


def build_message(cfg, tpl, row):
    doc = tpl["doc"]
    images = doc_images(doc)
    cids = {key: "img%d@trust-mailer" % (n + 1) for n, key in enumerate(images)}
    html = mail_document(render_html(doc, row, lambda ref, width: "cid:" + cids[(ref, width)]),
                         render_subject(tpl, row))
    msg = EmailMessage()
    msg["From"] = formataddr((cfg["FROM_NAME"], cfg["FROM_EMAIL"]))
    msg["To"] = ", ".join(row["emails"])
    if row.get("cc"):
        msg["Cc"] = ", ".join(row["cc"])       # máy chủ gửi tới cả To lẫn Cc; người nhận thấy nhau
    msg["Subject"] = render_subject(tpl, row)
    msg["Date"] = formatdate(localtime=True)
    msg["Message-ID"] = make_msgid(domain=cfg["FROM_EMAIL"].rsplit("@", 1)[-1])
    msg.set_content(doc_text(doc, row) or " ", cte="quoted-printable")
    msg.add_alternative(html, subtype="html", cte="quoted-printable")
    html_part = msg.get_payload()[1]
    for n, (ref, width) in enumerate(images):
        path = image_for_mail(ref, width)
        ext = path.suffix.lower()
        name = "trust-logistics-network%s" % ext if ref == BANNER_REF else "image-%d%s" % (n + 1, ext)
        html_part.add_related(
            path.read_bytes(), maintype="image", subtype=IMAGE_TYPES.get(ext, "jpeg"),
            cid="<%s>" % cids[(ref, width)], filename=name, disposition="inline")
    return msg


def write_preview(tpl, row):
    subject = render_subject(tpl, row)
    html = render_html(tpl["doc"], row, lambda ref, width: image_for_mail(ref, width).as_uri())
    page = (
        '<!doctype html><html lang="vi"><meta charset="utf-8"><title>Xem trước mail</title>'
        '<body style="margin:0;background:#eef1f6;font-family:Arial,Helvetica,sans-serif">'
        '<div style="max-width:760px;margin:24px auto;background:#fff;border:1px solid #dfe5ee;border-radius:10px">'
        '<div style="padding:16px 20px;border-bottom:1px solid #dfe5ee">'
        '<div style="font-size:17px;font-weight:bold;color:#152033">%s</div>'
        '<div style="font-size:13px;color:#5d6b82;margin-top:4px">Tới: %s &lt;%s&gt;%s</div></div>'
        '<div style="padding:20px">%s</div></div></body></html>'
    ) % (escape_html(subject), escape_html(row["company"]), escape_html(row["email"]),
         "<br>CC: " + escape_html(", ".join(row["cc"])) if row.get("cc") else "", html)
    DATA_DIR.mkdir(parents=True, exist_ok=True)
    PREVIEW_FILE.write_text(page, encoding="utf-8")
    return PREVIEW_FILE


# ====================================================================== SMTP

def open_smtp(cfg):
    if not smtp_ready(cfg):
        raise MailerError("Chưa có mật khẩu SMTP — bấm «Cài đặt» để nhập.")
    host, port = cfg["SMTP_HOST"], int(cfg["SMTP_PORT"] or 465)
    context = ssl.create_default_context()
    if port == 465:
        smtp = smtplib.SMTP_SSL(host, port, timeout=30, context=context)
    else:
        smtp = smtplib.SMTP(host, port, timeout=30)
        smtp.ehlo()
        if smtp.has_extn("starttls"):
            smtp.starttls(context=context)
            smtp.ehlo()
        elif host not in ("localhost", "127.0.0.1"):
            smtp.close()
            raise MailerError("Máy chủ mail không hỗ trợ mã hoá ở cổng %d — hãy dùng cổng 465." % port)
    try:
        smtp.login(cfg["SMTP_USER"], cfg["SMTP_PASS"])
    except Exception:
        smtp.close()
        raise
    return smtp


def close_smtp(smtp):
    try:
        smtp.quit()
    except Exception:
        pass


def is_auth_error(exc):
    return isinstance(exc, smtplib.SMTPAuthenticationError)


def _decode(value):
    if isinstance(value, bytes):
        value = value.decode("utf-8", errors="replace")
    return re.sub(r"\s+", " ", str(value)).strip()[:200]


def explain(exc):
    if isinstance(exc, MailerError):
        return str(exc)
    if isinstance(exc, imaplib.IMAP4.error):
        return "Máy chủ hộp thư (IMAP) báo lỗi: %s" % (_decode(exc.args[0] if exc.args else exc) or "không rõ")
    if is_auth_error(exc):
        return "Máy chủ từ chối đăng nhập — sai tài khoản hoặc mật khẩu SMTP."
    if isinstance(exc, smtplib.SMTPRecipientsRefused):
        parts = ["%s: %s %s" % (addr, code, _decode(msg)) for addr, (code, msg) in exc.recipients.items()]
        return "Địa chỉ bị từ chối — " + "; ".join(parts)
    if isinstance(exc, smtplib.SMTPResponseException):
        return "Máy chủ trả lời: %s %s" % (exc.smtp_code, _decode(exc.smtp_error))
    if isinstance(exc, ssl.SSLCertVerificationError):
        return "Chứng chỉ bảo mật của máy chủ mail không hợp lệ."
    if isinstance(exc, (socket.timeout, TimeoutError)):
        return "Máy chủ mail không phản hồi (hết thời gian chờ)."
    if isinstance(exc, (smtplib.SMTPServerDisconnected, ConnectionError, socket.gaierror, OSError)):
        return "Không kết nối được máy chủ mail (%s)." % _decode(exc)
    return _decode(exc) or exc.__class__.__name__


# ---------------------------------------------------------------------- lưu vào thư mục Đã gửi
#
# Gửi qua SMTP chỉ đưa mail đi; bản nằm trong «Đã gửi» là do phần mềm mail tự chép vào hộp thư.
# Ở đây làm đúng việc đó: đăng nhập hộp thư bằng IMAP rồi chép (APPEND) mail vừa gửi vào thư mục Đã gửi.

SENT_FOLDER_NAMES = ("sent", "sent items", "sent messages", "sent mail", "đã gửi", "thư đã gửi")


def save_sent_enabled(cfg):
    return str(cfg.get("SAVE_SENT", "1")).strip().lower() not in ("", "0", "no", "false", "off")


def open_imap(cfg):
    host = (cfg.get("IMAP_HOST") or "").strip() or cfg["SMTP_HOST"]
    port = int(cfg.get("IMAP_PORT") or 993)
    context = ssl.create_default_context()
    extra = {"timeout": 30} if sys.version_info >= (3, 9) else {}
    if port == 993:
        imap = imaplib.IMAP4_SSL(host, port, ssl_context=context, **extra)
    else:
        imap = imaplib.IMAP4(host, port, **extra)
        if "STARTTLS" in imap.capabilities:
            imap.starttls(ssl_context=context)
        elif host not in ("localhost", "127.0.0.1"):
            close_imap(imap)
            raise MailerError("Máy chủ hộp thư không hỗ trợ mã hoá ở cổng %d — hãy dùng cổng 993." % port)
    try:
        imap.login(cfg["SMTP_USER"], cfg["SMTP_PASS"])
    except imaplib.IMAP4.error:
        close_imap(imap)
        raise MailerError("Hộp thư từ chối đăng nhập (IMAP) — sai tài khoản hoặc mật khẩu.")
    return imap


def close_imap(imap):
    try:
        imap.logout()
    except Exception:
        try:
            imap.shutdown()
        except Exception:
            pass


def parse_imap_list(lines):
    """Đọc trả lời của lệnh LIST thành [(các cờ viết thường, dấu ngăn cấp thư mục, tên thư mục)]."""
    folders = []
    for line in lines or []:
        literal = None
        if isinstance(line, tuple):                 # tên thư mục gửi dạng literal: (b'(..) "." {5}', b'tên')
            line, literal = line[0], line[1]
        if not isinstance(line, bytes):
            continue
        m = re.match(rb'\s*\((?P<flags>[^)]*)\)\s+(?P<delim>"(?:[^"\\]|\\.)*"|NIL)\s*(?P<name>.*)$', line, re.S)
        if not m:
            continue
        flags = {f.lower() for f in m.group("flags").decode("ascii", "replace").split()}
        delim = m.group("delim").decode("ascii", "replace")
        delim = "" if delim == "NIL" else delim[1:-1].replace('\\"', '"').replace("\\\\", "\\")
        raw = literal if literal is not None else m.group("name").strip()
        name = raw.decode("utf-8", "replace")
        if literal is None and len(name) >= 2 and name[0] == name[-1] == '"':
            name = re.sub(r"\\(.)", r"\1", name[1:-1])
        if name:
            folders.append((flags, delim, name))
    return folders


def find_sent_folder(imap, preferred=""):
    """Tên thư mục Đã gửi của hộp thư: theo cờ \\Sent máy chủ đánh dấu, không có thì theo tên quen thuộc."""
    if preferred:
        return preferred
    typ, data = imap.list()
    folders = [f for f in parse_imap_list(data) if "\\noselect" not in f[0] and "\\nonexistent" not in f[0]]
    for flags, _delim, name in folders:
        if "\\sent" in flags:
            return name
    for wanted in SENT_FOLDER_NAMES:
        for _flags, delim, name in folders:
            if (name.split(delim)[-1] if delim else name).lower() == wanted:
                return name
    raise MailerError("Không tìm thấy thư mục Đã gửi trong hộp thư. "
                      "Ghi tên thư mục vào dòng SENT_FOLDER= trong file .env cạnh chương trình.")


def append_sent(imap, folder, msg):
    data = msg.as_bytes(policy=msg.policy.clone(linesep="\r\n"))
    mailbox = '"%s"' % folder.replace("\\", "\\\\").replace('"', '\\"')
    typ, resp = imap.append(mailbox, "\\Seen", imaplib.Time2Internaldate(time.time()), data)
    if typ != "OK":
        reason = _decode(resp[0]) if resp else typ
        if "quota" in reason.lower():
            reason = "hộp thư đã đầy (%s)" % reason
        raise MailerError("Hộp thư không nhận bản lưu vào «%s»: %s" % (folder, reason))


class SentSaver:
    """Chép mail đã gửi vào thư mục Đã gửi. Lỗi ở đây không làm hỏng việc gửi: gặp lỗi thì tự tắt
    cho hết lượt (để không bắt mỗi mail chờ một máy chủ đang hỏng) và giữ lại lý do."""

    def __init__(self, cfg):
        self.cfg = cfg
        self.enabled = save_sent_enabled(cfg)
        self.imap, self.folder = None, None
        self.saved, self.error = 0, ""

    def save(self, msg):
        """Trả về True nếu đã lưu được."""
        if not self.enabled:
            return False
        for attempt in (1, 2):
            try:
                if self.imap is None:
                    self.imap = open_imap(self.cfg)
                    self.folder = find_sent_folder(self.imap, (self.cfg.get("SENT_FOLDER") or "").strip())
                append_sent(self.imap, self.folder, msg)
                self.saved += 1
                return True
            except Exception as exc:
                self.close()
                self.error = explain(exc)
                if isinstance(exc, MailerError):       # sai mật khẩu, không có thư mục, hộp thư đầy…
                    break                              # thử lại cũng vậy; lỗi đường truyền thì nối lại 1 lần
        self.enabled = False
        return False

    def close(self):
        if self.imap is not None:
            close_imap(self.imap)
            self.imap = None


def send_one(cfg, smtp, msg):
    """Gửi 1 mail; tự kết nối lại nếu máy chủ đã ngắt. Trả về (smtp, refused)."""
    try:
        return smtp, smtp.send_message(msg)
    except smtplib.SMTPServerDisconnected:
        smtp = open_smtp(cfg)
        return smtp, smtp.send_message(msg)


class SendJob(threading.Thread):
    """Luồng gửi mail; báo tiến trình về giao diện qua hàm emit(event, payload)."""

    def __init__(self, cfg, tpl, rows, delay_sec, dry_run, sent_log, emit):
        super().__init__(daemon=True)
        self.cfg, self.tpl, self.rows = cfg, tpl, rows
        self.delay_sec, self.dry_run = delay_sec, dry_run
        self.sent_log, self.emit = sent_log, emit
        self.stop_event = threading.Event()
        self.sent = self.failed = 0

    def stop(self):
        self.stop_event.set()

    def log(self, level, text):
        self.emit("log", {"level": level, "text": text, "at": time.time()})

    def progress(self, current=None, next_at=None):
        self.emit("progress", {"sent": self.sent, "failed": self.failed,
                               "current": current, "next_at": next_at})

    def row(self, row, status, note=""):
        self.emit("row", {"id": row["id"], "status": status, "note": note, "at": time.time()})

    def run(self):
        smtp = None
        saver = SentSaver(self.cfg)
        save_wanted = saver.enabled and not self.dry_run
        aborted, message = False, ""
        total = len(self.rows)
        try:
            if not self.dry_run:
                smtp = open_smtp(self.cfg)
                self.log("info", "Đã đăng nhập máy chủ mail thành công.")
            streak = 0
            for i, row in enumerate(self.rows):
                if self.stop_event.is_set():
                    break
                tag = "[%d/%d]" % (i + 1, total)
                who = "%s <%s>" % (row["company"], row["email"])
                if row.get("cc"):
                    who += " (CC: %s)" % ", ".join(row["cc"])
                self.row(row, "sending")
                self.progress(current=row["id"])
                try:
                    msg = build_message(self.cfg, self.tpl, row)
                    if self.dry_run:
                        time.sleep(0.6)
                        self.row(row, "tested", "Chạy thử — chưa gửi thật")
                        self.log("ok", "%s (chạy thử) %s" % (tag, who))
                    else:
                        smtp, refused = send_one(self.cfg, smtp, msg)
                        note = ""
                        if refused:
                            note = "Bị từ chối một phần: " + ", ".join(refused)
                        was_enabled = saver.enabled
                        saved = saver.save(msg)
                        self.sent_log[row["key"]] = {
                            "status": "sent", "at": time.time(), "company": row["company"],
                            "messageId": msg["Message-ID"], "savedToSent": saved}
                        write_json(LOG_FILE, self.sent_log)
                        self.row(row, "sent", note)
                        self.log("ok", "%s Đã gửi %s" % (tag, who))
                        if saved and saver.saved == 1:
                            self.log("info", "Mail đã gửi được lưu vào thư mục «%s» của hộp thư." % saver.folder)
                        elif was_enabled and not saved:
                            self.log("error", "Không lưu được vào thư mục Đã gửi: %s Việc gửi vẫn tiếp tục, "
                                              "nhưng từ mail này trở đi lượt này không lưu bản sao." % saver.error)
                    self.sent += 1
                    streak = 0
                except Exception as exc:  # lỗi của riêng người nhận này
                    reason = explain(exc)
                    if not self.dry_run:
                        self.sent_log[row["key"]] = {
                            "status": "failed", "at": time.time(), "company": row["company"],
                            "error": reason}
                        write_json(LOG_FILE, self.sent_log)
                    self.row(row, "failed", reason)
                    self.log("error", "%s LỖI %s — %s" % (tag, who, reason))
                    self.failed += 1
                    streak += 1
                    if is_auth_error(exc) or streak >= 5:
                        aborted = True
                        message = reason if is_auth_error(exc) else (
                            "Tự dừng vì 5 mail liên tiếp bị lỗi — kiểm tra máy chủ mail trước khi gửi tiếp.")
                        break
                if i < total - 1 and not self.stop_event.is_set():
                    pause = 0.3 if self.dry_run else self.delay_sec * random.uniform(0.8, 1.2)
                    self.progress(next_at=time.time() + pause)
                    self.stop_event.wait(pause)
        except Exception as exc:  # không đăng nhập / không kết nối được
            aborted, message = True, explain(exc)
        finally:
            if smtp is not None:
                close_smtp(smtp)
            saver.close()

        if save_wanted and self.sent:
            self.log("info" if saver.saved == self.sent else "error",
                     "Đã lưu %d/%d mail vào thư mục Đã gửi." % (saver.saved, self.sent))
        state = "error" if aborted else ("stopped" if self.stop_event.is_set() else "done")
        label = {"error": "Dừng vì lỗi", "stopped": "Đã dừng theo yêu cầu", "done": "Hoàn tất"}[state]
        self.log("error" if aborted else "info", "%s: %d thành công, %d lỗi, trên tổng %d.%s" % (
            label, self.sent, self.failed, total, (" " + message) if message else ""))
        self.emit("done", {"state": state, "message": message, "sent": self.sent,
                           "failed": self.failed, "at": time.time()})


# ====================================================================== cập nhật

def parse_version(text):
    numbers = re.findall(r"\d+", str(text))
    return tuple(int(n) for n in numbers[:4]) or (0,)


def fetch_latest_release(api_url=None):
    """Hỏi GitHub bản phát hành mới nhất. Trả về dict version/notes/url/size/sha256."""
    if not (api_url or UPDATE_REPO):
        raise MailerError("Bản này chưa được khai báo nơi tải cập nhật.")
    url = api_url or "https://api.github.com/repos/%s/releases/latest" % UPDATE_REPO
    request = urllib.request.Request(url, headers={
        "Accept": "application/vnd.github+json", "User-Agent": "TrustMailer-Updater"})
    try:
        with urllib.request.urlopen(request, timeout=20) as res:
            data = json.loads(res.read().decode("utf-8"))
    except urllib.error.HTTPError as exc:
        if exc.code == 404:
            raise MailerError("Chưa có bản phát hành nào để cập nhật.")
        if exc.code in (403, 429):
            raise MailerError("GitHub tạm giới hạn số lần kiểm tra — thử lại sau ít phút.")
        raise MailerError("GitHub trả lời lỗi %d khi kiểm tra bản mới." % exc.code)
    except (urllib.error.URLError, OSError, ValueError):
        raise MailerError("Không kết nối được GitHub để kiểm tra bản mới.")
    asset = next((a for a in data.get("assets", []) if a.get("name") == UPDATE_ASSET), None)
    if not asset:
        raise MailerError("Bản phát hành mới nhất chưa có file %s." % UPDATE_ASSET)
    download_url = str(asset.get("browser_download_url", ""))
    if not api_url and not download_url.startswith("https://github.com/"):
        raise MailerError("Đường dẫn tải bản mới không hợp lệ.")
    digest = str(asset.get("digest") or "")
    return {
        "version": str(data.get("tag_name", "")).lstrip("vV"),
        "notes": str(data.get("body") or "").strip(),
        "url": download_url,
        "size": int(asset.get("size") or 0),
        "sha256": digest[7:].lower() if digest.startswith("sha256:") else "",
    }


def download_update(info, dest, on_progress=None):
    """Tải file bản mới về `dest`, đối chiếu kích thước và mã SHA-256 do GitHub công bố."""
    dest = Path(dest)
    request = urllib.request.Request(info["url"], headers={
        "Accept": "application/octet-stream", "User-Agent": "TrustMailer-Updater"})
    sha, done, last = hashlib.sha256(), 0, -1
    try:
        with urllib.request.urlopen(request, timeout=30) as res, open(dest, "wb") as out:
            while True:
                chunk = res.read(65536)
                if not chunk:
                    break
                out.write(chunk)
                sha.update(chunk)
                done += len(chunk)
                percent = min(100, done * 100 // info["size"]) if info["size"] else 0
                if on_progress and percent != last:
                    last = percent
                    on_progress(percent)
    except PermissionError:
        raise MailerError("Không ghi được vào thư mục chứa chương trình — hãy chuyển file .exe "
                          "sang thư mục khác (ví dụ Documents) rồi cập nhật lại.")
    except (urllib.error.URLError, OSError):
        _remove_quietly(dest)
        raise MailerError("Tải bản mới thất bại — kiểm tra mạng rồi thử lại.")
    with open(dest, "rb") as f:
        is_exe = f.read(2) == b"MZ"
    size_ok = not info["size"] or done == info["size"]
    hash_ok = not info["sha256"] or sha.hexdigest() == info["sha256"]
    if not (is_exe and size_ok and hash_ok):
        _remove_quietly(dest)
        raise MailerError("File tải về không khớp với bản phát hành — thử cập nhật lại.")
    return dest


def _remove_quietly(path):
    try:
        Path(path).unlink()
    except OSError:
        pass


def update_paths(exe=None):
    exe = Path(exe or sys.executable)
    return exe, exe.with_name(exe.stem + ".new"), exe.with_name(exe.stem + ".old" + exe.suffix)


def apply_update(new_path, extra_args=(), exe=None, launch=True):
    """Đổi tên file đang chạy thành *.old, đưa bản mới vào chỗ cũ rồi mở bản mới.

    Windows không cho ghi đè file .exe đang chạy nhưng cho đổi tên, nên làm theo cách này.
    """
    exe, _new, old = update_paths(exe)
    try:
        _remove_quietly(old)
        os.replace(exe, old)
        try:
            os.replace(new_path, exe)
        except OSError:
            os.replace(old, exe)
            raise
    except OSError:
        raise MailerError("Không thay được file chương trình — hãy đóng các cửa sổ Trust Mailer khác, "
                          "hoặc chuyển file .exe sang thư mục khác (ví dụ Documents).")
    if not launch:
        return None
    # Báo cho bộ khởi động PyInstaller coi đây là một lần chạy mới, không kế thừa bản cũ.
    env = dict(os.environ, PYINSTALLER_RESET_ENVIRONMENT="1")
    flags = 0
    if sys.platform == "win32":
        flags = subprocess.DETACHED_PROCESS | subprocess.CREATE_NEW_PROCESS_GROUP
    return subprocess.Popen([str(exe)] + list(extra_args), env=env, cwd=str(exe.parent),
                            close_fds=True, creationflags=flags)


# ====================================================================== giao diện

import tkinter as tk  # noqa: E402
from tkinter import font as tkfont  # noqa: E402
from tkinter import colorchooser, filedialog, messagebox, ttk  # noqa: E402

NAVY, NAVY_DEEP, RED = "#0b2f6b", "#082250", "#d4202c"
INK, MUTED, BG, LINE = "#152033", "#5d6b82", "#f3f5f9", "#c9d2df"
ROW_COLORS = {
    "pending": {"foreground": "#47546a"},
    "sending": {"foreground": "#0b4ea2", "background": "#dbe9ff"},
    "sent": {"foreground": "#16794a"},
    "tested": {"foreground": "#5b3fa8"},
    "failed": {"foreground": "#b3261e", "background": "#fdeceb"},
    "invalid": {"foreground": "#8a5a00"},
    "duplicate": {"foreground": "#8a5a00"},
}


def clock(ts):
    return time.strftime("%H:%M:%S", time.localtime(ts))


def primary_button_down():
    """Nút chuột chính có đang thật sự được giữ không. Chỉ biết chắc trên Windows; nơi khác coi như có."""
    if sys.platform != "win32":
        return True
    try:
        user32 = ctypes.windll.user32
        key = 0x02 if user32.GetSystemMetrics(23) else 0x01     # người dùng đổi nút trái/phải
        return bool(user32.GetAsyncKeyState(key) & 0x8000)
    except Exception:
        return True


class EditorImage(tk.Canvas):
    """Một ảnh nằm trong ô soạn: bấm để chọn, kéo các nút vuông để đổi kích thước (giữ tỉ lệ).

    Bề rộng được tính theo điểm ảnh trong mail (tối đa 650); ô soạn vẽ theo tỉ lệ
    app.editor_scale để ảnh rộng 650px vừa khít bề ngang ô soạn.
    """

    GRIP = 4        # nửa cạnh của nút kéo
    CURSORS = {"nw": "top_left_corner", "se": "bottom_right_corner", "ne": "top_right_corner",
               "sw": "bottom_left_corner", "n": "sb_v_double_arrow", "s": "sb_v_double_arrow",
               "e": "sb_h_double_arrow", "w": "sb_h_double_arrow"}

    def __init__(self, app, ref, width=None):
        super().__init__(app.body_text, highlightthickness=0, bd=0, bg="#ffffff", takefocus=False,
                         cursor="arrow")
        self.app, self.ref, self.path = app, ref, resolve_image(ref)
        natural_w, natural_h = image_size(self.path)
        self.natural = (natural_w or 300, natural_h or 120)
        self.custom_width = clamp_width(width) if width else None     # None = cỡ gốc
        self.selected = False
        self.drag = None            # (nút đang kéo, x gốc, y gốc, bề rộng lúc bắt đầu)
        self.preview_width = None   # bề rộng (trong mail) đang hiện khi kéo
        self.size = (0, 0)
        self.photo = None
        self._pil = None            # ảnh nền của Pillow để vẽ lại nhanh khi kéo; False nếu không có
        self.bind("<Button-1>", self._press)
        self.bind("<B1-Motion>", self._motion)
        self.bind("<ButtonRelease-1>", self._release)
        self.bind("<Motion>", self._hover)
        self.bind("<Delete>", lambda _e: self.remove())
        self.bind("<BackSpace>", lambda _e: self.remove())
        self.bind("<Escape>", lambda _e: app.select_image(None))
        for sequence in ("<Button-2>", "<Button-3>", "<Control-Button-1>"):
            self.bind(sequence, self._menu)
        for sequence in ("<MouseWheel>", "<TouchpadScroll>"):       # cuộn chuột trên ảnh vẫn cuộn ô soạn
            try:
                self.bind(sequence, lambda e, s=sequence: self._forward_scroll(s, e))
            except tk.TclError:
                pass
        self.render()

    # ---- kích thước
    @property
    def mail_width(self):
        return self.custom_width or clamp_width(self.natural[0])

    def display_size(self, mail_width):
        width = max(6, round(mail_width * self.app.editor_scale))
        return width, max(4, round(width * self.natural[1] / self.natural[0]))

    def set_width(self, mail_width):
        """Đặt bề rộng trong mail (None = về cỡ gốc) rồi vẽ lại và lưu."""
        self.custom_width = clamp_width(mail_width) if mail_width else None
        self.preview_width = None
        self.render()
        self.app._queue_save()

    def remove(self):
        self.app.body_text.delete(str(self))        # xoá khỏi ô soạn cũng huỷ luôn ô ảnh này
        self.app._queue_save()
        return "break"

    # ---- vẽ
    def _make_photo(self, width, height, fast=False):
        if self._pil is None:
            self._pil = False
            if image_engine() == "pillow":
                try:
                    from PIL import Image, ImageOps
                    with Image.open(self.path) as im:
                        im = ImageOps.exif_transpose(im)
                        im.thumbnail((MAIL_IMAGE_WIDTH, MAIL_IMAGE_WIDTH * 4))
                        self._pil = im.convert("RGBA" if "A" in im.getbands() or im.mode == "P" else "RGB")
                except Exception:
                    self._pil = False
        if self._pil:
            from PIL import Image
            scaled = self._pil.resize((width, height), Image.BILINEAR if fast else Image.LANCZOS)
            out = io.BytesIO()
            scaled.save(out, "PNG", compress_level=1)
            return tk.PhotoImage(master=self, data=base64.b64encode(out.getvalue()))
        if fast:
            return None             # không có Pillow: khi đang kéo chỉ vẽ khung, thả ra mới vẽ lại ảnh
        png = thumbnail_png(self.path, width, exact=True)
        if png:
            return tk.PhotoImage(master=self, data=base64.b64encode(png))
        if self.path.suffix.lower() in (".png", ".gif"):     # không có công cụ đổi cỡ: vẽ gần đúng
            try:
                photo = tk.PhotoImage(master=self, file=str(self.path))
                factor = max(1, round(photo.width() / width))
                return photo.subsample(factor) if factor > 1 else photo
            except tk.TclError:
                pass
        return None

    def render(self):
        self._show(self.mail_width)

    def _show(self, mail_width, fast=False):
        width, height = self.display_size(mail_width)
        photo = self._make_photo(width, height, fast)
        if photo is not None or not fast:
            self.photo = photo
            self.delete("picture")
            if photo is None:
                self.create_rectangle(0, 0, width, height, fill="#c9d2df", outline="", tags="picture")
            else:
                self.create_image(0, 0, image=photo, anchor="nw", tags="picture")
        self.size = (width, height)
        self.configure(width=width, height=height)
        self._draw_selection(mail_width if fast else None)

    def _grips(self):
        width, height = self.size
        g = self.GRIP
        xs = {"w": g, "": width // 2, "e": width - 1 - g}
        ys = {"n": g, "": height // 2, "s": height - 1 - g}
        grips = {v + h: (xs[h], ys[v]) for v in ys for h in xs if v + h}
        room = g * 6                # ảnh quá nhỏ thì bớt nút cho khỏi chồng lên nhau
        if min(width, height) < room:
            return {"se": grips["se"]}
        return {name: at for name, at in grips.items()      # nút giữa cạnh chỉ hiện khi cạnh đủ dài
                if len(name) == 2 or (width if name in "ns" else height) >= room * 2}

    def _draw_selection(self, label_width=None):
        self.delete("selection")
        if not self.selected:
            return
        width, height = self.size
        g = self.GRIP
        self.create_rectangle(0, 0, width - 1, height - 1, outline="#ffffff", tags="selection")
        self.create_rectangle(0, 0, width - 1, height - 1, outline="#444b57", dash=(3, 3), tags="selection")
        for x, y in self._grips().values():
            self.create_rectangle(x - g, y - g, x + g, y + g, fill="#6b7280", outline="#ffffff",
                                  tags="selection")
        if label_width:
            text = self.create_text(g * 2 + 6, g * 2 + 4, anchor="nw", text="%d px" % label_width,
                                    fill="#ffffff", font=self.app.font_small, tags="selection")
            box = self.create_rectangle(self.bbox(text), fill="#152033", outline="#152033", tags="selection")
            self.tag_lower(box, text)

    def set_selected(self, selected):
        if selected != self.selected:
            self.selected = selected
            self._draw_selection()

    # ---- chuột
    def _grip_at(self, x, y):
        if not self.selected:
            return None
        reach = self.GRIP + 3
        near = [(max(abs(x - gx), abs(y - gy)), name) for name, (gx, gy) in self._grips().items()
                if abs(x - gx) <= reach and abs(y - gy) <= reach]
        return min(near)[1] if near else None

    def _hover(self, event):
        if self.drag:
            return
        try:
            self.configure(cursor=self.CURSORS.get(self._grip_at(event.x, event.y), "arrow"))
        except tk.TclError:
            self.configure(cursor="arrow")

    def _press(self, event):
        grip = self._grip_at(event.x, event.y)
        text = self.app.body_text
        self.app.stop_autoscroll()
        text.tag_remove("sel", "1.0", "end")        # chọn ảnh thì bỏ vùng chữ đang bôi đen
        try:
            text.mark_set("insert", str(self))
        except tk.TclError:
            pass
        self.app.select_image(self)
        self.focus_set()
        if grip:
            self.drag = (grip, event.x_root, event.y_root, self.size[0])
        return "break"

    def _motion(self, event):
        if not self.drag:
            return "break"
        grip, x0, y0, start_width = self.drag
        dx, dy = event.x_root - x0, event.y_root - y0
        aspect = self.natural[0] / self.natural[1]
        if "e" in grip:
            delta = dx
        elif "w" in grip:
            delta = -dx
        elif grip == "s":
            delta = dy * aspect
        else:
            delta = -dy * aspect
        width = clamp_width((start_width + delta) / self.app.editor_scale)
        if width != self.preview_width:
            self.preview_width = width
            self._show(width, fast=True)
        return "break"

    def _release(self, _event):
        if self.drag:
            self.drag = None
            if self.preview_width:
                self.set_width(self.preview_width)
        return "break"

    def _menu(self, event):
        self.app.select_image(self)
        menu = tk.Menu(self, tearoff=0)
        menu.add_command(label="Về cỡ gốc (%d px)" % clamp_width(self.natural[0]),
                         command=lambda: self.set_width(None))
        menu.add_command(label="Rộng hết khung mail (%d px)" % MAIL_IMAGE_WIDTH,
                         command=lambda: self.set_width(MAIL_IMAGE_WIDTH))
        menu.add_separator()
        menu.add_command(label="Xoá ảnh", command=self.remove)
        menu.tk_popup(event.x_root, event.y_root)
        return "break"

    def _forward_scroll(self, sequence, event):
        try:
            self.app.body_text.event_generate(sequence, delta=event.delta)
        except tk.TclError:
            pass
        return "break"


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Trust Mailer %s" % APP_VERSION)
        width = min(1280, self.winfo_screenwidth() - 60)
        height = min(840, self.winfo_screenheight() - 120)
        self.geometry("%dx%d" % (width, height))
        self.minsize(min(1000, width), min(700, height))
        self.configure(bg=BG)

        self.cfg = load_config()
        self.sent_log = read_json(LOG_FILE, {})
        self.template = load_template()
        purge_image_variants()
        self.rows = []
        self.job = None            # SendJob đang chạy
        self.job_info = None       # số liệu hiển thị của lượt gần nhất
        self.events = queue.Queue()
        self.busy = 0              # số tác vụ nền (tải sheet, kiểm tra, gửi thử)
        self.save_after = None
        self.updating = False      # đang tải bản mới
        self.editor_scale = 0.75   # tỉ lệ vẽ ảnh trong ô soạn so với khung mail 650px
        self.scale_after = None

        self._style()
        self._build()
        self._fill_template(self.template)
        self._render_config()
        self._render_job()
        self.protocol("WM_DELETE_WINDOW", self.on_close)
        self.after(100, self._poll)
        self.after(500, self._tick)
        self.after(200, lambda: self.reload_rows(silent=True))

    # ------------------------------------------------------------ dựng giao diện
    def _style(self):
        size = 13 if sys.platform == "darwin" else 10
        for name in ("TkDefaultFont", "TkTextFont", "TkMenuFont", "TkHeadingFont"):
            tkfont.nametofont(name).configure(size=size)
        tkfont.nametofont("TkFixedFont").configure(size=size - 1)
        base = tkfont.nametofont("TkDefaultFont")
        self.font_bold = base.copy()
        self.font_bold.configure(weight="bold")
        self.font_title = base.copy()
        self.font_title.configure(weight="bold", size=size + 5)
        self.font_small = base.copy()
        self.font_small.configure(size=size - 1)

        s = ttk.Style(self)
        s.theme_use("clam")
        s.configure(".", background=BG, foreground=INK, bordercolor=LINE, lightcolor=BG, darkcolor=BG)
        s.configure("TLabelframe", background=BG, bordercolor=LINE, padding=12)
        s.configure("TLabelframe.Label", background=BG, foreground=NAVY, font=self.font_bold)
        s.configure("Hint.TLabel", foreground=MUTED, font=self.font_small)
        s.configure("Bold.TLabel", font=self.font_bold)
        s.configure("Notice.TLabel", foreground="#b3261e", font=self.font_small)
        s.configure("TEntry", fieldbackground="#ffffff", padding=5)
        s.configure("TSpinbox", fieldbackground="#ffffff", padding=5, arrowsize=14)
        s.configure("TButton", padding=(12, 6), background="#ffffff")
        s.configure("Tool.TButton", padding=(8, 4), width=0)      # rộng vừa đủ chữ
        s.configure("Arrow.Tool.TButton", padding=(3, 4), width=0)
        s.map("TButton", background=[("disabled", "#eceff4"), ("active", "#e9eef6")],
              foreground=[("disabled", "#9aa3b2")])
        for name, color, hover in (("Primary", NAVY, NAVY_DEEP), ("Danger", RED, "#b51a25")):
            s.configure(name + ".TButton", background=color, foreground="#ffffff",
                        font=self.font_bold, padding=(20, 8), bordercolor=color)
            s.map(name + ".TButton",
                  background=[("disabled", "#aab4c6"), ("active", hover)],
                  foreground=[("disabled", "#eef1f6")])
        s.configure("Accent.TButton", background="#ffc24a", foreground="#3a2a00", font=self.font_bold,
                    bordercolor="#ffc24a")
        s.map("Accent.TButton", background=[("disabled", "#d8c9a3"), ("active", "#ffd47a")],
              foreground=[("disabled", "#6b5d3a")])
        s.configure("TCheckbutton", background=BG)
        s.map("TCheckbutton", background=[("active", BG)])
        s.configure("Treeview", background="#ffffff", fieldbackground="#ffffff", rowheight=size * 2 + 2,
                    bordercolor=LINE)
        s.configure("Treeview.Heading", background="#e9edf4", foreground=MUTED, font=self.font_small,
                    padding=(6, 5))
        s.configure("green.Horizontal.TProgressbar", troughcolor="#e1e6ef", background="#16794a",
                    bordercolor="#e1e6ef", lightcolor="#16794a", darkcolor="#16794a")
        s.configure("violet.Horizontal.TProgressbar", troughcolor="#e1e6ef", background="#5b3fa8",
                    bordercolor="#e1e6ef", lightcolor="#5b3fa8", darkcolor="#5b3fa8")

    def _build(self):
        # ----- thanh tiêu đề
        head = tk.Frame(self, bg=NAVY)
        head.pack(fill="x")
        tk.Label(head, text="Trust Mailer", bg=NAVY, fg="#ffffff", font=self.font_title).pack(
            side="left", padx=(18, 14), pady=10)
        self.verify_btn = ttk.Button(head, text="Kiểm tra kết nối", command=self.verify_smtp)
        self.verify_btn.pack(side="right", padx=(6, 18))
        ttk.Button(head, text="Cài đặt", command=self.open_settings).pack(side="right", padx=6)
        self.update_btn = ttk.Button(head, text="Cập nhật", command=self.check_update)
        self.update_btn.pack(side="right", padx=6)
        self.smtp_label = tk.Label(head, bg=NAVY, font=self.font_bold)
        self.smtp_label.pack(side="right", padx=10)
        # Đóng gói sau cùng để khi cửa sổ hẹp thì dòng này bị cắt bớt, không phải các nút.
        self.from_label = tk.Label(head, bg=NAVY, fg="#cfd9ec", font=self.font_small, anchor="w")
        self.from_label.pack(side="left", fill="x", expand=True)

        body = ttk.Frame(self, padding=14)
        body.pack(fill="both", expand=True)
        body.columnconfigure(0, weight=5, uniform="col")
        body.columnconfigure(1, weight=6, uniform="col")
        body.rowconfigure(0, weight=1)

        # ----- cột trái: nội dung
        left = ttk.Labelframe(body, text="1 · Nội dung mail")
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 7))
        left.columnconfigure(0, weight=1)
        left.rowconfigure(3, weight=1)

        ttk.Label(left, text="Tiêu đề", style="Bold.TLabel").grid(row=0, column=0, sticky="w")
        self.subject_var = tk.StringVar()
        self.subject_var.trace_add("write", lambda *_: self._queue_save())
        ttk.Entry(left, textvariable=self.subject_var).grid(row=1, column=0, sticky="ew", pady=(4, 10))

        ttk.Label(left, text="Nội dung", style="Bold.TLabel").grid(row=2, column=0, sticky="w")

        # Trình soạn thảo: thanh công cụ + ô soạn có định dạng và ảnh chèn tại chỗ.
        editor = ttk.Frame(left)
        editor.grid(row=3, column=0, sticky="nsew", pady=(4, 6))
        editor.columnconfigure(0, weight=1)
        editor.rowconfigure(1, weight=1)

        base_font = tkfont.nametofont("TkTextFont")
        self.editor_fonts = {"b": base_font.copy(), "i": base_font.copy(), "bi": base_font.copy(),
                             "u": base_font.copy()}
        self.editor_fonts["b"].configure(weight="bold")
        self.editor_fonts["i"].configure(slant="italic")
        self.editor_fonts["bi"].configure(weight="bold", slant="italic")
        self.editor_fonts["u"].configure(underline=True)

        # Thanh công cụ gồm 2 nhóm: định dạng chữ và chèn. Khi cửa sổ hẹp, nhóm chèn tự xuống dòng dưới.
        toolbar = ttk.Frame(editor)
        toolbar.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 4))
        tools = ttk.Frame(toolbar)
        tools.grid(row=0, column=0, sticky="w")
        inserts = ttk.Frame(toolbar)
        self.toolbar, self.tool_groups, self.toolbar_rows = toolbar, (tools, inserts), 0
        toolbar.bind("<Configure>", self._layout_toolbar)
        for label, flag in (("B", "b"), ("I", "i"), ("U", "u")):
            style = "Tool%s.TButton" % flag.upper()
            ttk.Style(self).configure(style, font=self.editor_fonts[flag], padding=(4, 4))
            ttk.Button(tools, text=label, width=2, style=style, takefocus=False,
                       command=lambda f=flag: self.toggle_format(f)).pack(side="left", padx=(0, 4))
        # Màu chữ: nút «A» tô bằng màu đang chọn (vạch màu dưới chữ A), nút «▾» mở bảng màu.
        self.text_color = TEXT_COLORS[0][1]
        self.color_swatch = tk.PhotoImage(master=self, width=18, height=4)
        self.color_swatch.put(self.text_color, to=(0, 0, 18, 4))
        ttk.Style(self).configure("ToolColor.TButton", font=self.editor_fonts["b"], padding=(4, 1))
        self.color_btn = ttk.Button(tools, text="A", image=self.color_swatch, compound="bottom", width=2,
                                    style="ToolColor.TButton", takefocus=False,
                                    command=lambda: self.set_color(self.text_color))
        self.color_btn.pack(side="left")
        self.color_menu = tk.Menu(self, tearoff=0)
        self.menu_swatches = []
        for name, color in TEXT_COLORS:
            swatch = tk.PhotoImage(master=self, width=16, height=16)
            swatch.put(color, to=(0, 0, 16, 16))
            self.menu_swatches.append(swatch)
            self.color_menu.add_command(label="  " + name, image=swatch, compound="left",
                                        command=lambda c=color: self.set_color(c, self.color_span))
        self.color_menu.add_separator()
        self.color_menu.add_command(label="Màu khác…", command=self.pick_color)
        self.color_menu.add_command(label="Bỏ màu (về màu đen)",
                                    command=lambda: self.set_color(None, self.color_span))
        self.color_span = None      # vùng chữ đang bôi đen lúc mở bảng màu
        self.color_menu_btn = ttk.Button(tools, text="▾", takefocus=False, style="Arrow.Tool.TButton",
                                         command=self.open_color_menu)
        self.color_menu_btn.pack(side="left", padx=(1, 0))
        ttk.Button(inserts, text="Chèn ảnh…", takefocus=False, style="Tool.TButton",
                   command=self.insert_image).pack(side="left", padx=(0, 4))
        ttk.Button(inserts, text="Chèn {{Company}}", takefocus=False, style="Tool.TButton",
                   command=self.insert_company).pack(side="left")
        self._layout_toolbar()

        self.body_text = tk.Text(editor, wrap="word", undo=True, height=8, width=20, bg="#ffffff", fg=INK,
                                 insertbackground=INK, relief="solid", bd=1, highlightthickness=0,
                                 padx=8, pady=8, spacing1=1, spacing3=1, font=base_font,
                                 selectbackground="#bcd4f6", selectforeground=INK,
                                 inactiveselectbackground="#d6e3f7")
        self.body_text.grid(row=1, column=0, sticky="nsew")
        scroll = ttk.Scrollbar(editor, command=self.body_text.yview)
        scroll.grid(row=1, column=1, sticky="ns")
        self.body_text.configure(yscrollcommand=scroll.set)
        self.body_text.tag_configure("b", font=self.editor_fonts["b"])
        self.body_text.tag_configure("i", font=self.editor_fonts["i"])
        self.body_text.tag_configure("bi", font=self.editor_fonts["bi"])   # chỗ vừa đậm vừa nghiêng
        self.body_text.tag_configure("u", underline=True)
        self.body_text.tag_raise("bi")
        self.body_text.tag_raise("sel")
        self.body_text.bind("<<Modified>>", self._on_body_modified)
        try:
            self.body_text.tag_configure("sel", foreground="")     # bôi đen vẫn thấy màu chữ đã tô
        except tk.TclError:
            pass
        self.mouse_down = False     # đang giữ chuột để bôi đen trong ô soạn
        self.scan_after = None      # hẹn giờ của vòng tự cuộn khi kéo quá mép
        self.scan_xy = (0, 0)
        self.body_text.bind("<ButtonPress-1>", self._text_press, add="+")
        self.body_text.bind("<ButtonRelease-1>", self._text_release, add="+")
        self.body_text.bind("<B1-Motion>", self._text_drag, add="+")
        self.body_text.bind("<B1-Leave>", self._text_drag_leave)
        self.body_text.bind("<B1-Enter>", lambda _e: self.stop_autoscroll(), add="+")
        self.body_text.bind("<Configure>", self._on_editor_resize, add="+")
        modifier = "Command" if sys.platform == "darwin" else "Control"
        for key, flag in (("b", "b"), ("i", "i"), ("u", "u")):
            self.body_text.bind("<%s-%s>" % (modifier, key), lambda _e, f=flag: self.toggle_format(f) or "break")
        self.editor_images = {}     # tên ô ảnh trong ô soạn -> EditorImage

        self.hint_label = ttk.Label(left, style="Hint.TLabel", wraplength=480, justify="left", text=(
            "{{Company}} được thay bằng tên công ty của từng dòng. Bôi đen chữ rồi bấm B / I / U để định dạng, "
            "A để tô màu (▾ chọn màu khác). Bấm vào ảnh rồi kéo các nút vuông để đổi kích thước; "
            "chuột phải vào ảnh để về cỡ gốc hoặc xoá."
        ))
        self.hint_label.grid(row=4, column=0, sticky="w")
        left.bind("<Configure>", lambda e: self.hint_label.configure(wraplength=max(220, e.width - 34)), add="+")
        self.images_label = ttk.Label(left, style="Hint.TLabel")
        self.images_label.grid(row=5, column=0, sticky="w", pady=(2, 0))

        actions = ttk.Frame(left)
        actions.grid(row=6, column=0, sticky="ew", pady=(10, 0))
        ttk.Button(actions, text="Xem trước mail", command=self.preview).pack(side="left")
        ttk.Button(actions, text="Khôi phục nội dung mẫu", command=self.reset_template).pack(
            side="left", padx=8)

        ttk.Label(left, text="Gửi thử 1 mail tới địa chỉ của bạn", style="Bold.TLabel").grid(
            row=7, column=0, sticky="w", pady=(14, 4))
        test = ttk.Frame(left)
        test.grid(row=8, column=0, sticky="ew")
        test.columnconfigure(0, weight=1)
        self.test_var = tk.StringVar()
        ttk.Entry(test, textvariable=self.test_var).grid(row=0, column=0, sticky="ew")
        self.test_btn = ttk.Button(test, text="Gửi thử", command=self.send_test)
        self.test_btn.grid(row=0, column=1, padx=(8, 0))

        # ----- cột phải
        right = ttk.Frame(body)
        right.grid(row=0, column=1, sticky="nsew", padx=(7, 0))
        right.columnconfigure(0, weight=1)
        right.rowconfigure(0, weight=3)
        right.rowconfigure(1, weight=2)

        lst = ttk.Labelframe(right, text="2 · Danh sách người nhận")
        lst.grid(row=0, column=0, sticky="nsew", pady=(0, 10))
        lst.columnconfigure(0, weight=1)
        lst.rowconfigure(1, weight=1)

        top = ttk.Frame(lst)
        top.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 8))
        self.counts_label = ttk.Label(top, style="Bold.TLabel")
        self.counts_label.pack(side="left")
        self.reload_btn = ttk.Button(top, text="Tải lại từ Sheet", command=self.reload_rows)
        self.reload_btn.pack(side="right")
        ttk.Button(top, text="Mở Google Sheet", command=self.open_sheet).pack(side="right", padx=8)

        columns = ("num", "company", "email", "cc", "status", "note")
        self.tree = ttk.Treeview(lst, columns=columns, show="headings", selectmode="none", height=4)
        for col, title, width, stretch in (
                ("num", "#", 40, False), ("company", "CÔNG TY", 170, True), ("email", "EMAIL", 180, True),
                ("cc", "CC", 150, True), ("status", "TRẠNG THÁI", 100, False), ("note", "GHI CHÚ", 150, True)):
            self.tree.heading(col, text=title, anchor="w")
            self.tree.column(col, width=width, minwidth=40, stretch=stretch, anchor="w")
        for status, colors in ROW_COLORS.items():
            self.tree.tag_configure(status, **colors)
        self.tree.grid(row=1, column=0, sticky="nsew")
        self.tree.bind("<Configure>", self._fit_columns, add="+")
        tree_scroll = ttk.Scrollbar(lst, command=self.tree.yview)
        tree_scroll.grid(row=1, column=1, sticky="ns")
        self.tree.configure(yscrollcommand=tree_scroll.set)
        self.empty_label = ttk.Label(lst, style="Hint.TLabel", background="#ffffff", justify="center")

        bottom = ttk.Frame(lst)
        bottom.grid(row=2, column=0, columnspan=2, sticky="ew", pady=(8, 0))
        self.reset_log_btn = ttk.Button(bottom, text="Xoá lịch sử đã gửi", command=self.reset_log)
        self.reset_log_btn.pack(side="right")

        send = ttk.Labelframe(right, text="3 · Gửi và theo dõi")
        send.grid(row=1, column=0, sticky="nsew")
        send.columnconfigure(0, weight=1)
        send.rowconfigure(4, weight=1)

        opts = ttk.Frame(send)
        opts.grid(row=0, column=0, sticky="ew")
        ttk.Label(opts, text="Nghỉ giữa 2 mail (giây)").pack(side="left")
        self.delay_var = tk.StringVar(value="20")
        ttk.Spinbox(opts, from_=2, to=600, width=5, textvariable=self.delay_var).pack(side="left", padx=(6, 18))
        ttk.Label(opts, text="Số mail tối đa lượt này").pack(side="left")
        self.limit_var = tk.StringVar()
        ttk.Entry(opts, width=7, textvariable=self.limit_var).pack(side="left", padx=6)
        ttk.Label(opts, text="(trống = hết)", style="Hint.TLabel").pack(side="left")

        run = ttk.Frame(send)
        run.grid(row=1, column=0, sticky="ew", pady=(10, 8))
        self.dry_var = tk.BooleanVar(value=False)
        self.dry_check = ttk.Checkbutton(run, text="Chạy thử — không gửi mail thật",
                                         variable=self.dry_var, command=self._render_job)
        self.dry_check.pack(side="left")
        self.start_btn = ttk.Button(run, text="Bắt đầu gửi", style="Primary.TButton", command=self.start_send)
        self.start_btn.pack(side="right")
        self.stop_btn = ttk.Button(run, text="Dừng", style="Danger.TButton", command=self.stop_send)

        self.bar = ttk.Progressbar(send, mode="determinate", style="green.Horizontal.TProgressbar")
        self.bar.grid(row=2, column=0, sticky="ew")
        status = ttk.Frame(send)
        status.grid(row=3, column=0, sticky="ew", pady=(5, 6))
        self.progress_left = ttk.Label(status, text="Chưa chạy lượt nào.", style="Bold.TLabel")
        self.progress_left.pack(side="left")
        self.progress_right = ttk.Label(status, style="Hint.TLabel")
        self.progress_right.pack(side="right")

        log_box = ttk.Frame(send)
        log_box.grid(row=4, column=0, sticky="nsew")
        log_box.columnconfigure(0, weight=1)
        log_box.rowconfigure(0, weight=1)
        self.log_text = tk.Text(log_box, height=5, width=20, wrap="word", bg="#0f1a2e", fg="#cfd8e6", bd=0,
                                highlightthickness=0, padx=10, pady=8, state="disabled",
                                font=tkfont.nametofont("TkFixedFont"))
        self.log_text.grid(row=0, column=0, sticky="nsew")
        log_scroll = ttk.Scrollbar(log_box, command=self.log_text.yview)
        log_scroll.grid(row=0, column=1, sticky="ns")
        self.log_text.configure(yscrollcommand=log_scroll.set)
        self.log_text.tag_configure("time", foreground="#7385a3")
        self.log_text.tag_configure("ok", foreground="#7fe0a9")
        self.log_text.tag_configure("error", foreground="#ff9c95")
        self.log_text.tag_configure("info", foreground="#cfd8e6")

    # ------------------------------------------------------------ tiện ích
    def report_callback_exception(self, exc_type, exc, tb):
        """Bản .exe không có cửa sổ dòng lệnh, nên lỗi bất ngờ phải hiện ra hộp thoại."""
        import traceback
        detail = "".join(traceback.format_exception(exc_type, exc, tb))
        try:
            DATA_DIR.mkdir(parents=True, exist_ok=True)
            (DATA_DIR / "error.log").write_text(detail, encoding="utf-8")
        except OSError:
            pass
        try:
            if sys.stderr:  # bản .exe không có stderr
                sys.stderr.write(detail)
        except (OSError, ValueError):
            pass
        messagebox.showerror("Trust Mailer", "Có lỗi bất ngờ:\n\n%s: %s" % (exc_type.__name__, exc), parent=self)

    def confirm(self, title, message):
        return messagebox.askyesno(title, message, parent=self)

    def show_info(self, title, message):
        messagebox.showinfo(title, message, parent=self)

    def show_error(self, message):
        messagebox.showerror("Trust Mailer", message, parent=self)

    def is_running(self):
        return self.job is not None and self.job.is_alive()

    def current_template(self):
        return {"subject": self.subject_var.get(), "doc": self.get_doc()}

    def _fill_template(self, tpl):
        self.subject_var.set(tpl["subject"])
        self.set_doc(tpl["doc"])
        self._render_images_info(tpl["doc"])

    # ------------------------------------------------------------ trình soạn thảo
    def get_doc(self):
        """Đọc ô soạn thành doc: các đoạn chữ kèm định dạng và ảnh, theo đúng thứ tự."""
        doc, active = [], set()
        for kind, value, _index in self.body_text.dump("1.0", "end-1c", text=True, tag=True, window=True):
            if kind == "tagon":
                active.add(value)
            elif kind == "tagoff":
                active.discard(value)
            elif kind == "text":
                piece = {"text": value}
                for flag in "biu":
                    if flag in active:
                        piece[flag] = True
                colors = [tag[1:] for tag in active if tag.startswith("c#")]
                if colors:
                    piece["c"] = colors[0]
                doc.append(piece)
            elif kind == "window" and value in self.editor_images:
                widget = self.editor_images[value]
                image = {"image": widget.ref}
                if widget.custom_width:
                    image["w"] = widget.custom_width
                doc.append(image)
        return normalize_doc(doc)

    def set_doc(self, doc):
        text = self.body_text
        text.delete("1.0", "end")
        self.editor_images.clear()
        for item in doc:
            if "image" in item:
                self._embed_image("end-1c", item["image"], item.get("w"))
            else:
                tags = [f for f in "biu" if item.get(f)]
                if item.get("c"):
                    tags.append(self._color_tag(item["c"]))
                text.insert("end-1c", item["text"], tuple(tags))
        self._sync_bold_italic()
        text.edit_reset()
        text.edit_modified(False)

    def _embed_image(self, index, ref, width=None):
        """Đặt một ảnh vào ô soạn tại `index`. Trả về ô ảnh (EditorImage) hoặc None nếu mất file."""
        if not resolve_image(ref).is_file():
            return None
        widget = EditorImage(self, ref, width)
        self.body_text.window_create(index, window=widget, padx=2, pady=3)
        self.editor_images[str(widget)] = widget
        return widget

    def live_images(self):
        """Các ô ảnh còn nằm trong ô soạn (ảnh bị xoá thì ô của nó đã bị huỷ)."""
        for name in [n for n, w in self.editor_images.items() if not w.winfo_exists()]:
            del self.editor_images[name]
        return list(self.editor_images.values())

    def select_image(self, widget):
        """Chọn một ảnh (hiện khung và nút kéo); widget=None là bỏ chọn tất cả."""
        for image in self.live_images():
            image.set_selected(image is widget)

    def _on_editor_resize(self, _event=None):
        if self.scale_after:
            self.after_cancel(self.scale_after)
        self.scale_after = self.after(150, self._apply_editor_scale)

    def _apply_editor_scale(self):
        """Ô soạn tượng trưng cho khung mail rộng 650px: ảnh được vẽ theo đúng tỉ lệ đó."""
        self.scale_after = None
        width = self.body_text.winfo_width()
        if width < 80:
            return
        scale = max(0.3, min(1.0, (width - 44) / MAIL_IMAGE_WIDTH))
        if abs(scale - self.editor_scale) >= 0.02:
            self.editor_scale = scale
            for image in self.live_images():
                image.render()

    def insert_image_file(self, path, index="insert"):
        """Chèn ảnh từ file vào vị trí `index` (mặc định là chỗ con trỏ)."""
        ref = import_image(path)
        widget = self._embed_image(index, ref)
        self.select_image(widget)
        self._queue_save()
        return ref

    def insert_image(self):
        path = filedialog.askopenfilename(
            parent=self, title="Chọn ảnh để chèn",
            filetypes=[("Ảnh JPG, PNG, GIF", "*.jpg *.jpeg *.png *.gif")])
        if not path:
            return
        try:
            self.insert_image_file(path)
        except MailerError as exc:
            self.show_error(str(exc))
        self.body_text.focus_set()

    def insert_company(self):
        self.body_text.insert("insert", "{{Company}}")
        self.body_text.focus_set()

    def _tag_ranges(self, tag):
        ranges = [str(i) for i in self.body_text.tag_ranges(tag)]
        return list(zip(ranges[0::2], ranges[1::2]))

    def _layout_toolbar(self, _event=None):
        """Nhóm nút chèn nằm cùng hàng với nhóm định dạng nếu đủ chỗ, không thì xuống hàng dưới."""
        tools, inserts = self.tool_groups
        gap = 14
        width = self.toolbar.winfo_width()
        rows = 2 if 1 < width < tools.winfo_reqwidth() + gap + inserts.winfo_reqwidth() else 1
        if rows != self.toolbar_rows:
            self.toolbar_rows = rows
            if rows == 1:
                inserts.grid(row=0, column=1, sticky="w", padx=(gap, 0), pady=0)
            else:
                inserts.grid(row=1, column=0, sticky="w", padx=0, pady=(4, 0))

    # Kéo bôi đen ra ngoài mép ô soạn: Tk mặc định cuộn càng lúc càng nhanh và chỉ dừng khi nhận được
    # sự kiện nhả chuột. Ô soạn nhỏ nên rất dễ bôi tràn tới cuối bài, và nếu sự kiện nhả chuột bị mất
    # (hay gặp khi điều khiển máy từ xa) thì vùng bôi đen cứ chạy mãi. Ở đây tự cuộn chậm, có giới hạn,
    # và mỗi nhịp đều kiểm tra nút chuột còn thật sự được giữ hay không.
    def _text_press(self, _event):
        self.stop_autoscroll()
        self.mouse_down = True
        self.select_image(None)

    def _text_release(self, _event):
        self.mouse_down = False
        self.stop_autoscroll()

    def _text_drag(self, event):
        self.scan_xy = (event.x, event.y)

    def _text_drag_leave(self, event):
        self.scan_xy = (event.x, event.y)
        self.stop_autoscroll()
        self._autoscroll()
        return "break"              # thay cho cách tự cuộn mặc định của Tk

    def stop_autoscroll(self):
        if self.scan_after:
            self.after_cancel(self.scan_after)
            self.scan_after = None
        try:
            self.tk.call("tk::CancelRepeat")
        except tk.TclError:
            pass

    def _autoscroll(self):
        self.scan_after = None
        text = self.body_text
        if not self.mouse_down or not primary_button_down():
            self.mouse_down = False
            return
        x, y = self.scan_xy
        height = text.winfo_height()
        if y >= height:
            distance = y - height
        elif y < 0:
            distance = y
        else:
            return
        step = max(6, min(24, abs(distance) // 2 + 4))      # điểm ảnh mỗi nhịp: gần mép thì chậm
        text.yview_scroll(step if distance >= 0 else -step, "pixels")
        try:
            self.tk.call("tk::TextSelectTo", text, x, y)
        except tk.TclError:
            return
        self.scan_after = self.after(60, self._autoscroll)

    def _format_span(self):
        """Vùng sẽ được định dạng: vùng đang bôi đen, hoặc từ tại con trỏ; None nếu không có gì."""
        text = self.body_text
        try:
            first, last = text.index("sel.first"), text.index("sel.last")
        except tk.TclError:
            first, last = text.index("insert wordstart"), text.index("insert wordend")
        return (first, last) if text.compare(first, "<", last) else None

    def _color_tag(self, color):
        tag = "c" + color
        self.body_text.tag_configure(tag, foreground=color)
        self.body_text.tag_raise("sel")         # vùng bôi đen vẫn hiện màu chọn chứ không theo màu chữ
        return tag

    def set_color(self, color, span=None):
        """Tô màu chữ (color=None: bỏ màu) cho vùng bôi đen hoặc từ tại con trỏ."""
        text = self.body_text
        span = span or self._format_span()
        self.color_span = None
        if not span:
            return
        for tag in text.tag_names():
            if tag.startswith("c#"):
                text.tag_remove(tag, *span)
        if color:
            text.tag_add(self._color_tag(color), *span)
            self.text_color = color             # nút «A» nhớ màu vừa dùng
            self.color_swatch.put(color, to=(0, 0, 18, 4))
        self._queue_save()

    def open_color_menu(self):
        self.color_span = self._format_span()   # giữ lại vùng chọn phòng khi mở bảng màu làm mất nó
        button = self.color_btn
        self.color_menu.tk_popup(button.winfo_rootx(), button.winfo_rooty() + button.winfo_height())

    def pick_color(self):
        span = self.color_span or self._format_span()
        _rgb, chosen = colorchooser.askcolor(color=self.text_color, parent=self, title="Chọn màu chữ")
        color = clean_color(chosen)
        if color:
            self.set_color(color, span)
        self.body_text.focus_set()

    def toggle_format(self, flag):
        """Bật/tắt đậm (b), nghiêng (i), gạch chân (u) cho vùng bôi đen, hoặc cho từ tại con trỏ."""
        text = self.body_text
        span = self._format_span()
        if not span:
            return
        first, last = span
        covered = any(text.compare(start, "<=", first) and text.compare(end, ">=", last)
                      for start, end in self._tag_ranges(flag))
        if covered:
            text.tag_remove(flag, first, last)
        else:
            text.tag_add(flag, first, last)
        self._sync_bold_italic()
        self._queue_save()

    def _sync_bold_italic(self):
        """Chỗ vừa đậm vừa nghiêng cần một phông riêng, vì mỗi tag chỉ mang được một phông."""
        text = self.body_text
        text.tag_remove("bi", "1.0", "end")
        for b_start, b_end in self._tag_ranges("b"):
            for i_start, i_end in self._tag_ranges("i"):
                start = b_start if text.compare(b_start, ">=", i_start) else i_start
                end = b_end if text.compare(b_end, "<=", i_end) else i_end
                if text.compare(start, "<", end):
                    text.tag_add("bi", start, end)

    def _render_images_info(self, doc):
        images = doc_images(doc)
        if not images:
            self.images_label.configure(text="Chưa có ảnh nào trong nội dung.", foreground=MUTED)
            return
        total = sum(image_for_mail(ref, width).stat().st_size for ref, width in images)
        heavy = total > 1500 * 1024
        note = " — khá nặng, nên dùng ảnh nhỏ hơn" if heavy else ""
        self.images_label.configure(
            text="Ảnh trong mỗi mail: %d ảnh, %d KB%s" % (len(images), round(total / 1024), note),
            foreground="#b3261e" if heavy else MUTED)

    def _on_body_modified(self, _event=None):
        if self.body_text.edit_modified():
            self.body_text.edit_modified(False)
            self._queue_save()

    def _queue_save(self):
        if self.save_after:
            self.after_cancel(self.save_after)
        self.save_after = self.after(800, self._save_template)

    def _save_template(self):
        self.save_after = None
        self.template = self.current_template()
        self._render_images_info(self.template["doc"])
        try:
            write_json(TEMPLATE_FILE, self.template)
        except OSError:
            pass

    def sample_row(self):
        for row in self.rows:
            if row["company"] and row["emails"] and row["status"] not in ("invalid", "duplicate"):
                return row
        return {"id": "sample", "company": "Golden Top Logistics (HK) Ltd.",
                "email": "partner@example.com", "emails": ["partner@example.com"], "cc": [], "key": "sample"}

    def run_bg(self, work, on_ok=None, on_error=None):
        """Chạy tác vụ mạng ở luồng nền, trả kết quả về luồng giao diện.

        Không truyền on_error thì lỗi được hiện bằng hộp thoại.
        """
        self.busy += 1
        self._render_job()

        def target():
            try:
                self.events.put(("bg", (on_ok, on_error, work(), None)))
            except Exception as exc:
                self.events.put(("bg", (on_ok, on_error, None, exc)))

        threading.Thread(target=target, daemon=True).start()

    def add_log(self, level, text, at=None):
        self.log_text.configure(state="normal")
        self.log_text.insert("end", clock(at or time.time()) + "  ", "time")
        self.log_text.insert("end", text + "\n", level)
        self.log_text.configure(state="disabled")
        self.log_text.see("end")

    # ------------------------------------------------------------ hiển thị
    def _render_config(self):
        cfg = self.cfg
        self.from_label.configure(text="Gửi từ: %s <%s>  ·  %s:%s" % (
            cfg["FROM_NAME"], cfg["FROM_EMAIL"], cfg["SMTP_HOST"], cfg["SMTP_PORT"]))
        ready = smtp_ready(cfg)
        self.smtp_label.configure(text="● Đã có thông tin SMTP" if ready else "● Chưa có mật khẩu SMTP",
                                  fg="#6ee7a8" if ready else "#ffc24a")
        if not ready:
            self.dry_var.set(True)

    def _fit_columns(self, _event=None):
        """Chia bề rộng bảng cho các cột để cột nào cũng nằm trong khung; cột CC chỉ hiện khi sheet có CC."""
        has_cc = any(row.get("cc") for row in self.rows)
        shown = [c for c in self.tree["columns"] if c != "cc" or has_cc]
        if tuple(self.tree["displaycolumns"]) != tuple(shown):
            self.tree["displaycolumns"] = shown
        width = self.tree.winfo_width()
        if width < 50:
            return
        fixed = {"num": 40, "status": 100}
        weights = {"company": 5, "email": 6, "cc": 5, "note": 5}
        total = sum(weights[c] for c in shown if c in weights)
        rest = max(8 * total, width - 4 - sum(fixed.values()))
        for col in shown:
            self.tree.column(col, stretch=False,
                             width=fixed[col] if col in fixed else int(rest * weights[col] / total))

    def _values(self, row):
        note = row["note"]
        if not note and row["at"] and row["status"] in ("sent", "failed"):
            note = "lúc " + clock(row["at"])
        return (row["rowNumber"], row["company"] or "—", row["email"] or "—", ", ".join(row.get("cc") or []),
                STATUS_LABEL.get(row["status"], row["status"]), note)

    def _render_rows(self):
        self.tree.delete(*self.tree.get_children())
        for row in self.rows:
            self.tree.insert("", "end", iid=row["id"], values=self._values(row), tags=(row["status"],))
        if self.rows:
            self.empty_label.place_forget()
        else:
            if self.cfg["SHEET_ID"] or self.cfg["LOCAL_CSV"]:
                text = ("Sheet chưa có dòng nào.\nĐiền cột Email, Company (và Mail CC nếu cần)\n"
                        "rồi bấm «Tải lại từ Sheet».")
            else:
                text = ("Chưa có link Google Sheet.\nBấm «Cài đặt» ở góc trên bên phải\n"
                        "rồi dán link danh sách vào.")
            self.empty_label.configure(text=text)
            self.empty_label.place(in_=self.tree, relx=0.5, rely=0.5, anchor="center")
        self._fit_columns()
        self._render_counts()

    def _count(self, statuses):
        return sum(1 for r in self.rows if r["status"] in statuses)

    def _render_counts(self):
        parts = ["Cần gửi %d" % self._count(SENDABLE), "Đã gửi %d" % self._count(("sent",))]
        if self._count(("failed",)):
            parts.append("Lỗi %d" % self._count(("failed",)))
        skipped = self._count(("invalid", "duplicate"))
        if skipped:
            parts.append("Bỏ qua %d" % skipped)
        self.counts_label.configure(text="   ·   ".join(parts))
        self._render_job()

    def _render_job(self):
        running = self.is_running()
        ready = smtp_ready(self.cfg)
        idle = not running and self.busy == 0
        if running:
            self.start_btn.pack_forget()
            self.stop_btn.pack(side="right")
            stopping = self.job.stop_event.is_set()
            self.stop_btn.configure(text="Đang dừng…" if stopping else "Dừng",
                                    state="disabled" if stopping else "normal")
        else:
            self.stop_btn.pack_forget()
            self.start_btn.pack(side="right")
        sendable = self._count(SENDABLE)
        self.start_btn.configure(
            text="Bắt đầu chạy thử" if self.dry_var.get() else "Bắt đầu gửi",
            state="normal" if (idle and sendable) else "disabled")
        self.dry_check.configure(state="normal" if (ready and not running) else "disabled")
        self.reload_btn.configure(state="normal" if idle else "disabled")
        self.reset_log_btn.configure(state="normal" if idle else "disabled")
        self.test_btn.configure(state="normal" if (idle and ready) else "disabled")
        self.verify_btn.configure(state="normal" if (idle and ready) else "disabled")
        self.update_btn.configure(state="normal" if (idle and not self.updating) else "disabled")

        info = self.job_info
        if not info:
            return
        done = info["sent"] + info["failed"]
        self.bar.configure(maximum=max(info["total"], 1), value=done,
                           style=("violet" if info["dry"] else "green") + ".Horizontal.TProgressbar")
        state_text = {"running": "Đang chạy thử" if info["dry"] else "Đang gửi", "stopping": "Đang dừng",
                      "done": "Hoàn tất", "stopped": "Đã dừng", "error": "Dừng vì lỗi"}[info["state"]]
        self.progress_left.configure(text="%d/%d  ·  %s  ·  %d thành công, %d lỗi" % (
            done, info["total"], state_text, info["sent"], info["failed"]))

    def _tick(self):
        info = self.job_info
        text = ""
        if info and info["state"] in ("running", "stopping"):
            if info.get("current"):
                row = next((r for r in self.rows if r["id"] == info["current"]), None)
                text = "Đang gửi: %s" % row["company"] if row else "Đang gửi…"
            elif info.get("next_at"):
                text = "Mail kế tiếp sau %d giây" % max(0, int(info["next_at"] - time.time() + 0.99))
        elif info and info.get("finished_at"):
            text = "Kết thúc lúc " + clock(info["finished_at"])
        self.progress_right.configure(text=text)
        self.after(500, self._tick)

    # ------------------------------------------------------------ nhận sự kiện từ luồng nền
    def _poll(self):
        try:
            while True:
                kind, payload = self.events.get_nowait()
                getattr(self, "_on_" + kind)(payload)
        except queue.Empty:
            pass
        self.after(100, self._poll)

    def _on_bg(self, payload):
        on_ok, on_error, result, exc = payload
        self.busy -= 1
        self._render_job()
        if exc is None:
            if on_ok:
                on_ok(result)
        elif on_error:
            on_error(exc)
        else:
            self.show_error(explain(exc))

    def _on_update_pct(self, percent):
        if self.updating:
            self.update_btn.configure(text="Đang tải %d%%" % percent)

    def _on_log(self, entry):
        self.add_log(entry["level"], entry["text"], entry["at"])

    def _on_row(self, patch):
        row = next((r for r in self.rows if r["id"] == patch["id"]), None)
        if not row:
            return
        row.update(status=patch["status"], note=patch["note"], at=patch["at"])
        self.tree.item(row["id"], values=self._values(row), tags=(row["status"],))
        if row["status"] == "sending":
            self.tree.see(row["id"])
        self._render_counts()

    def _on_progress(self, data):
        if self.job_info:
            self.job_info.update(data)
            self._render_job()

    def _on_done(self, data):
        if self.job_info:
            self.job_info.update(state=data["state"], sent=data["sent"], failed=data["failed"],
                                 current=None, next_at=None, finished_at=data["at"])
        self.job = None
        self._render_job()
        if data["state"] == "error" and data["message"]:
            self.show_error(data["message"])

    # ------------------------------------------------------------ thao tác
    def reload_rows(self, silent=False):
        if self.is_running():
            return
        cfg = self.cfg

        def done(csv_text):
            try:
                self.rows = parse_recipients(csv_text, self.sent_log)
            except MailerError as exc:
                self.show_error(str(exc))
                return
            self._render_rows()
            self.add_log("info", "Đã tải %d dòng từ danh sách." % len(self.rows))

        def failed(exc):
            self.rows = []
            self._render_rows()
            self.add_log("error", explain(exc))

        # Lúc mở chương trình (silent) thì lỗi chỉ ghi vào nhật ký, không bật hộp thoại.
        self.run_bg(lambda: fetch_csv(cfg), done, failed if silent else None)

    def open_sheet(self):
        url = sheet_url(self.cfg)
        if url:
            webbrowser.open(url)

    def preview(self):
        path = write_preview(self.current_template(), self.sample_row())
        webbrowser.open(path.as_uri())

    def reset_template(self):
        if self.confirm("Khôi phục nội dung mẫu?",
                        "Tiêu đề và nội dung đang soạn sẽ bị thay bằng mẫu ban đầu."):
            self._fill_template(default_template())
            self._save_template()

    def verify_smtp(self):
        cfg = self.cfg

        def work():
            close_smtp(open_smtp(cfg))
            if not save_sent_enabled(cfg):
                return "Kết nối và đăng nhập máy chủ mail thành công."
            try:
                imap = open_imap(cfg)
                try:
                    folder = find_sent_folder(imap, (cfg.get("SENT_FOLDER") or "").strip())
                finally:
                    close_imap(imap)
            except Exception as exc:
                return ("Kết nối và đăng nhập máy chủ gửi mail thành công.\n\n"
                        "Nhưng chưa lưu được vào thư mục Đã gửi: %s" % explain(exc))
            return ("Kết nối và đăng nhập máy chủ mail thành công.\n\n"
                    "Mail đã gửi sẽ được lưu vào thư mục «%s» của hộp thư." % folder)

        self.run_bg(work, lambda text: self.show_info("Kết nối mail", text))

    def send_test(self):
        to = self.test_var.get().strip()
        if not EMAIL_RE.match(to):
            self.show_error("Nhập một địa chỉ email hợp lệ để nhận mail thử.")
            return
        cfg, tpl = self.cfg, self.current_template()
        row = dict(self.sample_row(), email=to, emails=[to], cc=[])     # mail thử không CC cho ai

        def work():
            msg = build_message(cfg, tpl, row)
            smtp = open_smtp(cfg)
            try:
                smtp.send_message(msg)
            finally:
                close_smtp(smtp)
            saver = SentSaver(cfg)
            if not saver.enabled:
                return ""
            try:
                return ("Đã lưu vào thư mục «%s» của hộp thư." % saver.folder if saver.save(msg)
                        else "Chưa lưu được vào thư mục Đã gửi: %s" % saver.error)
            finally:
                saver.close()

        def done(saved_note):
            self.add_log("info", "Đã gửi mail thử tới %s (mẫu công ty: %s). %s" % (to, row["company"], saved_note))
            self.show_info("Gửi thử", ("Đã gửi mail thử tới %s.\n\n%s" % (to, saved_note)).strip())

        self.run_bg(work, done)

    def start_send(self):
        if self.is_running() or self.busy:
            return
        tpl = self.current_template()
        if not tpl["subject"].strip():
            return self.show_error("Chưa nhập tiêu đề mail.")
        if not doc_text(tpl["doc"]).strip() and not doc_images(tpl["doc"]):
            return self.show_error("Chưa nhập nội dung mail.")
        dry = bool(self.dry_var.get())
        if not dry and not smtp_ready(self.cfg):
            return self.show_error("Chưa có mật khẩu SMTP — bấm «Cài đặt» để nhập, hoặc dùng Chạy thử.")
        try:
            delay = min(600, max(2, int(float(self.delay_var.get() or 20))))
            limit = int(self.limit_var.get().strip() or 0)
        except ValueError:
            return self.show_error("Số giây nghỉ và số mail tối đa phải là số.")
        self.delay_var.set(str(delay))

        targets = [r for r in self.rows if r["status"] in SENDABLE]
        if limit > 0:
            targets = targets[:limit]
        if not targets:
            return self.show_error("Không còn địa chỉ nào cần gửi.")
        cc_rows = sum(1 for r in targets if r.get("cc"))
        cc_total = sum(len(r.get("cc") or []) for r in targets)
        cc_line = ("\nTrong đó %d mail có CC, tổng cộng %d địa chỉ CC." % (cc_rows, cc_total)) if cc_rows else ""
        if not dry and not self.confirm(
                "Gửi thật %d mail?" % len(targets),
                "Mail sẽ được gửi từ %s tới %d địa chỉ, cách nhau khoảng %d giây.%s\n\n"
                "Mail đã gửi thì không thu hồi được." % (self.cfg["FROM_EMAIL"], len(targets), delay, cc_line)):
            return

        self._save_template()
        self.job_info = {"state": "running", "dry": dry, "total": len(targets), "sent": 0, "failed": 0,
                         "current": None, "next_at": None, "finished_at": None}
        self.add_log("info", "%s %d mail, cách nhau ~%d giây." % (
            "Bắt đầu CHẠY THỬ" if dry else "Bắt đầu gửi", len(targets), delay))
        self.job = SendJob(dict(self.cfg), tpl, [dict(r) for r in targets], delay, dry, self.sent_log,
                           lambda kind, payload: self.events.put((kind, payload)))
        self.job.start()
        self._render_job()

    def stop_send(self):
        if self.is_running():
            self.job.stop()
            self.job_info["state"] = "stopping"
            self.add_log("info", "Đã nhận lệnh dừng — sẽ dừng sau mail đang gửi.")
            self._render_job()

    def reset_log(self):
        if self.is_running():
            return
        if not self.confirm("Xoá lịch sử đã gửi?",
                            "Tool sẽ quên những địa chỉ đã gửi, nên lượt sau sẽ gửi lại cho tất cả.\n\n"
                            "Chỉ dùng khi bắt đầu một đợt mail mới."):
            return
        self.sent_log.clear()
        write_json(LOG_FILE, self.sent_log)
        self.add_log("info", "Đã xoá lịch sử gửi.")
        self.reload_rows()

    # ------------------------------------------------------------ cập nhật
    def check_update(self, manual=True):
        """manual=False là lần tự kiểm tra lúc mở chương trình: không hiện hộp thoại nào."""
        if self.updating or self.is_running():
            return

        def done(info):
            if parse_version(info["version"]) <= parse_version(APP_VERSION):
                if manual:
                    self.show_info("Cập nhật", "Bạn đang dùng bản mới nhất (%s)." % APP_VERSION)
                return
            self.update_btn.configure(text="Cập nhật lên %s" % info["version"], style="Accent.TButton")
            if manual:
                self.offer_update(info)

        self.run_bg(fetch_latest_release, done, None if manual else (lambda _exc: None))

    def offer_update(self, info):
        if not IS_WINDOWS_EXE:
            return self.show_info("Cập nhật", (
                "Đã có bản %s (đang dùng %s).\n\nNút tự cập nhật chỉ dùng cho bản .exe trên Windows. "
                "Bản chạy từ mã nguồn thì lấy mã mới về là xong.") % (info["version"], APP_VERSION))
        if self.is_running():
            return self.show_error("Đang gửi — chờ xong rồi mới cập nhật.")
        notes = info["notes"][:300]
        if not self.confirm("Có bản mới %s" % info["version"], "Đang dùng bản %s.%s\n\n"
                            "Tải về và khởi động lại chương trình ngay?" % (
                                APP_VERSION, ("\n\nThay đổi: " + notes) if notes else "")):
            return
        if self.save_after:
            self.after_cancel(self.save_after)
            self._save_template()
        self.updating = True
        self.update_btn.configure(text="Đang tải 0%")
        self._render_job()
        _exe, new_path, _old = update_paths()

        def work():
            download_update(info, new_path, lambda pct: self.events.put(("update_pct", pct)))
            apply_update(new_path)

        def failed(exc):
            self.updating = False
            self.update_btn.configure(text="Cập nhật lên %s" % info["version"])
            self._render_job()
            self.show_error(explain(exc))

        # Bản mới đã được mở; đóng bản này sau khi vòng xử lý sự kiện hiện tại kết thúc.
        self.run_bg(work, lambda _result: self.after(50, self.destroy), failed)

    def cleanup_after_update(self, tries=6):
        """Xoá file bản cũ còn lại sau khi cập nhật; bản cũ có thể chưa thoát hẳn nên thử lại vài lần."""
        _exe, new_path, old_path = update_paths()
        pending = False
        for path in (new_path, old_path):
            try:
                path.unlink()
            except FileNotFoundError:
                pass
            except OSError:
                pending = True
        if pending and tries > 1:
            self.after(3000, lambda: self.cleanup_after_update(tries - 1))

    def open_settings(self):
        if self.is_running():
            return self.show_error("Đang gửi — chờ xong rồi mới đổi cài đặt.")
        SettingsDialog(self)

    def apply_settings(self, updates):
        save_config(updates)
        self.cfg = load_config()
        self._render_config()
        self._render_job()
        self.reload_rows(silent=True)

    def on_close(self):
        if self.is_running():
            if not self.confirm("Đang gửi mail", "Lượt gửi đang chạy. Dừng lại và thoát?"):
                return
            self.job.stop()
        if self.save_after:
            self.after_cancel(self.save_after)
            self._save_template()
        self.destroy()


class SettingsDialog(tk.Toplevel):
    FIELDS = (
        ("SMTP_HOST", "Máy chủ SMTP", False),
        ("SMTP_PORT", "Cổng (465 hoặc 587)", False),
        ("SMTP_USER", "Tài khoản đăng nhập", False),
        ("SMTP_PASS", "Mật khẩu hộp thư", True),
        ("FROM_NAME", "Tên người gửi", False),
        ("FROM_EMAIL", "Email người gửi", False),
        ("SHEET", "Link Google Sheet", False),
    )

    def __init__(self, app):
        super().__init__(app)
        self.app = app
        self.title("Cài đặt")
        self.configure(bg=BG)
        self.resizable(False, False)
        self.transient(app)

        frame = ttk.Frame(self, padding=18)
        frame.pack(fill="both", expand=True)
        frame.columnconfigure(1, weight=1)
        self.vars = {}
        for i, (key, label, secret) in enumerate(self.FIELDS):
            ttk.Label(frame, text=label).grid(row=i, column=0, sticky="w", pady=5, padx=(0, 12))
            value = sheet_url(app.cfg) if key == "SHEET" else app.cfg.get(key, "")
            var = tk.StringVar(value=value)
            self.vars[key] = var
            ttk.Entry(frame, textvariable=var, width=46, show="•" if secret else "").grid(
                row=i, column=1, sticky="ew", pady=5)
        self.save_sent_var = tk.BooleanVar(value=save_sent_enabled(app.cfg))
        ttk.Checkbutton(frame, variable=self.save_sent_var,
                        text="Lưu mail đã gửi vào thư mục «Đã gửi» của hộp thư").grid(
            row=len(self.FIELDS), column=0, columnspan=2, sticky="w", pady=(8, 0))
        ttk.Label(frame, style="Hint.TLabel", wraplength=470, justify="left", text=(
            "Mật khẩu được lưu trong file .env cạnh chương trình, chỉ nằm trên máy này. "
            "Sheet cần bật chia sẻ «Bất kỳ ai có đường liên kết đều xem được»."
        )).grid(row=len(self.FIELDS) + 1, column=0, columnspan=2, sticky="w", pady=(8, 12))
        buttons = ttk.Frame(frame)
        buttons.grid(row=len(self.FIELDS) + 2, column=0, columnspan=2, sticky="e")
        ttk.Button(buttons, text="Huỷ", command=self.destroy).pack(side="left", padx=8)
        ttk.Button(buttons, text="Lưu", style="Primary.TButton", command=self.save).pack(side="left")
        self.bind("<Escape>", lambda _e: self.destroy())
        self.grab_set()

    def save(self):
        values = {key: var.get().strip() for key, var in self.vars.items()}
        try:
            if not values["SMTP_PORT"].isdigit():
                raise MailerError("Cổng SMTP phải là số (465 hoặc 587).")
            if not EMAIL_RE.match(values["FROM_EMAIL"]):
                raise MailerError("Email người gửi không hợp lệ.")
            sheet_id, gid = parse_sheet_link(values.pop("SHEET"))
        except MailerError as exc:
            messagebox.showerror("Cài đặt", str(exc), parent=self)
            return
        values["SMTP_PASS"] = self.vars["SMTP_PASS"].get()  # giữ nguyên khoảng trắng nếu có
        values.update(SHEET_ID=sheet_id, SHEET_GID=gid, SAVE_SENT="1" if self.save_sent_var.get() else "0")
        self.destroy()
        self.app.apply_settings(values)


def self_test(report_path):
    """Dùng khi build: mở thử cửa sổ, dựng 1 mail mẫu rồi thoát, ghi kết quả ra file."""
    try:
        app = App()
        app.update_idletasks()
        row = app.sample_row()
        app.set_doc(default_template()["doc"])
        assert BANNER_FILE.exists(), "thiếu hình banner"
        images = app.live_images()
        assert len(images) == 1, "banner không hiện trong trình soạn thảo"
        assert images[0].photo is not None, "không vẽ được ảnh trong trình soạn thảo"
        image = images[0]                # kéo nút góc dưới-phải vào trong 60px: ảnh nhỏ lại
        app.select_image(image)

        def mouse(x, y):
            event = tk.Event()
            event.x = event.x_root = x
            event.y = event.y_root = y
            return event

        start = image.size[0]
        gx, gy = image._grips()["se"]
        image._press(mouse(gx, gy))
        image._motion(mouse(gx - 60, gy - 60))
        assert image.size[0] == round(image.preview_width * app.editor_scale) < start, image.size
        if image_engine() == "pillow":
            assert image.photo.width() == image.size[0], "ảnh không co theo khi đang kéo"
        image._release(mouse(gx - 60, gy - 60))
        wanted = clamp_width((start - 60) / app.editor_scale)
        assert image.custom_width == wanted and image.photo is not None, image.custom_width
        assert image.photo.width() == image.size[0], (image.photo.width(), image.size)
        assert 'width="%d"' % wanted in render_html(app.get_doc(), row, lambda ref, width: ref)
        assert image_size(image_for_mail(BANNER_REF, 120))[0] in (240, 649), "bản thu nhỏ đi kèm mail sai cỡ"
        image.set_width(None)
        msg = build_message(app.cfg, app.current_template(), row)
        parts = [part.get_content_type() for part in msg.walk()]
        assert "image/jpeg" in parts and "text/html" in parts, parts
        assert row["company"] in msg.get_body(("plain",)).get_content()
        assert "<strong>Why Join Trust?</strong>" in msg.get_body(("html",)).get_content()
        app.set_doc([{"text": "Join "}, {"text": "Trust"}])
        app.set_color("#ff0000", ("1.5", "1.10"))
        assert app.get_doc() == [{"text": "Join "}, {"text": "Trust", "c": "#ff0000"}], app.get_doc()
        assert '<span style="color:#ff0000">Trust</span>' in render_html(app.get_doc(), row, None)
        result = "OK version=%s tk=%s banner=%s img=%s" % (
            APP_VERSION, app.tk.call("info", "patchlevel"), BANNER_FILE.stat().st_size, image_engine())
        app.destroy()
        code = 0
    except Exception:
        import traceback
        result, code = "FAIL\n" + traceback.format_exc(), 1
    Path(report_path).write_text(result, encoding="utf-8")
    return code


def self_test_swap(report_path):
    """Dùng khi build: thử đúng thao tác cập nhật — thay file đang chạy bằng *.new rồi mở bản mới.

    Bản mới được mở với --self-test nên chính nó sẽ ghi báo cáo.
    """
    try:
        _exe, new_path, _old = update_paths()
        apply_update(new_path, ["--self-test", report_path])
        return 0
    except Exception:
        import traceback
        Path(report_path).write_text("FAIL swap\n" + traceback.format_exc(), encoding="utf-8")
        return 1


def self_test_update(report_path):
    """Dùng khi build, sau khi phát hành: chạy trọn luồng của nút Cập nhật với GitHub thật.

    Chờ tới khi GitHub trả về đúng bản vừa phát hành, tải về, thay file rồi mở bản mới
    (bản mới ghi báo cáo qua --self-test).
    """
    try:
        info, problem = None, "chưa hỏi được GitHub"
        for _attempt in range(12):
            try:
                info = fetch_latest_release()
                if parse_version(info["version"]) >= parse_version(APP_VERSION):
                    break
                problem = "GitHub vẫn trả về bản %s" % info["version"]
            except MailerError as exc:
                problem = str(exc)
            info = None
            time.sleep(5)
        if info is None:
            raise MailerError(problem)
        _exe, new_path, _old = update_paths()
        download_update(info, new_path)
        apply_update(new_path, ["--self-test", report_path])
        return 0
    except Exception:
        import traceback
        Path(report_path).write_text("FAIL update\n" + traceback.format_exc(), encoding="utf-8")
        return 1


def main():
    if sys.platform == "win32":
        try:
            import ctypes
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            pass
    if len(sys.argv) >= 3 and sys.argv[1] == "--self-test":
        sys.exit(self_test(sys.argv[2]))
    if len(sys.argv) >= 3 and sys.argv[1] == "--self-test-swap":
        sys.exit(self_test_swap(sys.argv[2]))
    if len(sys.argv) >= 3 and sys.argv[1] == "--self-test-update":
        sys.exit(self_test_update(sys.argv[2]))
    app = App()
    if IS_WINDOWS_EXE:
        app.after(1500, app.cleanup_after_update)
        if UPDATE_REPO:
            app.after(2500, lambda: app.check_update(manual=False))
    app.mainloop()


if __name__ == "__main__":
    main()
