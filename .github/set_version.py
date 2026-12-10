"""Chạy trong workflow build: ghi số phiên bản và repo cập nhật vào trust_mailer.py.

Phiên bản là 1.0.<số lượt chạy workflow> nên mỗi lần build đều lớn hơn lần trước.
"""
import os
import pathlib
import re

version = "1.0.%s" % os.environ["GITHUB_RUN_NUMBER"]
repo = os.environ["RELEASE_REPO"]

path = pathlib.Path("trust_mailer.py")
source = path.read_text(encoding="utf-8")
source, n_version = re.subn(r'^APP_VERSION = "[^"]*"', 'APP_VERSION = "%s"' % version,
                            source, count=1, flags=re.M)
source, n_repo = re.subn(r'^UPDATE_REPO = "[^"]*"', 'UPDATE_REPO = "%s"' % repo,
                         source, count=1, flags=re.M)
if n_version != 1 or n_repo != 1:
    raise SystemExit("Không tìm thấy APP_VERSION / UPDATE_REPO trong trust_mailer.py")
path.write_text(source, encoding="utf-8")

with open(os.environ["GITHUB_ENV"], "a", encoding="utf-8") as env_file:
    env_file.write("VERSION=%s\n" % version)
# Chỉ in ký tự ASCII: console của máy build Windows không in được tiếng Việt.
print("version %s, updates from %s" % (version, repo))
