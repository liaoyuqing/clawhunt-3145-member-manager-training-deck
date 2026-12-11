"""Blocklist data for check_content_safety.py.

This module is the only file in the repository that contains the forbidden
strings verbatim (that is its whole purpose), so the scanner skips its *word*
tables. It is not skipped wholesale: credential patterns and real-entity names
are still applied to it (see CREDENTIAL_PATTERNS below and check_content_safety.py).
Every other file, including the generated PPTX and PDF, is scanned in full.
"""

from __future__ import annotations

import re

# (label, regular expression source)
PATTERN_SPECS = [
    ("platform_api_key", r"cph_[0-9a-fA-F]{6,}"),
    ("github_token", r"gh[pousr]_[A-Za-z0-9]{16,}"),
    ("generic_api_key", r"\bsk-[A-Za-z0-9]{16,}"),
    ("auth_header", r"authorization\s*:"),
    ("bearer_token", r"\bbearer\s+[A-Za-z0-9._\-]{8,}"),
    ("loopback_host", r"127\.0\.0\.1|localhost|\[::1\]"),
    ("ipv4_literal", r"\b(?:\d{1,3}\.){3}\d{1,3}\b"),
    ("local_drive_path", r"\b[a-zA-Z]:[\\/]"),
    ("identity_name", r"ninefold"),
    ("client_name_label", r"客户名称\s*[:：]|甲方\s*[:：]"),
    ("private_key_header", r"-{5}BEGIN [A-Z ]*PRIVATE KEY-{5}"),
]

PATTERN_FLAGS = re.IGNORECASE

# Patterns that describe credential material rather than prose. These are still
# applied to this module itself and to every other file, because a leaked token
# is a leak wherever it sits.
CREDENTIAL_PATTERNS = {
    "platform_api_key",
    "github_token",
    "generic_api_key",
    "auth_header",
    "bearer_token",
    "private_key_header",
}

# Real organisations and real people: none of these may appear in a training
# deck whose cases are all fictional.
REAL_ENTITIES = [
    "华为技术", "腾讯控股", "阿里巴巴", "字节跳动", "京东集团", "美团点评",
    "百度在线", "小米科技", "联想集团", "海尔智家", "比亚迪股份", "宁德时代",
    "三一重工", "复星医药", "招商局", "正泰电器", "用友网络", "金蝶软件",
    "任正非", "马云", "马化腾", "雷军", "李彦宏", "刘强东", "王健林",
    "董明珠", "曹德旺", "张瑞敏", "柳传志", "丁磊", "张一鸣",
]

SELF_EXCLUDE = {"_blocklist.py"}
