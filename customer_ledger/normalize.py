"""比較用のキーを作る関数。画面に出す値は変更しない。"""
from __future__ import annotations

import re
import unicodedata

_LEGAL_FORMS = re.compile(
    r"株式会社|有限会社|合同会社|合資会社|合名会社|\(株\)|\(有\)|\(同\)"
)
_CJK = re.compile(r"[\u3040-\u30ff\u3400-\u9fff\uf900-\ufaff]")


def nfkc(value: str) -> str:
    return unicodedata.normalize("NFKC", value).strip()


def header_key(value: str) -> str:
    """全角・半角、空白、括弧、大文字・小文字の違いを無視した列名。"""
    return re.sub(r"[\s()\[\]/]", "", nfkc(value)).lower()


def name_key(value: str) -> str:
    return re.sub(r"[\s・.]", "", nfkc(value)).lower()


def kana_key(value: str) -> str:
    text = name_key(value)
    return "".join(chr(ord(c) + 0x60) if "ぁ" <= c <= "ゖ" else c for c in text)


def company_key(value: str) -> str:
    text = _LEGAL_FORMS.sub("", nfkc(value).lower())
    return re.sub(r"[\s・.,\-]", "", text)


def email_key(value: str) -> str:
    return nfkc(value).lower()


def phone_key(value: str) -> str:
    """数字だけにする。日本の国番号 +81 は先頭の 0 に読み替える。"""
    text = nfkc(value)
    digits = re.sub(r"\D", "", text)
    if text.startswith("+81"):
        return "0" + digits[2:].lstrip("0")
    return digits


def text_key(value: str) -> str:
    return re.sub(r"[\s\-‐−ー〒]", "", nfkc(value)).lower()


def join_name(family: str, given: str, middle: str = "") -> str:
    """日本語名は「姓 名」、欧文名は「名 ミドルネーム 姓」の順で結合する。"""
    if _CJK.search(family + given):
        parts = [family, given]
    else:
        parts = [given, middle, family]
    return " ".join(p for p in parts if p)
