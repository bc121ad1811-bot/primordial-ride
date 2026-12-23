"""SansanとOutlookのCSVまたはExcelを読み込み、共通の形にそろえる。"""
from __future__ import annotations

import csv
import io
from dataclasses import dataclass, field
from datetime import date, datetime
from pathlib import Path
import re
from zipfile import BadZipFile

import xlrd
from openpyxl import load_workbook
from openpyxl.utils.exceptions import InvalidFileException

from .normalize import email_key, header_key, join_name, nfkc

SANSAN = "Sansan"
OUTLOOK = "Outlook"

# 項目ごとの列名候補。左から順に、値が入っている最初の列を使う。
# 出典と、公式情報で確認できていない列名は README の「CSVの列名」に記載。
SANSAN_COLUMNS: dict[str, list[str]] = {
    "company": ["会社名"],
    "department": ["部署名", "部署"],
    "title": ["役職", "役職名"],
    "name": ["氏名"],
    "family": ["氏名 [姓]", "姓"],
    "given": ["氏名 [名]", "名"],
    "kana": ["氏名 (カナ)"],
    "family_kana": ["氏名 (カナ) [姓]"],
    "given_kana": ["氏名 (カナ) [名]"],
    "email": ["Email (1)", "Email", "E-mail", "メールアドレス", "Email (2)"],
    "phone": ["TEL-1 (1)", "TEL-2 (1)", "TEL", "電話番号", "TEL-1 (2)", "TEL-2 (2)"],
    "mobile": ["携帯電話 (1)", "携帯電話", "携帯電話 (2)"],
    "postal": ["郵便番号 (1)", "郵便番号"],
    "address": ["住所 (1) [全て]", "住所 (1)", "住所"],
    "address_tail": ["住所 (2)"],  # 「住所(1)」の続き（ビル名など）として使われる列
    "address1": ["住所 (1) [都道府県]"],
    "address2": ["住所 (1) [市区町村]"],
    "address3": ["住所 (1) [町域・番地]"],
    "address4": ["住所 (1) [ビル名]"],
    "exchanged_on": ["名刺交換日"],
    "owner": ["名刺保有者又は担当者"],
    "tag": ["タグ"],
}

OUTLOOK_COLUMNS: dict[str, list[str]] = {
    "company": ["会社名", "Company"],
    "department": ["部署", "Department"],
    "title": ["役職", "Job Title"],
    "family": ["姓", "Last Name"],
    "given": ["名", "First Name"],
    "middle": ["ミドル ネーム", "Middle Name"],
    "family_kana": ["姓フリガナ", "Family Name Yomi", "Surname Yomi"],
    "given_kana": ["名前フリガナ", "Given Name Yomi", "Given Yomi"],
    "email": [
        "電子メール アドレス", "E-mail Address",
        "電子メール 2 アドレス", "E-mail 2 Address",
        "電子メール 3 アドレス", "E-mail 3 Address",
    ],
    "phone": [
        "会社電話", "Business Phone", "会社電話 2", "Business Phone 2",
        "会社代表電話", "Company Main Phone",
    ],
    "mobile": ["携帯電話", "Mobile Phone"],
    "postal": ["郵便番号 (会社)", "Business Postal Code"],
    "address": [],
    "address1": ["都道府県 (会社)", "Business State"],
    "address2": ["市町村 (会社)", "Business City"],
    "address3": ["番地 (会社)", "Business Street"],
    "address4": ["住所 2 (会社)", "Business Street 2"],
    "address5": ["住所 3 (会社)", "Business Street 3"],
    "display": ["電子メール表示名", "E-mail Display Name"],
    "classification": ["分類", "Categories"],
}

_COLUMNS = {SANSAN: SANSAN_COLUMNS, OUTLOOK: OUTLOOK_COLUMNS}


class InputError(Exception):
    """利用者に伝える入力ファイルの問題。"""


@dataclass
class Contact:
    source: str
    row: int  # CSVのデータ行番号（見出しを除き1から）
    company: str = ""
    department: str = ""
    title: str = ""
    name: str = ""
    kana: str = ""
    email: str = ""
    phone: str = ""
    mobile: str = ""
    address: str = ""
    owner: str = ""
    category: str = ""
    emails: list[str] = field(default_factory=list)  # 照合用。2件目以降も含む
    exchanged_on: date | None = None

    @property
    def ref(self) -> str:
        return f"{self.source} {self.row}件目"


@dataclass
class SourceFile:
    source: str
    filename: str
    header: list[str]
    rows: list[tuple[int, list[str]]]
    contacts: list[Contact]
    warnings: list[str]


def decode(data: bytes) -> str:
    if data.startswith((b"\xff\xfe", b"\xfe\xff")):
        return data.decode("utf-16")
    for encoding in ("utf-8-sig", "cp932"):
        try:
            return data.decode(encoding)
        except UnicodeDecodeError:
            continue
    raise InputError("文字コードを判別できません。UTF-8またはShift_JISで保存してください。")


def _parse_date(value: str) -> date | None:
    match = re.match(r"(\d{4})[/-](\d{1,2})[/-](\d{1,2})", nfkc(value))
    if not match:
        return None
    try:
        return date(*map(int, match.groups()))
    except ValueError:
        return None


def _cell_text(value) -> str:
    if value is None:
        return ""
    if isinstance(value, datetime):
        return value.strftime("%Y/%m/%d")
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value)


def _read_table(path: Path) -> list[list[str]]:
    """最初のシート（またはCSV全体）を文字列の表として返す。"""
    suffix = path.suffix.lower()
    if suffix in (".xlsx", ".xlsm"):
        sheet = load_workbook(path, data_only=True).worksheets[0]
        return [[_cell_text(v) for v in r] for r in sheet.iter_rows(values_only=True)]
    if suffix == ".xls":
        book = xlrd.open_workbook(str(path), logfile=io.StringIO())
        sheet = book.sheet_by_index(0)

        def text(cell) -> str:
            if cell.ctype == xlrd.XL_CELL_DATE:
                return _cell_text(xlrd.xldate_as_datetime(cell.value, book.datemode))
            return _cell_text(cell.value)

        return [[text(c) for c in sheet.row(i)] for i in range(sheet.nrows)]
    return list(csv.reader(io.StringIO(decode(path.read_bytes()), newline="")))


def _is_swapped(get) -> bool:
    """姓と名が逆に登録された行の特徴を持つか。

    会社名・フリガナ・分類がなく、表示名も空かメールアドレスのままの行を対象とする。
    """
    if any(get(k) for k in ("company", "family_kana", "given_kana", "classification")):
        return False
    emails = {email_key(v) for v in get("email")}
    return bool(get("family") and get("given")) and all(
        email_key(v) in emails for v in get("display")
    )


def _build_contact(source: str, row_no: int, get, swap: bool) -> Contact:
    def first(key: str) -> str:
        return next(iter(get(key)), "")

    family, given = first("family"), first("given")
    if swap:
        family, given = given, family
    trade = re.match(r"【業種\d+】\s*(.+)", first("tag"))
    emails = [v for v in get("email") if "@" in v]
    address = first("address") or "".join(
        first(f"address{i}") for i in range(1, 4)
    )
    if not first("address"):
        extra = [first("address4"), first("address5")]
    else:
        extra = [first("address_tail")]
    address = " ".join(p for p in [address, *extra] if p)
    postal = first("postal").lstrip("〒").strip()
    if postal and address:
        address = f"〒{postal} {address}"
    elif postal:
        address = f"〒{postal}"

    return Contact(
        source=source,
        row=row_no,
        company=first("company"),
        department=first("department"),
        title=first("title"),
        name=first("name")
        or join_name(family, given, first("middle")),
        kana=first("kana") or join_name(first("family_kana"), first("given_kana")),
        email=emails[0] if emails else "",
        phone=first("phone"),
        mobile=first("mobile"),
        address=address,
        owner=re.sub(r"\s", "", first("owner")),
        category=trade.group(1).strip() if trade else "",
        emails=emails,
        exchanged_on=_parse_date(first("exchanged_on")),
    )


def read_source(path: Path, source: str, fix_swapped: bool = False) -> SourceFile:
    try:
        table = _read_table(path)
    except FileNotFoundError:
        raise InputError(f"ファイルが見つかりません: {path}") from None
    except (csv.Error, xlrd.XLRDError, BadZipFile, InvalidFileException) as error:
        raise InputError(f"{path.name}: 読み込めません（{error}）") from None
    if not table:
        raise InputError(f"{path.name}: ファイルが空です。")

    header = table[0]
    positions: dict[str, int] = {}
    for index, title in enumerate(header):
        positions.setdefault(header_key(title), index)
    columns = {
        key: [positions[k] for k in map(header_key, names) if k in positions]
        for key, names in _COLUMNS[source].items()
    }
    has_name = columns.get("name") or columns["family"] or columns["given"]
    if not has_name or not (columns["company"] or columns["email"]):
        raise InputError(
            f"{path.name}: {source}のCSVとして必要な列（氏名と、会社名またはメール）が"
            f"見つかりません。\n  ファイルの列名: {'、'.join(header)}"
        )

    warnings = []
    labels = {"company": "会社名", "email": "メール", "phone": "電話", "mobile": "携帯"}
    missing = [label for key, label in labels.items() if not columns[key]]
    if missing:
        warnings.append(f"{path.name}: 対応する列がない項目: {'、'.join(missing)}")

    rows, contacts = [], []
    swapped = 0
    for row_no, row in enumerate(table[1:], start=1):
        if not any(cell.strip() for cell in row):
            continue
        rows.append((row_no, row))
        if len(row) != len(header):
            warnings.append(
                f"{path.name}: {row_no}件目の列数が見出しと異なります。内容を確認してください。"
            )

        def get(key: str) -> list[str]:
            values = (row[i].strip() for i in columns.get(key, []) if i < len(row))
            return [v for v in values if v]

        if any(v.startswith(("（例", "(例")) for v in get("owner")):
            warnings.append(f"{path.name}: {row_no}件目は記入例のため台帳に載せません。")
            continue
        swap = fix_swapped and _is_swapped(get)
        swapped += swap
        contact = _build_contact(source, row_no, get, swap)
        if get("email") and not contact.emails:
            warnings.append(
                f"{path.name}: {row_no}件目のメールは「@」がないため台帳に載せません。"
            )
        if contact.name or contact.company or contact.email:
            contacts.append(contact)
        else:
            warnings.append(
                f"{path.name}: {row_no}件目は氏名・会社名・メールがないため台帳に載せません。"
            )
    if swapped:
        warnings.append(f"{path.name}: {swapped}件の姓と名を入れ替えました。")
    return SourceFile(source, path.name, header, rows, contacts, warnings)
