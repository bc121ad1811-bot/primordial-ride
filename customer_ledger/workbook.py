"""顧客台帳・要確認・取込元データの3シートを持つExcelを作る。"""
from __future__ import annotations

from openpyxl import Workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from .matching import Customer, Review
from .readers import SourceFile

LEDGER, REVIEW, RAW = "顧客台帳", "要確認", "取込元データ"
LEDGER_COLUMNS = [
    ("会社名", "company", 28), ("部署", "department", 20), ("役職", "title", 16),
    ("氏名", "name", 16), ("フリガナ", "kana", 20), ("メール", "email", 32),
    ("電話", "phone", 17), ("携帯", "mobile", 17), ("住所", "address", 46),
    ("出典", None, 10), ("顧客区分", "category", 20), ("担当者", "owner", 14),
    ("最終接触日", None, 14), ("備考", None, 30),
]
REVIEW_FIELDS = [
    ("取込元", None, 18), ("会社名", "company", 26), ("氏名", "name", 16),
    ("メール", "email", 30), ("携帯", "mobile", 17),
]
JUDGEMENTS = ["同一人物", "別人"]
# 手作業で行を追加しても入力規則が効くよう、余裕を持たせる
SPARE_ROWS = 500

_FONT = "Yu Gothic"
_BODY = Font(name=_FONT, size=10)
_HEAD = Font(name=_FONT, size=10, bold=True, color="FFFFFF")
_FILL = PatternFill("solid", fgColor="44546A")
_INPUT_FILL = PatternFill("solid", fgColor="8A6D1D")
_LINE = Border(bottom=Side(style="thin", color="D9D9D9"))


def _put(ws, row: int, column: int, value: str, wrap: bool = False):
    """CSVの値を必ず文字列として書く（電話番号の0落ちと数式の実行を防ぐ）。"""
    cell = ws.cell(row, column)
    if value:
        cell.value = ILLEGAL_CHARACTERS_RE.sub("", value)
        cell.data_type = "s"
        cell.number_format = "@"
    cell.font = _BODY
    cell.alignment = Alignment(vertical="top", wrap_text=wrap)
    return cell


def _head(ws, row: int, titles: list[str], inputs: frozenset[str] = frozenset()):
    for column, title in enumerate(titles, start=1):
        cell = _put(ws, row, column, title)
        cell.font = _HEAD
        cell.fill = _INPUT_FILL if title in inputs else _FILL
        cell.alignment = Alignment(vertical="center")


def _dropdown(ws, column: int, last_row: int, choices: list[str]) -> None:
    formula = ",".join(choices)
    if any("," in c or '"' in c for c in choices) or len(formula) > 255:
        raise ValueError(
            "プルダウンの選択肢は、カンマと引用符を含まず、合計255文字以内にしてください。"
        )
    rule = DataValidation(type="list", formula1=f'"{formula}"', allow_blank=True)
    rule.showErrorMessage = True
    rule.errorTitle = "選択肢にない値です"
    rule.error = "プルダウンから選択してください。"
    letter = get_column_letter(column)
    rule.add(f"{letter}2:{letter}{last_row}")
    ws.add_data_validation(rule)


def _write_ledger(ws, customers, categories, owners) -> None:
    titles = [c[0] for c in LEDGER_COLUMNS]
    _head(ws, 1, titles, frozenset(titles[10:]))
    for row, customer in enumerate(customers, start=2):
        for column, (title, attr, _) in enumerate(LEDGER_COLUMNS, start=1):
            value = customer.values[attr] if attr else ""
            if title == "出典":
                value = customer.source
            cell = _put(ws, row, column, value, wrap=attr in ("company", "address"))
            cell.border = _LINE
            if attr in customer.alternatives:
                lines = [
                    f"{contact.ref}: {text}"
                    for contact, text in customer.alternatives[attr]
                ]
                note = ILLEGAL_CHARACTERS_RE.sub("", "\n".join(["採用しなかった値", *lines]))
                cell.comment = Comment(note, "台帳作成ツール", width=360, height=90)
    last_row = len(customers) + 1
    ws.auto_filter.ref = f"A1:{get_column_letter(len(titles))}{last_row}"
    ws.freeze_panes = "E2"

    limit = last_row + SPARE_ROWS
    _dropdown(ws, titles.index("顧客区分") + 1, limit, categories)
    if owners:
        _dropdown(ws, titles.index("担当者") + 1, limit, owners)
    column = titles.index("最終接触日") + 1
    letter = get_column_letter(column)
    rule = DataValidation(
        type="date", operator="greaterThan", formula1="DATE(2000,1,1)", allow_blank=True
    )
    rule.showErrorMessage = True
    rule.errorTitle = "日付を入力してください"
    rule.error = "例: 2026/12/23"
    rule.add(f"{letter}2:{letter}{limit}")
    ws.add_data_validation(rule)
    for row in range(2, limit + 1):
        ws.cell(row, column).number_format = "yyyy/mm/dd"
    for index, (_, _, width) in enumerate(LEDGER_COLUMNS, start=1):
        ws.column_dimensions[get_column_letter(index)].width = width


def _write_review(ws, reviews: list[Review]) -> None:
    titles = ["No.", "理由"]
    titles += [f"{t}{side}" for side in "AB" for t, _, _ in REVIEW_FIELDS]
    titles.append("判定")
    _head(ws, 1, titles, frozenset(["判定"]))
    for row, review in enumerate(reviews, start=2):
        number = _put(ws, row, 1, "")
        number.value = row - 1
        _put(ws, row, 2, "。".join(review.reasons), wrap=True)
        column = 3
        for customer in (review.left, review.right):
            for _, attr, _ in REVIEW_FIELDS:
                value = (
                    customer.values[attr] if attr
                    else "\n".join(c.ref for c in customer.contacts)
                )
                _put(ws, row, column, value, wrap=True)
                column += 1
        _put(ws, row, column, "")
        for index in range(1, column + 1):
            ws.cell(row, index).border = _LINE
    if reviews:
        _dropdown(ws, len(titles), len(reviews) + 1, JUDGEMENTS)
    else:
        _put(ws, 2, 2, "確認が必要な組み合わせはありません。")
    ws.auto_filter.ref = f"A1:{get_column_letter(len(titles))}{max(len(reviews), 1) + 1}"
    ws.freeze_panes = "C2"
    widths = [6, 44] + [w for _ in "AB" for _, _, w in REVIEW_FIELDS] + [12]
    for index, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(index)].width = width


def _write_raw(ws, sources: list[SourceFile]) -> None:
    row = 1
    for source in sources:
        _put(ws, row, 1, f"{source.source}（{source.filename}、{len(source.rows)}件）")
        ws.cell(row, 1).font = Font(name=_FONT, size=11, bold=True)
        row += 1
        _head(ws, row, ["取込元", *source.header])
        row += 1
        for number, values in source.rows:
            _put(ws, row, 1, f"{source.source} {number}件目")
            for column, value in enumerate(values, start=2):
                _put(ws, row, column, value)
            row += 1
        row += 1
    width = max(len(s.header) for s in sources) + 1
    for index in range(1, width + 1):
        ws.column_dimensions[get_column_letter(index)].width = 18
    ws.freeze_panes = "B1"


def build_workbook(
    customers: list[Customer],
    reviews: list[Review],
    sources: list[SourceFile],
    categories: list[str],
    owners: list[str],
) -> Workbook:
    workbook = Workbook()
    ledger = workbook.active
    ledger.title = LEDGER
    _write_ledger(ledger, customers, categories, owners)
    _write_review(workbook.create_sheet(REVIEW), reviews)
    _write_raw(workbook.create_sheet(RAW), sources)
    for ws in workbook:
        ws.page_setup.orientation = "landscape"
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
    return workbook
