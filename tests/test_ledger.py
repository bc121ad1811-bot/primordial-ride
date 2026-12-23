import csv
from datetime import date
from pathlib import Path

import pytest
from openpyxl import Workbook, load_workbook

from customer_ledger.cli import main
from customer_ledger.matching import integrate
from customer_ledger.normalize import company_key, kana_key, phone_key
from customer_ledger.readers import OUTLOOK, SANSAN, Contact, InputError, read_source

SAMPLES = Path(__file__).parent.parent / "samples"
SANSAN_CSV = SAMPLES / "sansan_sample.csv"
OUTLOOK_CSV = SAMPLES / "outlook_sample.csv"


def contact(source=SANSAN, row=1, email="", **values):
    emails = [email] if email else []
    return Contact(source=source, row=row, email=email, emails=emails, **values)


def run(output, *extra):
    return main([
        "--sansan", str(SANSAN_CSV), "--outlook", str(OUTLOOK_CSV),
        "--output", str(output), *extra,
    ])


def write_csv(path, rows, encoding="utf-8-sig"):
    with open(path, "w", encoding=encoding, newline="") as f:
        csv.writer(f).writerows(rows)
    return path


@pytest.fixture(scope="module")
def book(tmp_path_factory):
    output = tmp_path_factory.mktemp("out") / "ledger.xlsx"
    assert run(output, "--owners", "担当A,担当B") == 0
    return load_workbook(output)


def ledger_rows(book):
    rows = book["顧客台帳"].iter_rows(values_only=True)
    header = next(rows)
    return [dict(zip(header, r)) for r in rows if r[0] or r[3]]


# --- 比較用のキー ---

def test_keys_ignore_notation_differences():
    assert company_key("㈱サンプル 商事") == company_key("株式会社サンプル商事")
    assert phone_key("+81 3-0000-0001") == phone_key("０３（0000）0001")
    assert kana_key("しけん") == kana_key("ｼｹﾝ")


# --- サンプルからの出力 ---

def test_three_sheets_and_columns(book):
    assert book.sheetnames == ["顧客台帳", "要確認", "取込元データ"]
    assert [c.value for c in book["顧客台帳"][1]] == [
        "会社名", "部署", "役職", "氏名", "フリガナ", "メール", "電話", "携帯", "住所",
        "出典", "顧客区分", "担当者", "最終接触日", "備考",
    ]


def test_sample_is_merged(book):
    rows = ledger_rows(book)
    assert len(rows) == 12
    [taro] = [r for r in rows if r["氏名"] == "架空 太郎"]
    # 名刺交換日が新しい名刺を優先する
    assert (taro["役職"], taro["部署"], taro["出典"]) == ("部長", "営業本部", "両方")
    [hanako] = [r for r in rows if r["氏名"] == "試験 花子"]
    assert (hanako["携帯"], hanako["メール"]) == ("080-0000-0002", "hanako@example.net")
    [jean] = [r for r in rows if r["氏名"] == "Jean Dupont"]
    assert jean["出典"] == "両方"
    [mutsumi] = [r for r in rows if r["氏名"] == "架空 六美"]
    assert mutsumi["住所"] == "〒000-0008 北海道例示市架空条8-8"


def test_management_columns_are_blank_with_validation(book):
    for row in ledger_rows(book):
        assert not any(row[c] for c in ("顧客区分", "担当者", "最終接触日", "備考"))
    rules = {
        str(v.sqref)[0]: (v.type, v.formula1)
        for v in book["顧客台帳"].data_validations.dataValidation
    }
    assert rules["K"] == ("list", '"既存顧客,見込み客,休眠顧客,その他"')
    assert rules["L"] == ("list", '"担当A,担当B"')
    assert rules["M"][0] == "date"


def test_replaced_values_are_kept_as_comment(book):
    sheet = book["顧客台帳"]
    [cell] = [r[2] for r in sheet.iter_rows(min_row=2) if r[3].value == "架空 太郎"]
    assert "Sansan 1件目: 課長" in cell.comment.text


def test_undecided_pairs_are_listed(book):
    rows = list(book["要確認"].iter_rows(min_row=2, values_only=True))
    assert {frozenset((r[4], r[9])) for r in rows} == {
        frozenset(("髙橋 一郎", "高橋 一郎")),
        frozenset(("見本 次郎",)),
        frozenset(("仮名 三郎", "仮名 五子")),
        frozenset(("例田 四郎",)),
    }
    assert book["要確認"].data_validations.dataValidation[0].formula1 == '"同一人物,別人"'


def test_raw_data_is_unchanged(book):
    actual = [
        [v or "" for v in r[1:]] for r in book["取込元データ"].iter_rows(values_only=True)
    ]
    for path, encoding in ((SANSAN_CSV, "utf-8-sig"), (OUTLOOK_CSV, "cp932")):
        with open(path, encoding=encoding, newline="") as f:
            expected = list(csv.reader(f))
        width = len(expected[0])
        start = [r[:width] for r in actual].index(expected[0])
        assert [r[:width] for r in actual[start:start + len(expected)]] == expected


# --- 統合の判定 ---

def test_same_name_and_company_with_different_email_is_not_merged():
    customers, reviews = integrate([
        contact(name="架空 太郎", company="A社", email="a@example.com"),
        contact(OUTLOOK, name="架空 太郎", company="A社", email="b@example.com"),
    ])
    assert (len(customers), len(reviews)) == (2, 1)


def test_blank_email_is_not_assigned_when_two_candidates_exist():
    customers, reviews = integrate([
        contact(row=1, name="架空 太郎", company="A社", email="a@example.com"),
        contact(row=2, name="架空 太郎", company="A社", email="b@example.com"),
        contact(OUTLOOK, name="架空 太郎", company="A社"),
    ])
    assert (len(customers), len(reviews)) == (3, 3)


def test_nameless_contacts_of_one_company_are_only_reviewed():
    customers, reviews = integrate([
        contact(row=1, company="A社"), contact(OUTLOOK, row=1, company="A社"),
        contact(row=2, name="架空 太郎", company="B社"),
        contact(row=3, name="見本 花子", company="B社"),
    ])
    # 氏名のある別人どうし（B社の2名）は候補にしない
    assert (len(customers), len(reviews)) == (4, 1)


def test_groups_joined_by_a_later_contact():
    both = contact(OUTLOOK, name="架空 太郎", email="a@example.com")
    both.emails.append("b@example.com")
    customers, _ = integrate([
        contact(row=1, name="架空 太郎", email="a@example.com"),
        contact(row=2, name="架空 太郎", email="b@example.com"),
        both,
    ])
    assert len(customers) == 1


def test_details_are_not_filled_from_a_previous_company():
    customers, _ = integrate([
        contact(row=1, name="架空 太郎", company="旧社", title="課長", phone="03-0000-0001",
                email="t@example.com", exchanged_on=date(2020, 1, 1)),
        contact(row=2, name="架空 太郎", company="新社", email="t@example.com",
                exchanged_on=date(2026, 1, 1)),
    ])
    [customer] = customers
    assert customer.values["company"] == "新社"
    assert (customer.values["title"], customer.values["phone"]) == ("", "")
    assert customer.alternatives["title"][0][1] == "課長"


# --- 読み込みと安全性 ---

def test_english_outlook_headers(tmp_path):
    path = write_csv(tmp_path / "o.csv", [
        ["First Name", "Last Name", "Company", "E-mail Address", "Mobile Phone"],
        ["Jean", "Dupont", "Example", "j@example.com", "+33 0 00"],
    ])
    [c] = read_source(path, OUTLOOK).contacts
    assert (c.name, c.company, c.email) == ("Jean Dupont", "Example", "j@example.com")


def test_excel_card_list(tmp_path):
    """名刺データに担当者・タグの列を加えて管理しているExcel。"""
    book = Workbook()
    for row in (
        ["名刺保有者又は担当者", "コード", "会社名", "氏名", "郵便番号", "住所(1)", "住所(2)", "タグ"],
        ["（例1）", None, "株式会社記入例", None, None, None, None, None],
        ["担当\u3000花子", 4001, "株式会社サンプル", "架空 太郎", "000-0001",
         "東京都見本区1-1", "見本ビル2F", "【業種04】客先飲食店"],
    ):
        book.active.append(row)
    path = tmp_path / "cards.xlsx"
    book.save(path)
    source = read_source(path, SANSAN)
    [c] = source.contacts
    assert (c.owner, c.category) == ("担当花子", "客先飲食店")
    assert c.address == "〒000-0001 東京都見本区1-1 見本ビル2F"
    assert source.rows[1][1][1] == "4001"

    output = tmp_path / "out.xlsx"
    assert main(["--sansan", str(path), "--outlook", str(OUTLOOK_CSV),
                 "--output", str(output)]) == 0
    rules = {
        str(v.sqref)[0]: v.formula1
        for v in load_workbook(output)["顧客台帳"].data_validations.dataValidation
    }
    assert (rules["K"], rules["L"]) == ('"客先飲食店"', '"担当花子"')


def test_swapped_names_are_fixed_only_on_request(tmp_path):
    path = write_csv(tmp_path / "o.csv", [
        ["姓", "名", "会社名", "電子メールアドレス", "電子メール表示名"],
        ["太郎", "架空", "", "t@example.com", "t@example.com"],
        ["見本", "花子", "", "h@example.com", "見本 花子 様"],
        ["例田", "四郎", "A社", "s@example.com", "s@example.com"],
    ])
    names = [c.name for c in read_source(path, OUTLOOK).contacts]
    assert names == ["太郎 架空", "見本 花子", "例田 四郎"]
    names = [c.name for c in read_source(path, OUTLOOK, fix_swapped=True).contacts]
    assert names == ["架空 太郎", "見本 花子", "例田 四郎"]


def test_unreadable_excel_is_reported(tmp_path):
    for name in ("broken.xls", "broken.xlsx"):
        path = tmp_path / name
        path.write_bytes(b"not excel")
        with pytest.raises(InputError, match="読み込めません"):
            read_source(path, SANSAN)


def test_unknown_headers_are_reported(tmp_path):
    path = write_csv(tmp_path / "x.csv", [["foo", "bar"], ["1", "2"]])
    with pytest.raises(InputError, match="foo、bar"):
        read_source(path, SANSAN)


def test_formula_like_text_stays_text(tmp_path):
    sansan = write_csv(tmp_path / "s.csv", [
        ["会社名", "氏名", "Email", "メモ"],
        ["=1+1", "架空 太郎", "a@example.com", "=HYPERLINK(\"x\")"],
    ])
    output = tmp_path / "out.xlsx"
    assert main(["--sansan", str(sansan), "--outlook", str(OUTLOOK_CSV),
                 "--output", str(output)]) == 0
    book = load_workbook(output)
    assert not any(
        c.data_type == "f" for ws in book for row in ws.iter_rows() for c in row
    )


def test_existing_ledger_is_not_overwritten(tmp_path, capsys):
    output = tmp_path / "ledger.xlsx"
    output.write_text("記入済み", encoding="utf-8")
    assert run(output) == 1
    assert output.read_text(encoding="utf-8") == "記入済み"
    assert "既に存在します" in capsys.readouterr().err
    assert run(output, "--force") == 0
