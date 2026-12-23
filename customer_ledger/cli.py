from __future__ import annotations

import argparse
import sys
from collections import Counter
from pathlib import Path

from .matching import Customer, integrate
from .readers import OUTLOOK, SANSAN, InputError, read_source
from .workbook import build_workbook

DEFAULT_CATEGORIES = ["既存顧客", "見込み客", "休眠顧客", "その他"]


def _choices(value: str) -> list[str]:
    return [v.strip() for v in value.replace("、", ",").split(",") if v.strip()]


def _used(customers: list[Customer], attr: str) -> list[str]:
    """台帳で使われている値を、件数の多い順に返す。"""
    counts = Counter(v for c in customers if (v := c.values[attr]))
    return [value for value, _ in counts.most_common()]


def _parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="python -m customer_ledger",
        description="SansanとOutlookのデータを統合し、Excelの顧客台帳を出力します。",
    )
    parser.add_argument("--sansan", type=Path, required=True, help="Sansanの名刺データ（CSV・Excel）")
    parser.add_argument("--outlook", type=Path, required=True, help="Outlookの連絡先（CSV・Excel）")
    parser.add_argument("--output", type=Path, default=Path("顧客台帳.xlsx"), help="出力先")
    parser.add_argument(
        "--categories", type=_choices,
        help="顧客区分の選択肢（カンマ区切り）。省略時は取込元の業種タグから作る",
    )
    parser.add_argument(
        "--owners", type=_choices,
        help="担当者の選択肢（カンマ区切り）。省略時は取込元の担当者から作る",
    )
    parser.add_argument(
        "--fix-swapped-names", action="store_true",
        help="Outlookで姓と名が逆に登録された行を補正する（条件はREADMEを参照）",
    )
    parser.add_argument("--force", action="store_true", help="既存の出力先を上書きする")
    return parser


def main(argv: list[str] | None = None) -> int:
    args = _parser().parse_args(argv)
    try:
        if args.output.exists() and not args.force:
            raise InputError(
                f"{args.output} は既に存在します。台帳に記入した内容を失わないよう中止しました。"
                "\n別の名前を --output で指定するか、上書きする場合は --force を付けてください。"
            )
        sources = [
            read_source(args.sansan, SANSAN),
            read_source(args.outlook, OUTLOOK, args.fix_swapped_names),
        ]
        customers, reviews = integrate([c for s in sources for c in s.contacts])
        categories = args.categories or _used(customers, "category") or DEFAULT_CATEGORIES
        owners = args.owners or _used(customers, "owner")
        workbook = build_workbook(customers, reviews, sources, categories, owners)
        workbook.save(args.output)
    except (InputError, ValueError, OSError) as error:
        print(f"エラー: {error}", file=sys.stderr)
        return 1

    for source in sources:
        for warning in source.warnings:
            print(f"注意: {warning}", file=sys.stderr)
    if not owners:
        print("注意: 担当者の情報がないため、担当者は自由入力です。", file=sys.stderr)
    counts = "、".join(f"{s.source} {len(s.rows)}件" for s in sources)
    print(f"取込: {counts}")
    print(f"顧客台帳: {len(customers)}件、要確認: {len(reviews)}組")
    print(f"出力: {args.output}")
    return 0
