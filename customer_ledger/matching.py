"""同一人物の統合と、判断できない組み合わせの抽出。

自動で統合するのは次の場合だけとする。
  1. 氏名とメールが一致する。
  2. 氏名と会社名が一致し、メールと携帯に食い違いがない。
それ以外の「同じ人かもしれない」組み合わせは統合せず、要確認に出す。
"""
from __future__ import annotations

from collections import defaultdict
from dataclasses import dataclass, field
from datetime import date
from itertools import combinations
from typing import Callable, Iterable

from .normalize import (
    company_key, email_key, kana_key, name_key, phone_key, text_key,
)
from .readers import OUTLOOK, SANSAN, Contact

FIELDS: dict[str, Callable[[str], str]] = {
    "company": company_key,
    "department": text_key,
    "title": text_key,
    "name": name_key,
    "kana": kana_key,
    "email": email_key,
    "phone": phone_key,
    "mobile": phone_key,
    "address": text_key,
    "owner": name_key,
    "category": text_key,
}
# 勤務先に結び付く項目。別の会社の名刺からは補わない。
_COMPANY_FIELDS = {"department", "title", "email", "phone", "address"}


@dataclass
class Customer:
    contacts: list[Contact]
    values: dict[str, str] = field(default_factory=dict)
    # 採用しなかった、内容の異なる値
    alternatives: dict[str, list[tuple[Contact, str]]] = field(default_factory=dict)

    @property
    def source(self) -> str:
        sources = {c.source for c in self.contacts}
        return "両方" if len(sources) == 2 else sources.pop()


@dataclass
class Review:
    left: Customer
    right: Customer
    reasons: list[str]


def _keys(contacts: Iterable[Contact], attr: str) -> set[str]:
    if attr == "email":
        return {email_key(e) for c in contacts for e in c.emails}
    return {k for c in contacts if (k := FIELDS[attr](getattr(c, attr)))}


def _merge_by_email(contacts: list[Contact]) -> list[list[Contact]]:
    """氏名が同じでメールを共有するものをまとめる。"""
    groups: list[list[Contact]] = []
    index: dict[tuple[str, str], list[Contact]] = {}
    for contact in contacts:
        name = name_key(contact.name)
        keys = [(name, email_key(e)) for e in contact.emails] if name else []
        found = {id(index[k]): index[k] for k in keys if k in index}
        merged = [c for group in found.values() for c in group] + [contact]
        if found:
            groups = [g for g in groups if id(g) not in found]
        for c in merged:
            for e in c.emails if name else []:
                index[(name, email_key(e))] = merged
        groups.append(merged)
    return groups


def _has_conflict(groups: list[list[Contact]]) -> bool:
    for attr in ("email", "mobile"):
        filled = [k for g in groups if (k := _keys(g, attr))]
        if any(a.isdisjoint(b) for a, b in combinations(filled, 2)):
            return True
    return False


def _merge_by_company(groups: list[list[Contact]]) -> list[list[Contact]]:
    """氏名と会社名が同じものを、食い違いがない場合だけまとめる。"""
    buckets: dict[tuple, list[list[Contact]]] = defaultdict(list)
    for position, group in enumerate(groups):
        name = name_key(group[0].name)
        companies = _keys(group, "company")
        if name and len(companies) == 1:
            buckets[(name, *companies)].append(group)
        else:
            buckets[("", position)].append(group)
    result = []
    for bucket in buckets.values():
        if len(bucket) > 1 and not _has_conflict(bucket):
            result.append([c for group in bucket for c in group])
        else:
            result.extend(bucket)
    return result


def _priority(contact: Contact) -> tuple:
    """Sansanの名刺交換日が新しい順、次にOutlook。"""
    exchanged = contact.exchanged_on or date.min
    return (contact.source != SANSAN, -exchanged.toordinal(), contact.row)


def _consolidate(contacts: list[Contact]) -> Customer:
    ordered = sorted(contacts, key=_priority)
    customer = Customer(ordered)
    company = next((c.company for c in ordered if c.company), "")
    for attr, normalize in FIELDS.items():
        chosen = ""
        seen: set[str] = set()
        others = []
        for contact in ordered:
            candidates = (
                contact.emails if attr == "email" else [getattr(contact, attr)]
            )
            same_company = company_key(contact.company) in ("", company_key(company))
            for value in filter(None, candidates):
                key = normalize(value)
                if key in seen:
                    continue
                seen.add(key)
                if not chosen and (same_company or attr not in _COMPANY_FIELDS):
                    chosen = value
                else:
                    others.append((contact, value))
        customer.values[attr] = chosen
        if others:
            customer.alternatives[attr] = others
    return customer


def _find_reviews(customers: list[Customer]) -> list[Review]:
    indexes: dict[str, dict] = {
        k: defaultdict(list) for k in ("email", "mobile", "name", "kana", "company")
    }
    for position, customer in enumerate(customers):
        contacts = customer.contacts
        for attr in ("email", "mobile", "name"):
            for key in _keys(contacts, attr):
                indexes[attr][key].append(position)
        for key in {
            (kana_key(c.kana), company_key(c.company))
            for c in contacts if c.kana and c.company
        }:
            indexes["kana"][key].append(position)
        for key in _keys(contacts, "company"):
            indexes["company"][key].append(position)

    pairs = {
        pair
        for attr, index in indexes.items()
        for positions in index.values()
        for pair in combinations(positions, 2)
        # 会社名だけの一致は、どちらかに氏名がない場合に限って候補とする
        if attr != "company"
        or not all(customers[p].values["name"] for p in pair)
    }
    reviews = []
    for i, j in sorted(pairs):
        left, right = customers[i], customers[j]

        def relation(attr: str) -> str:
            a, b = _keys(left.contacts, attr), _keys(right.contacts, attr)
            if not a or not b:
                return "空欄"
            return "相違" if a.isdisjoint(b) else "一致"

        labels = (
            ("name", "氏名"), ("kana", "フリガナ"), ("company", "会社名"),
            ("email", "メール"), ("mobile", "携帯"),
        )
        found = {label: relation(attr) for attr, label in labels}
        reasons = []
        for status, text in (
            ("一致", "が一致"), ("相違", "が相違"), ("空欄", "が片方または両方空欄"),
        ):
            names = [label for label, value in found.items() if value == status]
            if names:
                reasons.append("・".join(names) + text)
        reviews.append(Review(left, right, reasons))
    return reviews


def integrate(contacts: list[Contact]) -> tuple[list[Customer], list[Review]]:
    ordered = sorted(contacts, key=lambda c: (c.source == OUTLOOK, c.row))
    groups = _merge_by_company(_merge_by_email(ordered))
    customers = [_consolidate(group) for group in groups]
    customers.sort(
        key=lambda c: (
            company_key(c.values["company"]) or "\uffff",
            kana_key(c.values["kana"]) or name_key(c.values["name"]),
        )
    )
    return customers, _find_reviews(customers)
