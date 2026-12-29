"""Dönem ve kaynak bazlı mevzuat kural motoru.

Bu modül mevzuat hükmü veya parasal sınır üretmez. Kuralların resmî
kaynağı, yürürlük tarihi ve doğrulama durumu kaydedilmeden olumlu sonuç vermez.
"""
from dataclasses import dataclass
from datetime import date
from typing import Any, Iterable

VERIFIED_STATUSES = {"Doğrulandı", "Resmî kaynakla doğrulandı"}


@dataclass(frozen=True)
class Rule:
    id: int
    title: str
    refund_type: str
    category: str
    text: str
    source_name: str
    source_url: str
    valid_from: str
    valid_to: str
    verification_status: str
    conditions: dict[str, Any]


@dataclass(frozen=True)
class RuleResult:
    rule_id: int
    status: str
    reason: str


def _date(value: str | date | None) -> date | None:
    if value is None or value == "":
        return None
    if isinstance(value, date):
        return value
    return date.fromisoformat(str(value)[:10])


def active_on(rule: Rule, period_start: str | date, period_end: str | date) -> bool:
    start, end = _date(period_start), _date(period_end)
    if not start or not end or start > end:
        return False
    vf, vt = _date(rule.valid_from), _date(rule.valid_to)
    # The rule must cover the complete queried period, not just overlap it.
    return (vf is not None and vf <= start) and (vt is None or vt >= end)


def evaluate_rule(rule: Rule, refund_type: str, period_start: str | date,
                  period_end: str | date, facts: dict[str, Any]) -> RuleResult:
    if rule.verification_status not in VERIFIED_STATUSES:
        return RuleResult(rule.id, "Kontrol edilmeli",
                          "Kuralın resmî kaynağı ve doğrulama durumu teyit edilmemiş.")
    if not rule.source_name.strip() or not rule.source_url.strip():
        return RuleResult(rule.id, "Kontrol edilmeli",
                          "Resmî kaynak adı veya kaynak bağlantısı eksik.")
    if not rule.valid_from:
        return RuleResult(rule.id, "Kontrol edilmeli",
                          "Yürürlük başlangıç tarihi kaydedilmemiş.")
    if rule.refund_type not in ("Genel", refund_type):
        return RuleResult(rule.id, "Kapsam dışı", "Kural farklı bir iade türü için tanımlanmış.")
    if not active_on(rule, period_start, period_end):
        return RuleResult(rule.id, "Kapsam dışı",
                          "Kural, seçilen dönemin tamamında yürürlükte değil.")
    conditions = rule.conditions or {}
    missing = [key for key in conditions if key not in facts or facts[key] is None]
    if missing:
        return RuleResult(rule.id, "Kontrol edilmeli", "Eksik olgu: " + ", ".join(missing))
    for key, expected in conditions.items():
        actual = facts.get(key)
        if isinstance(expected, dict):
            if "equals" in expected and actual != expected["equals"]:
                return RuleResult(rule.id, "Koşul sağlanmadı", f"{key} değeri eşleşmiyor.")
            if "in" in expected and actual not in expected["in"]:
                return RuleResult(rule.id, "Koşul sağlanmadı", f"{key} izin verilen değerlerde değil.")
            if any(op not in {"equals", "in"} for op in expected):
                return RuleResult(rule.id, "Kontrol edilmeli",
                                  f"{key} için desteklenmeyen koşul var.")
        elif actual != expected:
            return RuleResult(rule.id, "Koşul sağlanmadı", f"{key} koşulu sağlanmadı.")
    return RuleResult(rule.id, "Uygulanabilir",
                      "Kayıtlı kural ve olgular eşleşiyor; mesleki kontrol yine gereklidir.")


def evaluate_rules(rules: Iterable[Rule], refund_type: str, period_start: str,
                   period_end: str, facts: dict[str, Any]) -> list[RuleResult]:
    return [evaluate_rule(r, refund_type, period_start, period_end, facts) for r in rules]
