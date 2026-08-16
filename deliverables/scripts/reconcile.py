#!/usr/bin/env python3
"""Data cleaning, reconciliation, and management report generation."""

from __future__ import annotations

import re
from dataclasses import dataclass
from pathlib import Path

import numpy as np
import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.worksheet.datavalidation import DataValidation

VAT = 1.20
REPORTING_MONTHS = ("2026-06", "2026-07")
ROOT = Path(__file__).resolve().parents[2]
DATA_PATH = ROOT / "data" / "candidate_data.xlsx"
OUTPUT_DIR = ROOT / "deliverables"

BRAND_NORMALIZE = {
    "BR01": "BR-01",
    "br01": "BR-01",
    "br-02": "BR-02",
    "BR 03": "BR-03",
    "Brand-04": "BR-04",
    "BR_05": "BR-05",
}

HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT = Font(color="FFFFFF", bold=True)
TITLE_FONT = Font(bold=True, size=14)


@dataclass
class AuditIssue:
    source: str
    issue_type: str
    row_count: int
    impact: str
    action: str
    details: str = ""


def load_raw() -> dict[str, pd.DataFrame]:
    sheets = ["orders", "sales_1c", "payments", "plan", "expenses", "documents_register", "dictionary"]
    return {s: pd.read_excel(DATA_PATH, sheet_name=s) for s in sheets}


def build_valid_codes(dictionary: pd.DataFrame) -> dict[str, set[str]]:
    return {name: set(grp["code"]) for name, grp in dictionary.groupby("dictionary")}


def normalize_brand(code: str) -> str:
    if pd.isna(code):
        return code
    code = str(code).strip()
    return BRAND_NORMALIZE.get(code, code)


def orders_line_revenue(df: pd.DataFrame) -> pd.Series:
    gross = df["quantity"] * df["list_price"] * (1 - df["discount_pct"])
    return gross / VAT


def run_audit(raw: dict[str, pd.DataFrame]) -> tuple[list[AuditIssue], pd.DataFrame]:
    orders = raw["orders"]
    sales = raw["sales_1c"]
    payments = raw["payments"]
    docs = raw["documents_register"]
    valid = build_valid_codes(raw["dictionary"])
    issues: list[AuditIssue] = []

    dup_mask = orders.duplicated("order_line_id", keep=False)
    dup_count = orders["order_line_id"].duplicated().sum()
    if dup_count:
        dup_rev = sales[sales["order_line_id"].isin(orders.loc[dup_mask, "order_line_id"].unique())][
            "revenue_ex_vat"
        ].sum()
        issues.append(
            AuditIssue(
                "orders",
                "Дубли order_line_id",
                int(dup_count),
                f"Завышение выручки при join до {dup_rev:,.2f} ex VAT",
                "Дедупликация: keep first по order_line_id",
                ", ".join(sorted(orders.loc[dup_mask, "order_line_id"].unique())),
            )
        )

    invalid_brand = orders[
        ~orders["brand_code"].apply(
            lambda x: bool(re.match(r"^BR-\d{2}$", str(x) if pd.notna(x) else ""))
        )
    ]
    if len(invalid_brand):
        issues.append(
            AuditIssue(
                "orders",
                "Некорректные brand_code",
                len(invalid_brand),
                "Строки не попадают в разрез по бренду",
                "Нормализация по справочнику dictionary",
                ", ".join(sorted(invalid_brand["brand_code"].unique())),
            )
        )

    null_sku = orders["sku_code"].isna().sum()
    if null_sku:
        issues.append(
            AuditIssue(
                "orders",
                "Пропуски sku_code",
                int(null_sku),
                "Невозможна детализация SKU",
                "Flag + запрос к источнику",
            )
        )

    bad_qty = (orders["quantity"] <= 0).sum()
    if bad_qty:
        issues.append(
            AuditIssue(
                "orders",
                "quantity <= 0",
                int(bad_qty),
                "Искажение сумм позиций",
                "Исключить из признанной выручки",
            )
        )

    manual = sales[~sales["order_line_id"].isin(orders["order_line_id"])]
    if len(manual):
        issues.append(
            AuditIssue(
                "sales_1c",
                "Строки без orders (MANUAL)",
                len(manual),
                f"+{manual['revenue_ex_vat'].sum():,.2f} ex VAT только в 1С",
                "Отразить в мосте корректировок к 1С",
                ", ".join(manual["order_line_id"].tolist()),
            )
        )

    sales_by_order = sales.groupby("order_id").agg(realization_date=("realization_date", "max")).reset_index()
    pay_linked = payments.merge(sales_by_order, on="order_id", how="left")
    orphan = pay_linked[pay_linked["realization_date"].isna()]
    if len(orphan):
        issues.append(
            AuditIssue(
                "payments",
                "Операции без связи с sales_1c",
                len(orphan),
                f"Gross {orphan['amount'].sum():,.2f}; не включать в P&L без привязки",
                "Сверка с источником; orphan-реестр",
            )
        )

    dup_pay = payments.groupby(["order_id", "operation_type", "amount"]).filter(lambda x: len(x) > 1)
    if len(dup_pay):
        issues.append(
            AuditIssue(
                "payments",
                "Потенциальные дубли SALE",
                len(dup_pay),
                f"Gross {dup_pay['amount'].sum():,.2f}",
                "Дедуп по operation_id + бизнес-проверка",
                ", ".join(dup_pay["operation_id"].tolist()),
            )
        )

    delivered = set(orders.loc[orders["order_status"] == "DELIVERED", "order_id"])
    sale_orders = set(payments.loc[payments["operation_type"] == "SALE", "order_id"])
    no_sale = delivered - sale_orders
    if no_sale:
        issues.append(
            AuditIssue(
                "orders/payments",
                "DELIVERED без SALE",
                len(no_sale),
                "Неполная фиксация оплат",
                "Контроль SLA маркетплейсов",
                ", ".join(sorted(no_sale)),
            )
        )

    timing = pay_linked.merge(sales.groupby("order_id")["brand_code"].first().reset_index(), on="order_id", how="left")
    timing["real_month"] = pd.to_datetime(timing["realization_date"]).dt.to_period("M")
    timing_rows = timing[
        (timing["real_month"] == pd.Period("2026-07", "M"))
        & (timing["operation_date"] >= pd.Timestamp("2026-08-01"))
    ]
    if len(timing_rows):
        issues.append(
            AuditIssue(
                "payments",
                "Timing: реализация июль / оплата август",
                len(timing_rows),
                f"{timing_rows['amount'].sum() / VAT:,.2f} ex VAT — не ошибка данных",
                "Отделить в мосте сверки",
            )
        )

    missing_docs = docs[(docs["expected"]) & (~docs["received"])]
    for _, row in missing_docs.iterrows():
        period = pd.Timestamp(row["period"]).strftime("%Y-%m")
        issues.append(
            AuditIssue(
                "documents_register",
                "Отсутствующий документ",
                1,
                f"Период {period}, {row['legal_entity_code']}",
                "Запросить у контрагента / блокер закрытия",
                str(row["document_type"]),
            )
        )

    for col, dict_name in [("brand_code", "brand_code"), ("channel_code", "channel_code")]:
        if dict_name in valid:
            bad = orders[~orders[col].isin(valid[dict_name])]
            if len(bad) and col == "channel_code":
                issues.append(
                    AuditIssue(
                        "orders",
                        f"Нарушение справочника {col}",
                        len(bad),
                        "Некорректная аналитика",
                        "Нормализация / reject",
                    )
                )

    registry = pd.DataFrame([i.__dict__ for i in issues])
    return issues, registry


def clean_orders(orders: pd.DataFrame) -> pd.DataFrame:
    df = orders.copy()
    df["brand_code_raw"] = df["brand_code"]
    df["brand_code"] = df["brand_code"].apply(normalize_brand)
    df["line_revenue_ex_vat"] = orders_line_revenue(df)
    df["line_gross_before_discount"] = df["quantity"] * df["list_price"]
    df["line_gross_after_discount"] = df["quantity"] * df["list_price"] * (1 - df["discount_pct"])
    df = df.drop_duplicates("order_line_id", keep="first")
    df["is_recognized"] = (df["order_status"] == "DELIVERED") & (df["quantity"] > 0)
    return df


def enrich_payments(payments: pd.DataFrame, sales: pd.DataFrame) -> pd.DataFrame:
    sales_by_order = sales.groupby("order_id").agg(
        realization_date=("realization_date", "max"),
        brand_code=("brand_code", "first"),
    ).reset_index()
    df = payments.merge(sales_by_order, on="order_id", how="left")
    sign = np.where(df["operation_type"] == "REFUND", -1, 1)
    df["amount_ex_vat"] = sign * df["amount"] / VAT
    df["commission_ex_vat"] = df["commission"] / VAT
    df["real_month"] = pd.to_datetime(df["realization_date"]).dt.to_period("M")
    df["pay_month"] = pd.to_datetime(df["operation_date"]).dt.to_period("M")
    df["is_linked"] = df["realization_date"].notna()
    df["is_timing_diff"] = (
        df["is_linked"]
        & (df["real_month"] == pd.Period("2026-07", "M"))
        & (df["operation_date"] >= pd.Timestamp("2026-08-01"))
    )
    return df


def fact_table(sales: pd.DataFrame, orders_clean: pd.DataFrame) -> pd.DataFrame:
    df = sales.merge(
        orders_clean[
            [
                "order_line_id",
                "order_status",
                "channel_code",
                "line_revenue_ex_vat",
                "line_gross_before_discount",
                "line_gross_after_discount",
            ]
        ],
        on="order_line_id",
        how="left",
    )
    df["month"] = pd.to_datetime(df["realization_date"]).dt.to_period("M").astype(str)
    df["is_manual_1c"] = df["order_line_id"].str.startswith("MANUAL", na=False)
    return df


def reconciliation_july(
    orders_clean: pd.DataFrame, sales: pd.DataFrame, payments_enriched: pd.DataFrame
) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    july = pd.Period("2026-07", "M")
    fact = fact_table(sales, orders_clean)
    fact_j = fact[fact["realization_date"].dt.to_period("M") == july]

    rev_1c = fact_j.groupby("brand_code")["revenue_ex_vat"].sum()
    rev_ord = (
        fact_j.dropna(subset=["line_revenue_ex_vat"]).groupby("brand_code")["line_revenue_ex_vat"].sum()
    )
    manual = fact_j[fact_j["is_manual_1c"]].groupby("brand_code")["revenue_ex_vat"].sum()

    pay_j = payments_enriched[(payments_enriched["real_month"] == july) & payments_enriched["is_linked"]]
    rev_pay = pay_j.groupby("brand_code")["amount_ex_vat"].sum()

    brands = sorted(set(rev_1c.index) | set(rev_ord.index) | set(rev_pay.index))
    rows = []
    for b in brands:
        r1 = float(rev_1c.get(b, 0))
        ro = float(rev_ord.get(b, 0))
        rp = float(rev_pay.get(b, 0))
        rows.append(
            {
                "brand_code": b,
                "sales_1c_ex_vat": r1,
                "orders_ex_vat": ro,
                "payments_ex_vat": rp,
                "delta_orders_vs_1c": ro - r1,
                "delta_orders_pct": (ro - r1) / r1 * 100 if r1 else np.nan,
                "delta_payments_vs_1c": rp - r1,
                "delta_payments_pct": (rp - r1) / r1 * 100 if r1 else np.nan,
                "manual_1c_only": float(manual.get(b, 0)),
            }
        )
    recon = pd.DataFrame(rows)

    # Bridge
    orders_total = fact_j["line_revenue_ex_vat"].fillna(0).sum()
    manual_total = fact_j.loc[fact_j["is_manual_1c"], "revenue_ex_vat"].sum()
    lines_only_1c = fact_j[fact_j["line_revenue_ex_vat"].isna() & ~fact_j["is_manual_1c"]]
    other = fact_j["revenue_ex_vat"].sum() - orders_total - manual_total
    bridge = pd.DataFrame(
        [
            {"step": "Orders revenue (deduped, matched lines)", "amount_ex_vat": orders_total},
            {"step": "+ Manual 1C entries (no orders)", "amount_ex_vat": manual_total},
            {"step": "+/- Other line-level differences", "amount_ex_vat": other},
            {"step": "= sales_1c fact (July)", "amount_ex_vat": fact_j["revenue_ex_vat"].sum()},
        ]
    )
    disc = fact_j.copy()
    disc["delta_line"] = disc["revenue_ex_vat"] - disc["line_revenue_ex_vat"].fillna(0)
    disc = disc[disc["delta_line"].abs() > 0.01].sort_values("delta_line", key=abs, ascending=False)
    disc_cols = [
        "order_line_id",
        "order_id",
        "brand_code",
        "revenue_ex_vat",
        "line_revenue_ex_vat",
        "delta_line",
        "is_manual_1c",
    ]
    return recon, bridge, disc[disc_cols]

def pnl_table(
    fact: pd.DataFrame,
    payments_enriched: pd.DataFrame,
    expenses: pd.DataFrame,
    plan: pd.DataFrame,
) -> pd.DataFrame:
    months = sorted(fact["month"].unique())
    brands = sorted(fact["brand_code"].unique())
    rows = []
    for month in months:
        for brand in brands:
            f = fact[(fact["month"] == month) & (fact["brand_code"] == brand)]
            if f.empty:
                continue
            revenue = f["revenue_ex_vat"].sum()
            cogs = f["cogs"].sum()
            gross = revenue - cogs
            units = f["quantity"].sum()
            orders_cnt = f["order_id"].nunique()
            avg_check = revenue / orders_cnt if orders_cnt else np.nan
            avg_price = revenue / units if units else np.nan
            before = f["line_gross_before_discount"].fillna(0).sum() / VAT
            after = f["line_gross_after_discount"].fillna(f["revenue_ex_vat"]).sum() / VAT
            if before > 0:
                avg_discount = 1 - after / before
            else:
                avg_discount = np.nan

            p = pd.Period(month)
            comm = payments_enriched[
                (payments_enriched["real_month"] == p)
                & (payments_enriched["brand_code"] == brand)
                & payments_enriched["is_linked"]
            ]["commission_ex_vat"].sum()

            exp = expenses[
                (expenses["month"].dt.to_period("M").astype(str) == month) & (expenses["brand_code"] == brand)
            ]
            opex = exp["amount_ex_vat"].sum()
            opex_by_type = exp.groupby("expense_type")["amount_ex_vat"].sum().to_dict()

            pl = plan[
                (plan["month"].dt.to_period("M").astype(str) == month) & (plan["brand_code"] == brand)
            ]
            plan_rev = pl["revenue_plan_ex_vat"].sum()
            plan_ord = pl["orders_plan"].sum()

            rows.append(
                {
                    "month": month,
                    "brand_code": brand,
                    "in_reporting_period": month in REPORTING_MONTHS,
                    "revenue_ex_vat": revenue,
                    "unique_orders": orders_cnt,
                    "units": units,
                    "avg_check": avg_check,
                    "avg_price": avg_price,
                    "avg_discount": avg_discount,
                    "discount_before_ex_vat": before,
                    "discount_after_ex_vat": after,
                    "cogs": cogs,
                    "gross_profit": gross,
                    "gross_margin": gross / revenue if revenue else np.nan,
                    "commission_ex_vat": comm,
                    "opex_total": opex,
                    "opex_logistics": opex_by_type.get("LOGISTICS", 0),
                    "opex_marketing": opex_by_type.get("MARKETING", 0),
                    "opex_payroll": opex_by_type.get("PAYROLL_ALLOC", 0),
                    "opex_other": opex_by_type.get("OTHER_OPEX", 0),
                    "operating_profit": gross - comm - opex,
                    "plan_revenue": plan_rev,
                    "plan_orders": plan_ord,
                    "plan_delta": revenue - plan_rev,
                    "plan_completion_pct": revenue / plan_rev * 100 if plan_rev else np.nan,
                }
            )
    return pd.DataFrame(rows)


def channel_sku_tables(fact: pd.DataFrame, orders_clean: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    ch = fact.copy()
    if "channel_code" not in ch.columns or ch["channel_code"].isna().all():
        ch = ch.merge(orders_clean[["order_line_id", "channel_code"]], on="order_line_id", how="left")
    channel = (
        ch.groupby(["month", "brand_code", "channel_code"])
        .agg(revenue_ex_vat=("revenue_ex_vat", "sum"), units=("quantity", "sum"), orders=("order_id", "nunique"))
        .reset_index()
    )
    sku = (
        fact.groupby(["month", "brand_code", "sku_code"])
        .agg(revenue_ex_vat=("revenue_ex_vat", "sum"), units=("quantity", "sum"))
        .reset_index()
        .sort_values(["month", "brand_code", "revenue_ex_vat"], ascending=[True, True, False])
    )
    return channel, sku


def split_pnl(pnl: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    management = pnl[pnl["month"].isin(REPORTING_MONTHS)].drop(columns=["in_reporting_period"]).copy()
    august = pnl[~pnl["month"].isin(REPORTING_MONTHS)].drop(columns=["in_reporting_period"]).copy()
    return management, august


def recognition_rules_table() -> pd.DataFrame:
    return pd.DataFrame(
        [
            {
                "object": "order_status",
                "value": "DELIVERED",
                "revenue_orders": "Включать (line calc ex VAT)",
                "revenue_1c": "Master source; по realization_date",
                "payments": "Ожидается SALE; комиссия по месяцу реализации",
                "reconciliation": "Базовый признанный статус",
            },
            {
                "object": "order_status",
                "value": "CANCELLED",
                "revenue_orders": "Исключать",
                "revenue_1c": "Не должно быть реализации; если есть — ошибка",
                "payments": "SALE не ожидается",
                "reconciliation": "Исключить из признанной выручки",
            },
            {
                "object": "order_status",
                "value": "RETURNED",
                "revenue_orders": "Исключать",
                "revenue_1c": "Не признавать; проверить наличие реализации",
                "payments": "REFUND со знаком минус ex VAT",
                "reconciliation": "Netting через payments",
            },
            {
                "object": "order_status",
                "value": "IN_TRANSIT",
                "revenue_orders": "Не включать в факт",
                "revenue_1c": "Не признавать до DELIVERED",
                "payments": "SALE не ожидается",
                "reconciliation": "WIP; не в P&L",
            },
            {
                "object": "operation_type",
                "value": "SALE",
                "revenue_orders": "—",
                "revenue_1c": "—",
                "payments": "amount/1.20 → ex VAT",
                "reconciliation": "Сверка с orders/1C по order_id",
            },
            {
                "object": "operation_type",
                "value": "REFUND",
                "revenue_orders": "—",
                "revenue_1c": "—",
                "payments": "−amount/1.20",
                "reconciliation": "Уменьшает payment bucket",
            },
            {
                "object": "period_rule",
                "value": "realization_date",
                "revenue_orders": "Для сверки — join к sales_1c",
                "revenue_1c": "Определяет месяц P&L",
                "payments": "Месяц = realization связанного заказа",
                "reconciliation": "Не использовать operation_date для выручки",
            },
            {
                "object": "period_rule",
                "value": "Aug payment / Jul real",
                "revenue_orders": "—",
                "revenue_1c": "В выручку июля",
                "payments": "В bucket июля по real_month",
                "reconciliation": "TIMING: не ошибка; cash ≠ accrual",
            },
        ]
    )


def build_timing_vs_errors(
    orders_clean: pd.DataFrame,
    sales: pd.DataFrame,
    payments_enriched: pd.DataFrame,
    fact: pd.DataFrame,
) -> tuple[pd.DataFrame, pd.DataFrame]:
    july = pd.Period("2026-07", "M")
    fact_j = fact[fact["realization_date"].dt.to_period("M") == july]
    details: list[dict] = []

    timing = payments_enriched[payments_enriched["is_timing_diff"]]
    for _, r in timing.iterrows():
        details.append(
            {
                "classification": "TIMING",
                "issue_type": "Реализация июль / оплата август",
                "order_id": r["order_id"],
                "reference": r["operation_id"],
                "brand_code": r["brand_code"],
                "realization_date": r["realization_date"],
                "operation_date": r["operation_date"],
                "amount_ex_vat": r["amount_ex_vat"],
                "comment": "Не ошибка данных; cash vs accrual",
            }
        )

    manual = fact_j[fact_j["is_manual_1c"]]
    for _, r in manual.iterrows():
        details.append(
            {
                "classification": "DATA_ERROR",
                "issue_type": "MANUAL 1C без orders",
                "order_id": r["order_id"],
                "reference": r["order_line_id"],
                "brand_code": r["brand_code"],
                "realization_date": r["realization_date"],
                "operation_date": pd.NaT,
                "amount_ex_vat": r["revenue_ex_vat"],
                "comment": "Объясняет orders < 1C",
            }
        )

    disc = fact_j.copy()
    disc["delta_line"] = disc["revenue_ex_vat"] - disc["line_revenue_ex_vat"].fillna(0)
    line_err = disc[(disc["delta_line"].abs() > 0.01) & (~disc["is_manual_1c"])]
    for _, r in line_err.iterrows():
        details.append(
            {
                "classification": "DATA_ERROR",
                "issue_type": "Расхождение line calc vs 1C",
                "order_id": r["order_id"],
                "reference": r["order_line_id"],
                "brand_code": r["brand_code"],
                "realization_date": r["realization_date"],
                "operation_date": pd.NaT,
                "amount_ex_vat": r["delta_line"],
                "comment": "Проверить цену/скидку/дубли",
            }
        )

    dup_pay = payments_enriched[
        payments_enriched.duplicated(subset=["order_id", "operation_type", "amount"], keep=False)
        & (payments_enriched["operation_type"] == "SALE")
    ]
    for _, r in dup_pay.iterrows():
        details.append(
            {
                "classification": "DATA_ERROR",
                "issue_type": "Дубль SALE",
                "order_id": r["order_id"],
                "reference": r["operation_id"],
                "brand_code": r["brand_code"],
                "realization_date": r["realization_date"],
                "operation_date": r["operation_date"],
                "amount_ex_vat": r["amount_ex_vat"],
                "comment": "Завышает payments",
            }
        )

    orphans = payments_enriched[~payments_enriched["is_linked"]]
    for _, r in orphans.iterrows():
        details.append(
            {
                "classification": "DATA_ERROR",
                "issue_type": "Orphan payment (нет sales_1c)",
                "order_id": r["order_id"],
                "reference": r["operation_id"],
                "brand_code": np.nan,
                "realization_date": pd.NaT,
                "operation_date": r["operation_date"],
                "amount_ex_vat": r["amount_ex_vat"],
                "comment": "Не включать в P&L без привязки",
            }
        )

    delivered = set(orders_clean.loc[orders_clean["order_status"] == "DELIVERED", "order_id"])
    sale_orders = set(payments_enriched.loc[payments_enriched["operation_type"] == "SALE", "order_id"])
    for oid in sorted(delivered - sale_orders):
        o = orders_clean[orders_clean["order_id"] == oid].iloc[0]
        details.append(
            {
                "classification": "DATA_ERROR",
                "issue_type": "DELIVERED без SALE",
                "order_id": oid,
                "reference": o["order_line_id"],
                "brand_code": o["brand_code"],
                "realization_date": pd.NaT,
                "operation_date": pd.NaT,
                "amount_ex_vat": np.nan,
                "comment": "Блокер контроля оплат",
            }
        )

    detail_df = pd.DataFrame(details)
    if detail_df.empty:
        summary_df = pd.DataFrame(columns=["classification", "issue_type", "items", "amount_ex_vat"])
    else:
        summary_df = (
            detail_df.groupby(["classification", "issue_type"], dropna=False)
            .agg(items=("reference", "count"), amount_ex_vat=("amount_ex_vat", "sum"))
            .reset_index()
            .sort_values(["classification", "issue_type"])
        )

    totals = pd.DataFrame(
        [
            {
                "classification": "TIMING",
                "issue_type": "ИТОГО timing (не ошибка)",
                "items": len(timing),
                "amount_ex_vat": timing["amount_ex_vat"].sum(),
            },
            {
                "classification": "DATA_ERROR",
                "issue_type": "ИТОГО ошибки данных",
                "items": len(detail_df[detail_df["classification"] == "DATA_ERROR"]),
                "amount_ex_vat": detail_df.loc[detail_df["classification"] == "DATA_ERROR", "amount_ex_vat"].sum(),
            },
            {
                "classification": "RECON_GAP",
                "issue_type": "payments vs 1C (июль)",
                "items": np.nan,
                "amount_ex_vat": payments_enriched.loc[
                    (payments_enriched["real_month"] == july) & payments_enriched["is_linked"], "amount_ex_vat"
                ].sum()
                - fact_j["revenue_ex_vat"].sum(),
            },
            {
                "classification": "RECON_GAP",
                "issue_type": "orders vs 1C (июль)",
                "items": np.nan,
                "amount_ex_vat": fact_j["line_revenue_ex_vat"].fillna(0).sum() - fact_j["revenue_ex_vat"].sum(),
            },
        ]
    )
    summary_df = pd.concat([summary_df, totals], ignore_index=True)
    return summary_df, detail_df


def style_header(ws, row: int = 1) -> None:
    for cell in ws[row]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def write_df_sheet(wb: Workbook, name: str, df: pd.DataFrame, title: str | None = None) -> None:
    export = df.copy()
    for col in export.columns:
        if pd.api.types.is_period_dtype(export[col]):
            export[col] = export[col].astype(str)
    ws = wb.create_sheet(name[:31])
    row = 1
    if title:
        ws.cell(row, 1, title).font = TITLE_FONT
        row = 3
    for r_idx, row_data in enumerate(dataframe_to_rows(export, index=False, header=True), row):
        for c_idx, value in enumerate(row_data, 1):
            ws.cell(r_idx, c_idx, value)
    style_header(ws, row)
    for col in range(1, ws.max_column + 1):
        ws.column_dimensions[get_column_letter(col)].width = 16


def build_dashboard(wb: Workbook, pnl: pd.DataFrame) -> None:
    ws = wb.create_sheet("Dashboard", 0)
    ws["A1"] = "Управленческий отчёт — Dashboard"
    ws["A1"].font = TITLE_FONT
    ws["A2"] = "Отчётный период: июнь–июль 2026 (август — лист PnL_Aug_OOR)"
    ws["A3"] = "Месяц"
    ws["B3"] = "2026-07"
    ws["A4"] = "Бренд"
    ws["B4"] = "ALL"

    dv_month = DataValidation(type="list", formula1='"2026-06,2026-07"', allow_blank=False)
    dv_brand = DataValidation(type="list", formula1='"ALL,BR-01,BR-02,BR-03,BR-04,BR-05"', allow_blank=False)
    ws.add_data_validation(dv_month)
    ws.add_data_validation(dv_brand)
    dv_month.add(ws["B3"])
    dv_brand.add(ws["B4"])

    data_start = 4
    data_end = data_start + len(pnl) - 1

    def col_letter(name: str) -> str:
        idx = list(pnl.columns).index(name) + 1
        return get_column_letter(idx)

    def sumifs(col_name: str) -> str:
        col = col_letter(col_name)
        rng_val = f"PnL!{col}${data_start}:{col}${data_end}"
        rng_month = f"PnL!$A${data_start}:$A${data_end}"
        rng_brand = f"PnL!$B${data_start}:$B${data_end}"
        return (
            f'=IF($B$4="ALL",SUMIFS({rng_val},{rng_month},$B$3),'
            f'SUMIFS({rng_val},{rng_month},$B$3,{rng_brand},$B$4))'
        )

    def weighted_ratio(num_col: str, den_col: str) -> str:
        num = col_letter(num_col)
        den = col_letter(den_col)
        rng_num = f"PnL!{num}${data_start}:{num}${data_end}"
        rng_den = f"PnL!{den}${data_start}:{den}${data_end}"
        rng_month = f"PnL!$A${data_start}:$A${data_end}"
        rng_brand = f"PnL!$B${data_start}:$B${data_end}"
        all_formula = (
            f"SUMIFS({rng_num},{rng_month},$B$3)/SUMIFS({rng_den},{rng_month},$B$3)"
        )
        brand_formula = (
            f"SUMIFS({rng_num},{rng_month},$B$3,{rng_brand},$B$4)"
            f"/SUMIFS({rng_den},{rng_month},$B$3,{rng_brand},$B$4)"
        )
        return f'=IF($B$4="ALL",{all_formula},{brand_formula})'

    metrics: list[tuple[str, str]] = [
        ("Выручка без НДС", sumifs("revenue_ex_vat")),
        ("Уникальные заказы", sumifs("unique_orders")),
        ("Единицы", sumifs("units")),
        ("Средний чек", weighted_ratio("revenue_ex_vat", "unique_orders")),
        ("Средняя цена", weighted_ratio("revenue_ex_vat", "units")),
        (
            "Средняя скидка",
            f"=1-{weighted_ratio('discount_after_ex_vat', 'discount_before_ex_vat').lstrip('=')}",
        ),
        ("Себестоимость", sumifs("cogs")),
        ("Валовая прибыль", sumifs("gross_profit")),
        ("Валовая маржа", weighted_ratio("gross_profit", "revenue_ex_vat")),
        ("Комиссия", sumifs("commission_ex_vat")),
        ("OpEx", sumifs("opex_total")),
        ("Op profit", sumifs("operating_profit")),
        ("План выручки", sumifs("plan_revenue")),
        ("Δ к плану", sumifs("plan_delta")),
        (
            "% выполнения",
            f"=100*{weighted_ratio('revenue_ex_vat', 'plan_revenue').lstrip('=')}",
        ),
    ]

    ws["A6"] = "Показатель"
    ws["B6"] = "Значение"
    style_header(ws, 6)

    for i, (label, formula) in enumerate(metrics, 7):
        ws.cell(i, 1, label)
        ws.cell(i, 2, formula)

    ws.column_dimensions["A"].width = 32
    ws.column_dimensions["B"].width = 18


def build_excel(
    raw: dict[str, pd.DataFrame],
    orders_clean: pd.DataFrame,
    payments_enriched: pd.DataFrame,
    fact: pd.DataFrame,
    registry: pd.DataFrame,
    recon: pd.DataFrame,
    bridge: pd.DataFrame,
    disc: pd.DataFrame,
    pnl: pd.DataFrame,
    pnl_august: pd.DataFrame,
    timing_summary: pd.DataFrame,
    timing_detail: pd.DataFrame,
    recognition_rules: pd.DataFrame,
    channel: pd.DataFrame,
    sku: pd.DataFrame,
    missing_docs: pd.DataFrame,
) -> Path:
    out = OUTPUT_DIR / "management_report.xlsx"
    wb = Workbook()
    wb.remove(wb.active)

    build_dashboard(wb, pnl)
    write_df_sheet(
        wb,
        "PnL",
        pnl,
        "P&L по месяцам и брендам (отчётный период: июнь–июль 2026)",
    )
    if not pnl_august.empty:
        write_df_sheet(
            wb,
            "PnL_Aug_OOR",
            pnl_august,
            "Вне отчётного периода: реализации с realization_date в августе",
        )
    write_df_sheet(wb, "Reconciliation", recon, "Сверка источников — июль 2026")
    write_df_sheet(wb, "Bridge_1C", bridge, "Мост корректировок к 1С — июль")
    write_df_sheet(wb, "Timing_vs_Errors", timing_summary, "Сводка: timing vs ошибки данных — июль")
    write_df_sheet(wb, "Timing_Detail", timing_detail, "Детализация timing vs ошибки")
    write_df_sheet(wb, "Recognition_Rules", recognition_rules, "Правила статусов, отмен и возвратов")
    write_df_sheet(wb, "Discrepancies", disc, "Строки, формирующие расхождения")
    write_df_sheet(wb, "Data_Quality", registry, "Реестр проблем качества данных")
    write_df_sheet(wb, "Missing_Docs", missing_docs, "Отсутствующие документы")
    write_df_sheet(wb, "Aux_Channel", channel)
    write_df_sheet(wb, "Aux_SKU", sku)
    write_df_sheet(wb, "Staging_Orders", orders_clean)
    write_df_sheet(wb, "Staging_Payments", payments_enriched)
    write_df_sheet(wb, "Staging_Fact", fact)

    for sheet_name, key in [
        ("Raw_Orders", "orders"),
        ("Raw_Sales_1c", "sales_1c"),
        ("Raw_Payments", "payments"),
        ("Raw_Plan", "plan"),
        ("Raw_Expenses", "expenses"),
        ("Raw_Documents", "documents_register"),
        ("Raw_Dictionary", "dictionary"),
    ]:
        write_df_sheet(wb, sheet_name, raw[key])

    closing = pd.DataFrame(
        [
            {"item": "Статус закрытия июля 2026", "value": "Закрыт с оговорками"},
            {"item": "Факт выручки ex VAT", "value": pnl.loc[pnl["month"] == "2026-07", "revenue_ex_vat"].sum()},
            {
                "item": "Блокер: missing docs (июль)",
                "value": ", ".join(
                    missing_docs.loc[
                        missing_docs["period"].dt.to_period("M") == pd.Period("2026-07", "M"), "document_type"
                    ].astype(str)
                ),
            },
            {"item": "DELIVERED без SALE", "value": len(set(orders_clean.loc[orders_clean.order_status == 'DELIVERED', 'order_id']) - set(raw['payments'].loc[raw['payments'].operation_type == 'SALE', 'order_id']))},
            {"item": "Timing diff (Jul real / Aug pay) ex VAT", "value": payments_enriched.loc[payments_enriched.is_timing_diff, 'amount_ex_vat'].sum()},
        ]
    )
    write_df_sheet(wb, "Closing_Summary", closing, "Итог закрытия июля")

    wb.save(out)
    return out


def write_registry_md(issues: list[AuditIssue], path: Path) -> None:
    lines = [
        "# Реестр проблем качества данных",
        "",
        "| # | Источник | Тип | Строк | Влияние | Действие |",
        "|---|----------|-----|------:|---------|----------|",
    ]
    for i, issue in enumerate(issues, 1):
        lines.append(
            f"| {i} | {issue.source} | {issue.issue_type} | {issue.row_count} | {issue.impact} | {issue.action} |"
        )
    lines.extend(
        [
            "",
            "## Правила очистки и нормализации",
            "",
            "1. **Дедупликация orders:** `order_line_id` — keep first; дубли помечать в реестре.",
            "2. **Нормализация brand_code:** BR01→BR-01, br-02→BR-02, BR 03→BR-03, Brand-04→BR-04, BR_05→BR-05.",
            "3. **Признанная выручка orders:** только `DELIVERED`, quantity > 0.",
            "4. **Payments:** amount и commission → ex VAT (/1.20); REFUND со знаком минус.",
            "5. **Период P&L и сверки:** месяц `realization_date` из sales_1c; платежи — по месяцу реализации заказа.",
            "6. **Исходные листы не изменяются;** все преобразования — staging-листы.",
            "7. **Timing vs ошибки:** см. листы `Timing_vs_Errors`, `Timing_Detail`, `Recognition_Rules` в Excel.",
            "",
            "## Отсутствующие финансовые документы",
            "",
        ]
    )
    path.write_text("\n".join(lines), encoding="utf-8")


def main() -> None:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    raw = load_raw()
    issues, registry = run_audit(raw)
    orders_clean = clean_orders(raw["orders"])
    payments_enriched = enrich_payments(raw["payments"], raw["sales_1c"])
    fact = fact_table(raw["sales_1c"], orders_clean)
    recon, bridge, disc = reconciliation_july(orders_clean, raw["sales_1c"], payments_enriched)
    pnl_all = pnl_table(fact, payments_enriched, raw["expenses"], raw["plan"])
    pnl, pnl_august = split_pnl(pnl_all)
    timing_summary, timing_detail = build_timing_vs_errors(
        orders_clean, raw["sales_1c"], payments_enriched, fact
    )
    recognition_rules = recognition_rules_table()
    channel, sku = channel_sku_tables(
        fact[fact["month"].isin(REPORTING_MONTHS)], orders_clean
    )
    missing_docs = raw["documents_register"][(raw["documents_register"]["expected"]) & (~raw["documents_register"]["received"])]

    write_registry_md(issues, OUTPUT_DIR / "data_quality_registry.md")
    append_missing_docs(OUTPUT_DIR / "data_quality_registry.md", missing_docs)
    build_excel(
        raw,
        orders_clean,
        payments_enriched,
        fact,
        registry,
        recon,
        bridge,
        disc,
        pnl,
        pnl_august,
        timing_summary,
        timing_detail,
        recognition_rules,
        channel,
        sku,
        missing_docs,
    )
    print(f"Generated {OUTPUT_DIR / 'management_report.xlsx'}")
    print(f"Generated {OUTPUT_DIR / 'data_quality_registry.md'}")


def append_missing_docs(path: Path, missing_docs: pd.DataFrame) -> None:
    lines = [path.read_text(encoding="utf-8")]
    lines.append("| Период | Юрлицо | Тип документа |")
    lines.append("|--------|--------|---------------|")
    for _, row in missing_docs.iterrows():
        period = pd.Timestamp(row["period"]).strftime("%Y-%m")
        lines.append(f"| {period} | {row['legal_entity_code']} | {row['document_type']} |")
    path.write_text("\n".join(lines), encoding="utf-8")


if __name__ == "__main__":
    main()
