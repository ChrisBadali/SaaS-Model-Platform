"""
SaaS Financial Model — Pure Python calc engine (Phase 1)

Mirrors the subset of SaaS_Financial_Model_v4_2.xlsx needed to drive the
live dashboard: MRR waterfall, customer counts, P&L, cash flow, and the
12 SUMMARY tile KPIs. Returns a JSON-serializable results dict.

Phase 1 scope: aggregate subscription revenue only (no usage, no PS, no
deferred revenue working capital, no tax, no D&A, no debt). These are
intentional simplifications — the downloaded Excel still computes the
full model. Dashboard and Excel will be directionally consistent but
may differ in absolute cash balance once equity raises, SAFEs, or tax
kick in.

This engine is pure-Python, no Excel dependency, deploys anywhere.
"""
from __future__ import annotations

HORIZON = 24  # months


def _get(d: dict, key: str, default=0.0) -> float:
    v = d.get(key, default)
    if v is None or v == "":
        return float(default)
    try:
        return float(v)
    except (TypeError, ValueError):
        return float(default)


def compute(inputs: dict) -> dict:
    """
    Compute the financial model from a flat inputs dict.

    Expected keys (all optional, safe defaults applied):
      opening_mrr, new_mrr_m1, new_mrr_growth_rate,
      expansion_mrr_rate, contraction_mrr_rate, gross_churn_rate,
      reactivation_mrr_m1,
      arpu, arpu_growth_rate,
      target_gross_margin,
      benefits_load, payroll_tax_rate,
      opening_cash, raise_amount, raise_date (ISO) or raise_month (int),
      model_start_date (ISO),
      hires: list of {dept, start_month, base_salary, equity_grant}

    Returns a dict with:
      months: list[int] 1..24
      mrr, arr, new_mrr, churned_mrr, expansion_mrr, contraction_mrr,
      customers, new_customers, churned_customers, arpu,
      revenue, cogs, gross_profit, opex_total,
      opex_rd, opex_sm, opex_cs, opex_ga,
      ebitda, ebitda_margin,
      cash_opening, cash_ending, net_change_in_cash,
      kpis: { ending_arr, ending_mrr, total_customers, arpu_ttm,
              gross_margin_ttm, ebitda_ttm, ending_cash, runway,
              nrr, ltv_cac, cac_payback, rule_of_40, growth_yoy }
    """
    # -- Inputs with defaults --
    opening_mrr = _get(inputs, "opening_mrr", 0)
    new_mrr_m1 = _get(inputs, "new_mrr_m1", 0)
    new_mrr_growth = _get(inputs, "new_mrr_growth_rate", 0)
    exp_rate = _get(inputs, "expansion_mrr_rate", 0)
    contr_rate = _get(inputs, "contraction_mrr_rate", 0)
    churn_rate = _get(inputs, "gross_churn_rate", 0)
    react_m1 = _get(inputs, "reactivation_mrr_m1", 0)

    arpu_m1 = _get(inputs, "arpu", 500) or 500  # guard divide-by-zero
    arpu_growth = _get(inputs, "arpu_growth_rate", 0)

    target_gm = _get(inputs, "target_gross_margin", 0.75)

    benefits = _get(inputs, "benefits_load", 0.17)
    payroll_tax = _get(inputs, "payroll_tax_rate", 0.08)
    fully_loaded = 1 + benefits + payroll_tax

    opening_cash = _get(inputs, "opening_cash", 0)

    raise_amount = _get(inputs, "raise_amount", 0)
    # raise_month: prefer explicit int, else derive from raise_date vs model_start_date
    raise_month = int(_get(inputs, "raise_month", 0))
    if raise_month == 0 and raise_amount > 0:
        raise_month = _derive_raise_month(
            inputs.get("model_start_date"), inputs.get("raise_date")
        )

    hires = inputs.get("hires") or []

    # -- Month-by-month arrays (1-indexed visually, 0-indexed internally) --
    beginning_mrr = [0.0] * HORIZON
    new_mrr = [0.0] * HORIZON
    expansion_mrr = [0.0] * HORIZON
    contraction_mrr = [0.0] * HORIZON
    churned_mrr = [0.0] * HORIZON
    reactivation_mrr = [0.0] * HORIZON
    ending_mrr = [0.0] * HORIZON

    # MRR waterfall — mirrors REV_SUB rows 3-9
    for t in range(HORIZON):
        if t == 0:
            beginning_mrr[t] = opening_mrr
            reactivation_mrr[t] = react_m1
        else:
            beginning_mrr[t] = ending_mrr[t - 1]
            reactivation_mrr[t] = 0.0

        new_mrr[t] = new_mrr_m1 * ((1 + new_mrr_growth) ** t)
        base = beginning_mrr[t]
        expansion_mrr[t] = base * exp_rate
        contraction_mrr[t] = base * contr_rate
        churned_mrr[t] = base * churn_rate

        ending_mrr[t] = (
            base
            + new_mrr[t]
            + expansion_mrr[t]
            - contraction_mrr[t]
            - churned_mrr[t]
            + reactivation_mrr[t]
        )

    arr = [m * 12 for m in ending_mrr]

    # Customers — use fixed arpu_m1 for counts (matches REV_SUB row 13/14/15)
    # ARPU display uses growth for reporting only
    arpu = [arpu_m1 * ((1 + arpu_growth) ** (t / 12)) for t in range(HORIZON)]
    new_customers = [round(new_mrr[t] / arpu_m1) if arpu_m1 else 0 for t in range(HORIZON)]
    churned_customers = [
        round(churned_mrr[t] / arpu_m1) if arpu_m1 else 0 for t in range(HORIZON)
    ]
    opening_customers = round(opening_mrr / arpu_m1) if arpu_m1 else 0
    customers = []
    running = opening_customers
    for t in range(HORIZON):
        running = running + new_customers[t] - churned_customers[t]
        customers.append(running)

    # -- Revenue & COGS --
    revenue = list(ending_mrr)  # simplification: MRR == recognized revenue
    cogs = [r * (1 - target_gm) for r in revenue]
    gross_profit = [r - c for r, c in zip(revenue, cogs)]

    # -- OPEX (headcount-driven; Phase 1 ignores fixed OPEX rows) --
    opex_by_dept = {"R&D": [0.0] * HORIZON, "S&M": [0.0] * HORIZON, "CS": [0.0] * HORIZON, "G&A": [0.0] * HORIZON}
    for h in hires:
        dept = (h.get("dept") or "G&A").strip()
        if dept not in opex_by_dept:
            dept = "G&A"
        start_month = int(h.get("start_month") or 1)
        base_salary = _get(h, "base_salary", 0)
        monthly_cost = (base_salary * fully_loaded) / 12
        for t in range(HORIZON):
            if (t + 1) >= start_month:
                opex_by_dept[dept][t] += monthly_cost

    opex_total = [
        opex_by_dept["R&D"][t] + opex_by_dept["S&M"][t]
        + opex_by_dept["CS"][t] + opex_by_dept["G&A"][t]
        for t in range(HORIZON)
    ]

    # -- P&L --
    ebitda = [gross_profit[t] - opex_total[t] for t in range(HORIZON)]
    ebitda_margin = [
        (ebitda[t] / revenue[t]) if revenue[t] > 0 else 0 for t in range(HORIZON)
    ]

    # -- Cash flow (Phase 1: EBITDA-based, plus lump raise) --
    cash_opening = [0.0] * HORIZON
    cash_ending = [0.0] * HORIZON
    net_change = [0.0] * HORIZON
    for t in range(HORIZON):
        prev = opening_cash if t == 0 else cash_ending[t - 1]
        cash_opening[t] = prev
        raise_in = raise_amount if (raise_month and (t + 1) == raise_month) else 0
        net_change[t] = ebitda[t] + raise_in
        cash_ending[t] = prev + net_change[t]

    # -- KPIs --
    ending_arr = arr[-1]
    ending_mrr_v = ending_mrr[-1]
    total_customers = customers[-1]

    # TTM = last 12 months
    ttm_rev = sum(revenue[-12:])
    ttm_gp = sum(gross_profit[-12:])
    ttm_ebitda = sum(ebitda[-12:])
    arpu_ttm = (sum(arpu[-12:]) / 12) if arpu else 0
    gross_margin_ttm = (ttm_gp / ttm_rev) if ttm_rev > 0 else 0

    ending_cash = cash_ending[-1]

    # Runway — matches CF!D38 logic in v4_2
    last_ebitda = ebitda[-1]
    if ending_cash <= 0:
        runway = "Out of cash"
    elif last_ebitda >= 0:
        runway = "Cash-flow +"
    else:
        runway = ending_cash / (-last_ebitda)

    # NRR (annualized, monthly compounded) — (1 + exp - contr - churn) ^ 12
    nrr_monthly = 1 + exp_rate - contr_rate - churn_rate
    nrr = nrr_monthly ** 12 if nrr_monthly > 0 else 0

    # LTV:CAC — classic formula
    # LTV = (gross_margin * arpu) / monthly_churn  (assumes monthly churn rate > 0)
    # CAC = TTM S&M spend / TTM new customers
    ttm_sm = sum(opex_by_dept["S&M"][-12:])
    ttm_new_customers = sum(new_customers[-12:])
    cac = (ttm_sm / ttm_new_customers) if ttm_new_customers > 0 else 0
    if churn_rate > 0 and arpu_m1 > 0:
        ltv = (target_gm * arpu_m1) / churn_rate
    else:
        ltv = 0
    ltv_cac = (ltv / cac) if cac > 0 else 0

    # CAC payback months = CAC / (gross_margin * arpu)
    denom = target_gm * arpu_m1
    cac_payback = (cac / denom) if denom > 0 else 0

    # Rule of 40 = YoY revenue growth % + TTM EBITDA margin %
    # Growth: compare M24 ARR to M12 ARR
    if len(arr) >= 13 and arr[11] > 0:
        growth_yoy = (arr[-1] - arr[11]) / arr[11]
    else:
        growth_yoy = 0
    ttm_ebitda_margin = (ttm_ebitda / ttm_rev) if ttm_rev > 0 else 0
    rule_of_40 = growth_yoy + ttm_ebitda_margin

    kpis = {
        "ending_arr": ending_arr,
        "ending_mrr": ending_mrr_v,
        "total_customers": total_customers,
        "arpu_ttm": arpu_ttm,
        "gross_margin_ttm": gross_margin_ttm,
        "ebitda_ttm": ttm_ebitda,
        "ending_cash": ending_cash,
        "runway": runway,
        "nrr": nrr,
        "ltv_cac": ltv_cac,
        "cac_payback": cac_payback,
        "rule_of_40": rule_of_40,
        "growth_yoy": growth_yoy,
    }

    return {
        "months": list(range(1, HORIZON + 1)),
        "beginning_mrr": beginning_mrr,
        "new_mrr": new_mrr,
        "expansion_mrr": expansion_mrr,
        "contraction_mrr": contraction_mrr,
        "churned_mrr": churned_mrr,
        "ending_mrr": ending_mrr,
        "arr": arr,
        "arpu": arpu,
        "customers": customers,
        "new_customers": new_customers,
        "churned_customers": churned_customers,
        "revenue": revenue,
        "cogs": cogs,
        "gross_profit": gross_profit,
        "opex_rd": opex_by_dept["R&D"],
        "opex_sm": opex_by_dept["S&M"],
        "opex_cs": opex_by_dept["CS"],
        "opex_ga": opex_by_dept["G&A"],
        "opex_total": opex_total,
        "ebitda": ebitda,
        "ebitda_margin": ebitda_margin,
        "cash_opening": cash_opening,
        "cash_ending": cash_ending,
        "net_change_in_cash": net_change,
        "kpis": kpis,
    }


def _derive_raise_month(model_start: str | None, raise_date: str | None) -> int:
    """Convert raise_date ISO string to a month index relative to model_start."""
    if not model_start or not raise_date:
        return 0
    try:
        from datetime import datetime
        s = datetime.fromisoformat(model_start)
        r = datetime.fromisoformat(raise_date)
        months = (r.year - s.year) * 12 + (r.month - s.month) + 1
        return max(0, min(HORIZON, months))
    except Exception:
        return 0


if __name__ == "__main__":
    # Smoke test with defaults similar to SAMPLE_RESPONSES
    sample = {
        "opening_mrr": 10000,
        "new_mrr_m1": 5000,
        "new_mrr_growth_rate": 0.08,
        "expansion_mrr_rate": 0.05,
        "contraction_mrr_rate": 0.01,
        "gross_churn_rate": 0.015,
        "arpu": 500,
        "arpu_growth_rate": 0.05,
        "target_gross_margin": 0.75,
        "benefits_load": 0.17,
        "payroll_tax_rate": 0.08,
        "opening_cash": 750000,
        "raise_amount": 3000000,
        "raise_month": 9,
        "hires": [
            {"dept": "R&D", "start_month": 1, "base_salary": 190000},
            {"dept": "R&D", "start_month": 1, "base_salary": 150000},
            {"dept": "S&M", "start_month": 3, "base_salary": 170000},
            {"dept": "CS", "start_month": 1, "base_salary": 95000},
            {"dept": "G&A", "start_month": 1, "base_salary": 200000},
        ],
    }
    r = compute(sample)
    k = r["kpis"]
    print(f"M24 ARR:    ${k['ending_arr']:>14,.0f}")
    print(f"M24 MRR:    ${k['ending_mrr']:>14,.0f}")
    print(f"M24 Cash:   ${k['ending_cash']:>14,.0f}")
    print(f"TTM EBITDA: ${k['ebitda_ttm']:>14,.0f}")
    print(f"Gross Margin TTM: {k['gross_margin_ttm']*100:.1f}%")
    print(f"Customers:  {k['total_customers']}")
    print(f"NRR:        {k['nrr']*100:.1f}%")
    print(f"LTV:CAC:    {k['ltv_cac']:.1f}x")
    print(f"Rule of 40: {k['rule_of_40']*100:.1f}%")
    print(f"Runway:     {k['runway']}")
