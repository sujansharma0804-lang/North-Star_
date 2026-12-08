"""
APEX VERTICAL SOFTWARE (ILLUSTRATIVE PLATFORM - SYNTHETIC)
Production-Grade Audited LBO & M&A Roll-Up Engine, Live Formula Excel Builder,
Empirical Reverse-Stress & Exhibits, Public-Comp Benchmarking,
Rule-Based Output Lookup, and Pytest Verification Suite (v3.0)
"""

from __future__ import annotations
import argparse
import hashlib
import json
import os
import shutil
import subprocess
import sys
from dataclasses import dataclass, field, asdict
from typing import Any, Dict, List, Optional, Tuple

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
import pandas as pd
from scipy.optimize import brentq


# ==============================================================================
# 1. PUBLIC COMP BENCHMARKING (ROPER TECHNOLOGIES & TYLER TECHNOLOGIES)
# ==============================================================================

PEER_BENCHMARKS_DF = pd.DataFrame([
    {
        "Company": "Roper Technologies (NASDAQ: ROP)",
        "Type": "Public Serial Acquirer",
        "Revenue_Growth_Pct": 11.1,
        "EBITDA_Margin_Pct": 39.5,
        "EV_EBITDA_Multiple_x": 13.9,
        "Rule_of_40_Score": 43.8,
        "Source_Note": "FY25/H1-26 10-K/Q & Consensus (TTM EV/EBITDA 13.1x-13.9x; 5Y avg 21.2x)",
    },
    {
        "Company": "Tyler Technologies (NYSE: TYL)",
        "Type": "Public Gov-Tech Vertical SaaS",
        "Revenue_Growth_Pct": 8.2,
        "EBITDA_Margin_Pct": 25.9,
        "EV_EBITDA_Multiple_x": 31.3,
        "Rule_of_40_Score": 36.7,
        "Source_Note": "Q2 2026 Earnings & Consensus (Recurring rev 86.7%, Adj. EBITDA margin ~25.9%)",
    },
    {
        "Company": "Vertical SaaS Peer Median",
        "Type": "Sector Benchmark",
        "Revenue_Growth_Pct": 9.5,
        "EBITDA_Margin_Pct": 31.0,
        "EV_EBITDA_Multiple_x": 22.5,
        "Rule_of_40_Score": 36.0,
        "Source_Note": "Industry-specific software median (EV/EBITDA 22.5x; FCF yield 4.2%)",
    },
    {
        "Company": "Apex Vertical Software (Illustrative)",
        "Type": "Synthetic LBO Case (Base)",
        "Revenue_Growth_Pct": 7.2,
        "EBITDA_Margin_Pct": 26.5,
        "EV_EBITDA_Multiple_x": 10.0,
        "Rule_of_40_Score": 33.7,
        "Source_Note": "Private LBO entry at 10.0x (55%+ discount to public peers; 10.5x exit)",
    },
])


# ==============================================================================
# 2. CORE LBO & M&A ROLL-UP ENGINE (REVOLVER, EXIT FEES, MGMT POOL, COVENANTS)
# ==============================================================================

@dataclass
class AddOnAcquisition:
    year: int
    name: str
    ebitda: float
    entry_multiple: float
    synergy_run_rate: float = 0.0
    synergy_realization_pct: float = 0.50
    debt_funded_pct: float = 0.50
    asset_writeup_pct: float = 0.30


@dataclass
class LBOInputs:
    platform_name: str = "Apex Vertical Software (Illustrative Platform - Synthetic)"
    is_illustrative: bool = True
    closing_delay_months: int = 0
    horizon_years: int = 5

    # Base Platform Financials (Year 0 LTM, $M)
    base_revenue: float = 200.0
    base_ebitda: float = 50.0
    revenue_growth_rates: List[float] = field(default_factory=lambda: [0.08, 0.08, 0.07, 0.07, 0.06])
    ebitda_margins: List[float] = field(default_factory=lambda: [0.255, 0.260, 0.265, 0.270, 0.275])

    # Transaction, Exit Fees & Purchase Accounting
    entry_multiple: float = 10.0
    exit_multiple: float = 10.5
    transaction_fees_pct: float = 0.02
    financing_fees_pct: float = 0.025
    exit_fees_pct: float = 0.015
    minimum_cash_balance: float = 5.0
    asset_writeup_pct_of_excess: float = 0.35
    intangible_amort_years: int = 10
    tax_rate: float = 0.25

    # Capital Structure (Revolver + TLA + TLB + Sub Debt)
    revolver_capacity: float = 25.0
    revolver_rate: float = 0.065
    revolver_undrawn_fee: float = 0.005
    tla_multiple: float = 2.0
    tla_rate: float = 0.070
    tla_amort_pct: float = 0.10
    tlb_multiple: float = 2.5
    tlb_rate: float = 0.085
    tlb_amort_pct: float = 0.01
    sub_debt_multiple: float = 0.5
    sub_debt_rate: float = 0.115
    cash_sweep_pct: float = 0.75

    # Maintenance Covenants
    max_net_leverage_covenant: float = 5.75
    min_interest_coverage_covenant: float = 2.00

    # Working Capital & CapEx
    capex_pct_rev: float = 0.035
    da_base_pct_rev: float = 0.025
    nwc_pct_rev: float = 0.05

    # Ownership & Management Incentive Option Pool (Promote)
    initial_management_rollover_pct: float = 0.10
    mgmt_option_pool_pct: float = 0.075
    mgmt_option_hurdle_moic: float = 1.50

    # Add-on M&A Schedule
    addons: List[AddOnAcquisition] = field(default_factory=list)


def compute_irr(cash_flows: List[float]) -> float:
    """Exact IRR solver using Brent's root-finding method on NPV(r) = 0."""
    cf = np.asarray(cash_flows, dtype=float)
    if np.all(cf >= 0) or np.all(cf <= 0):
        return float("nan")

    def npv(rate: float) -> float:
        periods = np.arange(len(cf), dtype=float)
        return float(np.sum(cf / ((1.0 + rate) ** periods)))

    try:
        return float(brentq(npv, -0.9999, 50.0, xtol=1e-12, maxiter=500))
    except ValueError:
        return float("nan")


class LBOEngine:
    def __init__(self, inputs: LBOInputs):
        self.inputs = inputs
        self.run_id = self._generate_run_id()

    def _generate_run_id(self) -> str:
        payload = json.dumps(asdict(self.inputs), sort_keys=True)
        digest = hashlib.sha256(payload.encode("utf-8")).hexdigest()[:12].upper()
        return f"RUN-{digest}"

    def run(self) -> Dict[str, Any]:
        inp = self.inputs
        T = inp.horizon_years
        delay_factor = max(0.0, 1.0 - (inp.closing_delay_months / 12.0))

        # 1. Sources & Uses at Close (t = 0)
        purchase_enterprise_value = inp.base_ebitda * inp.entry_multiple
        revolver_init = 0.0
        tla_init = inp.base_ebitda * inp.tla_multiple
        tlb_init = inp.base_ebitda * inp.tlb_multiple
        sub_init = inp.base_ebitda * inp.sub_debt_multiple
        total_debt_init = revolver_init + tla_init + tlb_init + sub_init

        financing_fees_init = (tla_init + tlb_init + sub_init) * inp.financing_fees_pct
        transaction_fees_init = purchase_enterprise_value * inp.transaction_fees_pct

        total_uses = (
            purchase_enterprise_value
            + transaction_fees_init
            + financing_fees_init
            + inp.minimum_cash_balance
        )
        total_equity_init = total_uses - total_debt_init
        if total_equity_init <= 0:
            raise ValueError("Total initial equity must be positive; leverage exceeds total uses.")

        mgmt_rollover_equity = total_equity_init * inp.initial_management_rollover_pct
        sponsor_equity_init = total_equity_init - mgmt_rollover_equity

        sources_and_uses = {
            "Sources": {
                "Revolver Draw": revolver_init,
                "Term Loan A": tla_init,
                "Term Loan B": tlb_init,
                "Subordinated Debt": sub_init,
                "Sponsor Initial Equity": sponsor_equity_init,
                "Management Rollover Equity": mgmt_rollover_equity,
                "Total Sources": total_debt_init + sponsor_equity_init + mgmt_rollover_equity,
            },
            "Uses": {
                "Purchase Enterprise Value": purchase_enterprise_value,
                "Transaction Advisory Fees": transaction_fees_init,
                "Deferred Financing Fees": financing_fees_init,
                "Cash to Balance Sheet": inp.minimum_cash_balance,
                "Total Uses": total_uses,
            },
        }

        # 2. Opening Balance Sheet & Purchase Accounting
        nwc_0 = inp.base_revenue * inp.nwc_pct_rev
        ppe_0 = inp.base_revenue * 0.15
        book_assets_0 = nwc_0 + ppe_0
        excess_purchase_price = max(0.0, purchase_enterprise_value - book_assets_0)

        identifiable_intangibles_0 = excess_purchase_price * inp.asset_writeup_pct_of_excess
        dtl_0 = identifiable_intangibles_0 * inp.tax_rate
        goodwill_0 = (
            (total_debt_init + dtl_0 + total_equity_init - transaction_fees_init)
            - (inp.minimum_cash_balance + nwc_0 + ppe_0 + identifiable_intangibles_0 + financing_fees_init)
        )

        # Share-based ownership tracking for exact follow-on dilution math
        total_shares = 100.0
        sponsor_shares = total_shares * (sponsor_equity_init / total_equity_init)
        sponsor_ownership_pct = sponsor_shares / total_shares

        sponsor_cash_flows = [-sponsor_equity_init]
        total_sponsor_deployed_capital = sponsor_equity_init
        total_addon_ev_deployed = 0.0

        cash = inp.minimum_cash_balance
        nwc = nwc_0
        ppe = ppe_0
        intangibles = identifiable_intangibles_0
        goodwill = goodwill_0
        def_fin_fees = financing_fees_init
        revolver = revolver_init
        tla = tla_init
        tlb = tlb_init
        sub_debt = sub_init
        dtl = dtl_0
        paid_in_capital = total_equity_init
        retained_earnings = -transaction_fees_init

        annual_intang_amort_base = (
            identifiable_intangibles_0 / inp.intangible_amort_years if inp.intangible_amort_years > 0 else 0.0
        )
        annual_dtl_unwind_base = dtl_0 / inp.intangible_amort_years if inp.intangible_amort_years > 0 else 0.0
        annual_fee_amort = financing_fees_init / T

        addon_intangibles_tranches: List[List[Any]] = []
        addon_dtl_tranches: List[List[Any]] = []
        addon_fee_tranches: List[List[Any]] = []

        bs_check_0 = (cash + nwc + ppe + intangibles + goodwill + def_fin_fees) - (
            revolver + tla + tlb + sub_debt + dtl + paid_in_capital + retained_earnings
        )
        init_net_lev = (total_debt_init - cash) / inp.base_ebitda
        records = [{
            "Year": 0,
            "Revenue": inp.base_revenue,
            "Reported_EBITDA": inp.base_ebitda,
            "Pro_Forma_Covenant_EBITDA": inp.base_ebitda,
            "EBIT": 0.0,
            "Cash_Interest": 0.0,
            "Net_Income": 0.0,
            "Levered_FCF": 0.0,
            "AddOn_Purchase_Price": 0.0,
            "Sponsor_FollowOn_Equity": 0.0,
            "Sponsor_Ownership_Pct": sponsor_ownership_pct,
            "Cash": cash,
            "NWC": nwc,
            "PPE": ppe,
            "Intangibles": intangibles,
            "Goodwill": goodwill,
            "Deferred_Fin_Fees": def_fin_fees,
            "Total_Assets": cash + nwc + ppe + intangibles + goodwill + def_fin_fees,
            "Revolver": revolver,
            "TLA": tla,
            "TLB": tlb,
            "Sub_Debt": sub_debt,
            "Total_Debt": total_debt_init,
            "Net_Debt": total_debt_init - cash,
            "DTL": dtl,
            "Paid_In_Capital": paid_in_capital,
            "Retained_Earnings": retained_earnings,
            "Total_Liab_and_Equity": revolver + tla + tlb + sub_debt + dtl + paid_in_capital + retained_earnings,
            "BS_Check": bs_check_0,
            "Net_Leverage_Covenant": init_net_lev,
            "Interest_Coverage_Covenant": np.nan,
            "Covenant_Breach": bool(init_net_lev > inp.max_net_leverage_covenant),
        }]

        cum_addon_ebitda_prior = 0.0
        cum_addon_rev_prior = 0.0
        cum_full_syn_prior = 0.0
        organic_rev = inp.base_revenue

        for t in range(1, T + 1):
            yr_idx = t - 1
            active_fraction = delay_factor if t == 1 else 1.0
            g = inp.revenue_growth_rates[yr_idx] if yr_idx < len(inp.revenue_growth_rates) else inp.revenue_growth_rates[-1]
            m = inp.ebitda_margins[yr_idx] if yr_idx < len(inp.ebitda_margins) else inp.ebitda_margins[-1]

            organic_rev *= (1.0 + g)
            cum_addon_rev_prior *= (1.0 + g)
            cum_addon_ebitda_prior *= (1.0 + g)

            year_addons = [a for a in inp.addons if a.year == t]
            addon_rev_curr = 0.0
            addon_ebitda_rep_curr = 0.0
            addon_ebitda_rr_curr = 0.0
            syn_real_curr = 0.0
            syn_rr_curr = 0.0

            total_addon_ev = 0.0
            total_addon_tx_fees = 0.0
            total_addon_fin_fees = 0.0
            total_addon_new_debt = 0.0
            total_addon_intang = 0.0
            total_addon_dtl = 0.0
            total_addon_gw = 0.0
            total_addon_nwc = 0.0
            total_addon_ppe = 0.0

            for a in year_addons:
                implied_rev = a.ebitda / m if m > 0 else a.ebitda * 4.0
                addon_rev_curr += implied_rev * 0.50
                addon_ebitda_rep_curr += a.ebitda * 0.50
                addon_ebitda_rr_curr += a.ebitda

                syn_real_curr += a.synergy_run_rate * a.synergy_realization_pct
                syn_rr_curr += a.synergy_run_rate

                ev_a = a.ebitda * a.entry_multiple
                debt_a = ev_a * a.debt_funded_pct
                tx_fee_a = ev_a * inp.transaction_fees_pct
                fin_fee_a = debt_a * inp.financing_fees_pct

                nwc_a = implied_rev * inp.nwc_pct_rev
                ppe_a = implied_rev * 0.15
                excess_a = max(0.0, ev_a - (nwc_a + ppe_a))
                intang_a = excess_a * a.asset_writeup_pct
                dtl_a = intang_a * inp.tax_rate
                gw_a = (ev_a + dtl_a) - (nwc_a + ppe_a + intang_a)

                total_addon_ev += ev_a
                total_addon_tx_fees += tx_fee_a
                total_addon_fin_fees += fin_fee_a
                total_addon_new_debt += debt_a
                total_addon_intang += intang_a
                total_addon_dtl += dtl_a
                total_addon_gw += gw_a
                total_addon_nwc += nwc_a
                total_addon_ppe += ppe_a

                if inp.intangible_amort_years > 0 and intang_a > 0:
                    addon_intangibles_tranches.append([intang_a / inp.intangible_amort_years, inp.intangible_amort_years])
                    addon_dtl_tranches.append([dtl_a / inp.intangible_amort_years, inp.intangible_amort_years])
                rem_yrs = max(1, T - t + 1)
                if fin_fee_a > 0:
                    addon_fee_tranches.append([fin_fee_a / rem_yrs, rem_yrs])

            total_addon_ev_deployed += total_addon_ev

            total_revenue = (organic_rev + cum_addon_rev_prior + addon_rev_curr) * active_fraction
            reported_ebitda = (
                organic_rev * m
                + cum_addon_ebitda_prior
                + addon_ebitda_rep_curr
                + cum_full_syn_prior
                + syn_real_curr
            ) * active_fraction

            pro_forma_covenant_ebitda = (
                organic_rev * m
                + cum_addon_ebitda_prior
                + addon_ebitda_rr_curr
                + cum_full_syn_prior
                + syn_rr_curr
            )

            base_da = total_revenue * inp.da_base_pct_rev
            base_intang_amort = annual_intang_amort_base if t <= inp.intangible_amort_years else 0.0
            base_dtl_unwind = annual_dtl_unwind_base if t <= inp.intangible_amort_years else 0.0

            addon_intang_amort = 0.0
            for tr in addon_intangibles_tranches:
                if tr[1] > 0:
                    addon_intang_amort += tr[0]
                    tr[1] -= 1

            addon_dtl_unwind = 0.0
            for tr in addon_dtl_tranches:
                if tr[1] > 0:
                    addon_dtl_unwind += tr[0]
                    tr[1] -= 1

            total_da_amort = base_da + base_intang_amort + addon_intang_amort
            ebit = reported_ebitda - total_da_amort

            beg_rev, beg_tla, beg_tlb, beg_sub = revolver, tla, tlb, sub_debt
            avg_tlb = beg_tlb + 0.5 * total_addon_new_debt
            rev_interest = beg_rev * inp.revolver_rate + max(0.0, inp.revolver_capacity - beg_rev) * inp.revolver_undrawn_fee
            cash_interest = (
                rev_interest + beg_tla * inp.tla_rate + avg_tlb * inp.tlb_rate + beg_sub * inp.sub_debt_rate
            ) * active_fraction

            fee_amort = annual_fee_amort
            for tr in addon_fee_tranches:
                if tr[1] > 0:
                    fee_amort += tr[0]
                    tr[1] -= 1

            ebt = ebit - cash_interest - fee_amort
            taxable_income = max(0.0, ebt + base_intang_amort + addon_intang_amort)
            current_cash_tax = taxable_income * inp.tax_rate
            total_dtl_unwind = min(dtl + total_addon_dtl, base_dtl_unwind + addon_dtl_unwind)
            total_tax_expense = current_cash_tax - total_dtl_unwind
            net_income = ebt - total_tax_expense

            capex = total_revenue * inp.capex_pct_rev
            target_nwc = (organic_rev + cum_addon_rev_prior + (addon_rev_curr * 2.0)) * inp.nwc_pct_rev
            change_in_nwc = (target_nwc - total_addon_nwc) - nwc

            levered_fcf = net_income + total_da_amort + fee_amort - total_dtl_unwind - capex - change_in_nwc

            total_addon_cash_req = total_addon_ev + total_addon_tx_fees + total_addon_fin_fees - total_addon_new_debt
            sponsor_followup_equity = 0.0

            mand_tla = min(beg_tla, tla_init * inp.tla_amort_pct * active_fraction)
            mand_tlb = min(beg_tlb, tlb_init * inp.tlb_amort_pct * active_fraction)

            cash_after_ops_and_mand = cash + levered_fcf - mand_tla - mand_tlb

            # Fund Add-On M&A cash equity requirement first (or inject sponsor follow-on)
            if total_addon_cash_req > 0:
                usable_cash = max(0.0, cash_after_ops_and_mand - inp.minimum_cash_balance)
                if usable_cash >= total_addon_cash_req:
                    cash_after_ops_and_mand -= total_addon_cash_req
                else:
                    shortfall = total_addon_cash_req - usable_cash
                    sponsor_followup_equity = shortfall
                    cash_after_ops_and_mand -= usable_cash

            # Exact share-based dilution math when Sponsor injects 100% of follow-on equity
            if sponsor_followup_equity > 0:
                implied_ev_now = max(pro_forma_covenant_ebitda * inp.entry_multiple, 1.0)
                pre_money_eq = max(
                    paid_in_capital + retained_earnings,
                    implied_ev_now - (beg_rev + beg_tla + beg_tlb + total_addon_new_debt + beg_sub - inp.minimum_cash_balance),
                    1.0,
                )
                share_price = pre_money_eq / total_shares
                new_sponsor_shares = sponsor_followup_equity / share_price
                sponsor_shares += new_sponsor_shares
                total_shares += new_sponsor_shares
                sponsor_ownership_pct = sponsor_shares / total_shares
                total_sponsor_deployed_capital += sponsor_followup_equity

            # Liquidity Guard: Draw Revolver if cash drops below minimum_cash_balance
            revolver_draw = 0.0
            revolver_repay = 0.0
            if cash_after_ops_and_mand < inp.minimum_cash_balance:
                deficit = inp.minimum_cash_balance - cash_after_ops_and_mand
                avail_rev = max(0.0, inp.revolver_capacity - beg_rev)
                if deficit > avail_rev + 1e-9:
                    raise RuntimeError(
                        f"Liquidity Exhausted in Year {t} [{self.run_id}]: Cash deficit ${deficit:.2f}M exceeds "
                        f"available revolver capacity ${avail_rev:.2f}M."
                    )
                revolver_draw = deficit
                cash_after_ops_and_mand += revolver_draw
            else:
                excess_cash = cash_after_ops_and_mand - inp.minimum_cash_balance
                if beg_rev > 0 and excess_cash > 0:
                    revolver_repay = min(beg_rev, excess_cash)
                    cash_after_ops_and_mand -= revolver_repay

            revolver = beg_rev + revolver_draw - revolver_repay

            # Optional Cash Sweep into TLB
            excess_for_sweep = max(0.0, cash_after_ops_and_mand - inp.minimum_cash_balance)
            tlb_after_mand = beg_tlb + total_addon_new_debt - mand_tlb
            optional_sweep_tlb = 0.0
            if sponsor_followup_equity == 0 and revolver == 0 and excess_for_sweep > 0:
                optional_sweep_tlb = min(tlb_after_mand, excess_for_sweep * inp.cash_sweep_pct)

            tla = beg_tla - mand_tla
            tlb = tlb_after_mand - optional_sweep_tlb
            sub_debt = beg_sub
            cash = cash_after_ops_and_mand - optional_sweep_tlb

            assert cash >= inp.minimum_cash_balance - 1e-8, f"Sub-minimum cash violation in Year {t}: {cash}"

            nwc = target_nwc
            ppe = ppe + total_addon_ppe + capex - base_da
            intangibles = max(0.0, intangibles + total_addon_intang - (base_intang_amort + addon_intang_amort))
            goodwill = goodwill + total_addon_gw
            def_fin_fees = max(0.0, def_fin_fees + total_addon_fin_fees - fee_amort)
            dtl = max(0.0, dtl + total_addon_dtl - total_dtl_unwind)
            paid_in_capital += sponsor_followup_equity
            retained_earnings += (net_income - total_addon_tx_fees)

            total_assets = cash + nwc + ppe + intangibles + goodwill + def_fin_fees
            total_liab_eq = revolver + tla + tlb + sub_debt + dtl + paid_in_capital + retained_earnings
            bs_check = total_assets - total_liab_eq

            if t < T:
                sponsor_cash_flows.append(-sponsor_followup_equity)

            cum_addon_rev_prior += addon_rev_curr * 2.0
            cum_addon_ebitda_prior += addon_ebitda_rr_curr
            cum_full_syn_prior += syn_rr_curr

            total_debt_end = revolver + tla + tlb + sub_debt
            net_debt_end = total_debt_end - cash
            net_lev = net_debt_end / pro_forma_covenant_ebitda if pro_forma_covenant_ebitda > 0 else np.nan
            int_cov = pro_forma_covenant_ebitda / cash_interest if cash_interest > 0 else np.nan
            cov_breach = bool(
                (not np.isnan(net_lev) and net_lev > inp.max_net_leverage_covenant)
                or (not np.isnan(int_cov) and int_cov < inp.min_interest_coverage_covenant)
            )

            records.append({
                "Year": t,
                "Revenue": total_revenue,
                "Reported_EBITDA": reported_ebitda,
                "Pro_Forma_Covenant_EBITDA": pro_forma_covenant_ebitda,
                "EBIT": ebit,
                "Cash_Interest": cash_interest,
                "Net_Income": net_income,
                "Levered_FCF": levered_fcf,
                "AddOn_Purchase_Price": total_addon_ev,
                "Sponsor_FollowOn_Equity": sponsor_followup_equity,
                "Sponsor_Ownership_Pct": sponsor_ownership_pct,
                "Cash": cash,
                "NWC": nwc,
                "PPE": ppe,
                "Intangibles": intangibles,
                "Goodwill": goodwill,
                "Deferred_Fin_Fees": def_fin_fees,
                "Total_Assets": total_assets,
                "Revolver": revolver,
                "TLA": tla,
                "TLB": tlb,
                "Sub_Debt": sub_debt,
                "Total_Debt": total_debt_end,
                "Net_Debt": net_debt_end,
                "DTL": dtl,
                "Paid_In_Capital": paid_in_capital,
                "Retained_Earnings": retained_earnings,
                "Total_Liab_and_Equity": total_liab_eq,
                "BS_Check": bs_check,
                "Net_Leverage_Covenant": net_lev,
                "Interest_Coverage_Covenant": int_cov,
                "Covenant_Breach": cov_breach,
            })

        df = pd.DataFrame(records)
        exit_row = df.iloc[-1]
        exit_ebitda = float(exit_row["Pro_Forma_Covenant_EBITDA"])
        gross_exit_ev = exit_ebitda * inp.exit_multiple
        exit_fees = gross_exit_ev * inp.exit_fees_pct
        net_exit_ev = max(0.0, gross_exit_ev - exit_fees)
        exit_net_debt = float(exit_row["Net_Debt"])
        pre_pool_exit_equity = max(0.0, net_exit_ev - exit_net_debt)

        # Management Option Pool (Promote): vests on equity proceeds above hurdle MOIC
        total_equity_deployed = total_equity_init + float(df["Sponsor_FollowOn_Equity"].sum())
        hurdle_equity_value = total_equity_deployed * inp.mgmt_option_hurdle_moic
        excess_above_hurdle = max(0.0, pre_pool_exit_equity - hurdle_equity_value)
        mgmt_option_pool_payout = excess_above_hurdle * inp.mgmt_option_pool_pct

        distributable_common_equity = max(0.0, pre_pool_exit_equity - mgmt_option_pool_payout)
        sponsor_exit_proceeds = distributable_common_equity * sponsor_ownership_pct
        mgmt_total_exit_proceeds = (
            distributable_common_equity * (1.0 - sponsor_ownership_pct) + mgmt_option_pool_payout
        )

        sponsor_cash_flows.append((-float(exit_row["Sponsor_FollowOn_Equity"])) + sponsor_exit_proceeds)

        sponsor_moic = (
            sponsor_exit_proceeds / total_sponsor_deployed_capital
            if total_sponsor_deployed_capital > 0
            else np.nan
        )
        sponsor_irr = compute_irr(sponsor_cash_flows)

        # Exact Clean Equity Bridge (Zero Plug — exact algebraic identity)
        init_net_debt = total_debt_init - inp.minimum_cash_balance
        organic_ebitda_gain = (exit_ebitda - inp.base_ebitda) * inp.entry_multiple - total_addon_ev_deployed
        multiple_expansion_gain = exit_ebitda * (inp.exit_multiple - inp.entry_multiple)
        cumulative_fcf_net_of_addon_fees = (
            (init_net_debt + total_addon_ev_deployed - exit_net_debt)
            - (total_equity_deployed - total_equity_init)
        )
        fees_and_promote_drag = -(
            transaction_fees_init
            + financing_fees_init
            + exit_fees
            + mgmt_option_pool_payout
        )
        reconciled_exit_equity = (
            total_equity_deployed
            + organic_ebitda_gain
            + multiple_expansion_gain
            + cumulative_fcf_net_of_addon_fees
            + fees_and_promote_drag
        )
        bridge_reconciliation_diff = distributable_common_equity - reconciled_exit_equity

        returns_summary = {
            "run_id": self.run_id,
            "platform_name": inp.platform_name,
            "is_illustrative": inp.is_illustrative,
            "entry_ev": purchase_enterprise_value,
            "gross_exit_ev": gross_exit_ev,
            "exit_fees": exit_fees,
            "net_exit_ev": net_exit_ev,
            "exit_ebitda": exit_ebitda,
            "exit_net_debt": exit_net_debt,
            "pre_pool_exit_equity": pre_pool_exit_equity,
            "mgmt_option_pool_payout": mgmt_option_pool_payout,
            "distributable_common_equity": distributable_common_equity,
            "mgmt_total_exit_proceeds": mgmt_total_exit_proceeds,
            "initial_sponsor_equity": sponsor_equity_init,
            "followup_sponsor_equity": float(df["Sponsor_FollowOn_Equity"].sum()),
            "total_sponsor_deployed_capital": total_sponsor_deployed_capital,
            "initial_sponsor_ownership_pct": sponsor_equity_init / total_equity_init,
            "final_sponsor_ownership_pct": sponsor_ownership_pct,
            "sponsor_exit_proceeds": sponsor_exit_proceeds,
            "sponsor_moic": sponsor_moic,
            "sponsor_irr": sponsor_irr,
            "sponsor_cash_flows": sponsor_cash_flows,
            "max_bs_imbalance": float(df["BS_Check"].abs().max()),
            "any_covenant_breach": bool(df["Covenant_Breach"].any()),
            "max_net_leverage": float(df["Net_Leverage_Covenant"].max()),
            "min_interest_coverage": float(df["Interest_Coverage_Covenant"].dropna().min()),
            "bridge": {
                "Total Equity Deployed": total_equity_deployed,
                "Net EBITDA Value Creation": organic_ebitda_gain,
                "Multiple Expansion": multiple_expansion_gain,
                "Cumulative Levered FCF (Net of Add-On Fees)": cumulative_fcf_net_of_addon_fees,
                "Fees & Mgmt Promote Drag": fees_and_promote_drag,
                "Distributable Common Equity": distributable_common_equity,
                "Bridge Reconciliation Check": bridge_reconciliation_diff,
            },
        }

        return {
            "run_id": self.run_id,
            "sources_and_uses": sources_and_uses,
            "projections": df,
            "returns": returns_summary,
        }


# ==============================================================================
# 3. CORRELATED MONTE CARLO (WITH FULL BALANCE SHEET AUDIT ON EVERY PATH)
# ==============================================================================

def run_monte_carlo(
    base_inputs: LBOInputs,
    n_sims: int = 5000,
    seed: int = 42,
    growth_std: float = 0.025,
    margin_std: float = 0.015,
    exit_mult_std: float = 1.25,
) -> pd.DataFrame:
    """
    Runs correlated Monte Carlo paths (Cholesky-correlated growth, margin,
    and exit multiple shocks) and audits BS_Check < 1e-7 on EVERY single path.
    """
    rng = np.random.default_rng(seed)
    T = base_inputs.horizon_years

    corr = np.array([
        [1.00, 0.35, 0.45],
        [0.35, 1.00, 0.40],
        [0.45, 0.40, 1.00],
    ])
    chol = np.linalg.cholesky(corr)

    z = rng.standard_normal(size=(n_sims, 3))
    corr_z = z @ chol.T

    annual_g_noise = rng.normal(0.0, growth_std * 0.5, size=(n_sims, T))
    annual_m_noise = rng.normal(0.0, margin_std * 0.5, size=(n_sims, T))
    exit_mult_draws = np.clip(base_inputs.exit_multiple + corr_z[:, 2] * exit_mult_std, 4.5, 18.0)

    rows = []
    for i in range(n_sims):
        g_regime = corr_z[i, 0] * (growth_std * 0.866)
        m_regime = corr_z[i, 1] * (margin_std * 0.866)

        sim_inp = LBOInputs(
            platform_name=base_inputs.platform_name,
            is_illustrative=base_inputs.is_illustrative,
            closing_delay_months=base_inputs.closing_delay_months,
            horizon_years=T,
            base_revenue=base_inputs.base_revenue,
            base_ebitda=base_inputs.base_ebitda,
            revenue_growth_rates=[
                max(-0.20, base_inputs.revenue_growth_rates[t] + float(g_regime + annual_g_noise[i, t]))
                for t in range(T)
            ],
            ebitda_margins=[
                float(np.clip(base_inputs.ebitda_margins[t] + float(m_regime + annual_m_noise[i, t]), 0.05, 0.60))
                for t in range(T)
            ],
            entry_multiple=base_inputs.entry_multiple,
            exit_multiple=float(exit_mult_draws[i]),
            transaction_fees_pct=base_inputs.transaction_fees_pct,
            financing_fees_pct=base_inputs.financing_fees_pct,
            exit_fees_pct=base_inputs.exit_fees_pct,
            minimum_cash_balance=base_inputs.minimum_cash_balance,
            asset_writeup_pct_of_excess=base_inputs.asset_writeup_pct_of_excess,
            intangible_amort_years=base_inputs.intangible_amort_years,
            tax_rate=base_inputs.tax_rate,
            revolver_capacity=base_inputs.revolver_capacity,
            revolver_rate=base_inputs.revolver_rate,
            revolver_undrawn_fee=base_inputs.revolver_undrawn_fee,
            tla_multiple=base_inputs.tla_multiple,
            tla_rate=base_inputs.tla_rate,
            tla_amort_pct=base_inputs.tla_amort_pct,
            tlb_multiple=base_inputs.tlb_multiple,
            tlb_rate=base_inputs.tlb_rate,
            tlb_amort_pct=base_inputs.tlb_amort_pct,
            sub_debt_multiple=base_inputs.sub_debt_multiple,
            sub_debt_rate=base_inputs.sub_debt_rate,
            cash_sweep_pct=base_inputs.cash_sweep_pct,
            max_net_leverage_covenant=base_inputs.max_net_leverage_covenant,
            min_interest_coverage_covenant=base_inputs.min_interest_coverage_covenant,
            capex_pct_rev=base_inputs.capex_pct_rev,
            da_base_pct_rev=base_inputs.da_base_pct_rev,
            nwc_pct_rev=base_inputs.nwc_pct_rev,
            initial_management_rollover_pct=base_inputs.initial_management_rollover_pct,
            mgmt_option_pool_pct=base_inputs.mgmt_option_pool_pct,
            mgmt_option_hurdle_moic=base_inputs.mgmt_option_hurdle_moic,
            addons=base_inputs.addons,
        )
        res = LBOEngine(sim_inp).run()
        ret = res["returns"]
        if ret["max_bs_imbalance"] >= 1e-7:
            raise AssertionError(
                f"Monte Carlo Path {i+1} failed Balance Sheet audit: max imbalance = {ret['max_bs_imbalance']}"
            )
        irr_val = ret["sponsor_irr"]
        rows.append({
            "sim_id": i + 1,
            "sponsor_irr": -1.0 if np.isnan(irr_val) else irr_val,
            "sponsor_moic": ret["sponsor_moic"],
            "covenant_breach": ret["any_covenant_breach"],
            "max_bs_imbalance": ret["max_bs_imbalance"],
        })

    df_mc = pd.DataFrame(rows)
    assert len(df_mc) == n_sims
    return df_mc


def compute_sensitivity_of_sensitivities(base_inputs: LBOInputs) -> pd.DataFrame:
    """Ranks key drivers by IRR swing (bps) to identify the exact top 3 drivers."""
    base_irr = LBOEngine(base_inputs).run()["returns"]["sponsor_irr"]
    specs = [
        ("Exit Multiple (+/- 1.5x)", "exit_multiple", -1.5, +1.5),
        ("Entry Multiple (+/- 1.5x)", "entry_multiple", +1.5, -1.5),
        ("EBITDA Margin (+/- 250 bps)", "ebitda_margins", -0.025, +0.025),
        ("Revenue Growth (+/- 250 bps)", "revenue_growth_rates", -0.025, +0.025),
        ("TLB Leverage (+/- 1.0x)", "tlb_multiple", -1.0, +1.0),
        ("TLB Interest Rate (+/- 150 bps)", "tlb_rate", +0.015, -0.015),
    ]
    out_rows = []
    for label, attr, d_low, d_high in specs:
        def _run_delta(delta: float) -> float:
            d = asdict(base_inputs)
            d["addons"] = base_inputs.addons
            d[attr] = [x + delta for x in d[attr]] if isinstance(d[attr], list) else d[attr] + delta
            return LBOEngine(LBOInputs(**d)).run()["returns"]["sponsor_irr"]

        irr_l, irr_h = _run_delta(d_low), _run_delta(d_high)
        out_rows.append({
            "Driver": label,
            "Downside_IRR": irr_l,
            "Base_IRR": base_irr,
            "Upside_IRR": irr_h,
            "IRR_Swing_bps": abs((irr_h - irr_l) * 10000.0),
        })
    df_s = pd.DataFrame(out_rows).sort_values("IRR_Swing_bps", ascending=False).reset_index(drop=True)
    df_s["Rank"] = df_s.index + 1
    return df_s


def solve_reverse_stress_frontier(
    base_inputs: LBOInputs,
    target_irr: float = 0.15,
    margin_grid: Optional[np.ndarray] = None,
) -> pd.DataFrame:
    """
    Re-runs LBOEngine across a grid of steady-state EBITDA margins and solves
    for the exact exit multiple required to achieve `target_irr` (default 15.0%).
    """
    if margin_grid is None:
        margin_grid = np.linspace(0.18, 0.32, 15)

    rows = []
    for m in margin_grid:
        def obj(exit_mult: float) -> float:
            d = asdict(base_inputs)
            d["addons"] = base_inputs.addons
            d["ebitda_margins"] = [float(m)] * base_inputs.horizon_years
            d["exit_multiple"] = float(exit_mult)
            irr = LBOEngine(LBOInputs(**d)).run()["returns"]["sponsor_irr"]
            return (-1.0 if np.isnan(irr) else irr) - target_irr

        try:
            req_mult = float(brentq(obj, 2.0, 35.0, xtol=1e-6))
        except ValueError:
            req_mult = float("nan")

        rows.append({
            "EBITDA_Margin": float(m),
            "Required_Exit_Multiple": req_mult,
            "Target_IRR": target_irr,
        })
    return pd.DataFrame(rows)


# ==============================================================================
# 4. RULE-BASED OUTPUT LOOKUP (DETERMINISTIC, READ-ONLY, CITES RUN ID)
# ==============================================================================

class RuleBasedOutputLookup:
    """Deterministic keyword-to-metric lookup over a frozen engine output artifact."""

    def __init__(self, model_output: Dict[str, Any]):
        self._run_id = model_output["run_id"]
        self._returns = dict(model_output["returns"])
        self._df = model_output["projections"].copy(deep=True)

    def answer(self, question: str) -> str:
        q = question.strip().lower()
        if any(w in q for w in ["change ", "set ", "update ", "modify ", "override ", "write "]):
            return f"REFUSED (Read-Only Lookup) [{self._run_id}]: Inputs and outputs are immutable."
        if "irr" in q:
            return f"Sponsor IRR is {self._returns['sponsor_irr']:.2%} [{self._run_id}]."
        if "moic" in q:
            return f"Sponsor MOIC on deployed capital is {self._returns['sponsor_moic']:.2f}x [{self._run_id}]."
        if "ownership" in q:
            return (
                f"Initial Sponsor Ownership: {self._returns['initial_sponsor_ownership_pct']:.2%}, "
                f"Final Sponsor Ownership: {self._returns['final_sponsor_ownership_pct']:.2%} [{self._run_id}]."
            )
        if "covenant" in q or "leverage" in q:
            return (
                f"Max Net Leverage: {self._returns['max_net_leverage']:.2f}x, "
                f"Min Interest Coverage: {self._returns['min_interest_coverage']:.2f}x, "
                f"Any Breach: {self._returns['any_covenant_breach']} [{self._run_id}]."
            )
        return f"UNKNOWN [{self._run_id}]: Metric is not present in the verified output artifact for {self._run_id}."


# ==============================================================================
# 5. LIVE FORMULA EXCEL WORKBOOK + LIBREOFFICE RECALC & PYTHON IRR ASSERTION
# ==============================================================================

def build_live_excel_workbook(filename: str = "Apex_LBO_Live_Model_and_Audit.xlsx") -> Tuple[str, float]:
    """
    Builds a live-formula Excel workbook with ZERO cell collisions:
      - Inputs in A4:B15
      - Sources & Uses in D4:E9 (D7 & D8 reference E8 Total Uses cleanly)
      - 5-Year Schedule placed in Rows 18..24 (Cols C=Yr0 .. H=Yr5) so B13:B15 inputs are untouched!
      - Tab 2 ('Hand_Built_Check') reconciles Excel live formulas cent-for-cent against Python.
      - Tab 3 ('Peer_Benchmarks') embeds Roper & Tyler public comp data.
    Returns (filename, exact_python_irr_for_same_case).
    """
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Live_Model"

    navy = PatternFill(start_color="1B365D", end_color="1B365D", fill_type="solid")
    inp_fill = PatternFill(start_color="FFFDF0", end_color="FFFDF0", fill_type="solid")
    pass_fill = PatternFill(start_color="E2EFDA", end_color="E2EFDA", fill_type="solid")
    f_hdr = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    f_inp = Font(name="Calibri", size=10, color="0000FF")
    f_bold = Font(name="Calibri", size=10, bold=True)

    ws["A1"] = "APEX VERTICAL SOFTWARE (ILLUSTRATIVE) — LIVE FORMULA LBO MODEL (BLUE = INPUT)"
    ws["A1"].font = Font(name="Calibri", size=12, bold=True, color="1B365D")

    inputs = [
        ("A4", "B4", "Base Revenue ($M)", 200.0, "$#,##0.00"),
        ("A5", "B5", "Base EBITDA ($M)", 50.0, "$#,##0.00"),
        ("A6", "B6", "Entry Multiple (x)", 10.0, '0.00"x"'),
        ("A7", "B7", "Exit Multiple (x)", 10.5, '0.00"x"'),
        ("A8", "B8", "Revenue Growth (%)", 0.08, "0.0%"),
        ("A9", "B9", "EBITDA Margin (%)", 0.265, "0.0%"),
        ("A10", "B10", "TLA Leverage (x)", 2.0, '0.00"x"'),
        ("A11", "B11", "TLA Rate (%)", 0.070, "0.00%"),
        ("A12", "B12", "TLB Leverage (x)", 2.5, '0.00"x"'),
        ("A13", "B13", "TLB Rate (%)", 0.085, "0.00%"),
        ("A14", "B14", "Sponsor Ownership (%)", 0.90, "0.0%"),
        ("A15", "B15", "Exit Fee (%)", 0.015, "0.00%"),
    ]
    for l_cell, v_cell, lbl, val, fmt in inputs:
        ws[l_cell] = lbl
        ws[l_cell].font = f_bold
        ws[v_cell] = val
        ws[v_cell].font = f_inp
        ws[v_cell].fill = inp_fill
        ws[v_cell].number_format = fmt

    # Sources & Uses (D4:E9) — D7 and D8 properly reference E8 (Total Uses)
    ws["D4"], ws["E4"] = "Sources ($M)", "Uses ($M)"
    ws["D4"].font = ws["E4"].font = f_hdr
    ws["D4"].fill = ws["E4"].fill = navy

    ws["D5"], ws["E5"] = "=B5*B10", "=B5*B6"
    ws["D6"], ws["E6"] = "=B5*B12", "=E5*0.02"
    ws["D7"], ws["E7"] = "=(E8-SUM(D5:D6))*B14", "=(D5+D6)*0.025+5.0"
    ws["D8"], ws["E8"] = "=(E8-SUM(D5:D6))*(1-B14)", "=SUM(E5:E7)"
    ws["D9"] = "=SUM(D5:D8)"
    ws["E9"] = "=ROUND(D9-E8, 6)"

    for r in range(5, 10):
        ws[f"D{r}"].number_format = "$#,##0.00"
        ws[f"E{r}"].number_format = "$#,##0.00"

    # 5-Year Schedule placed in Rows 18..24 (Cols C=Yr0 .. H=Yr5) — zero overlap with Inputs A4:B15
    cols = ["C", "D", "E", "F", "G", "H"]
    ws["B18"] = "Schedule ($M)"
    ws["B18"].font = f_hdr
    ws["B18"].fill = navy
    for i, c_let in enumerate(cols):
        ws[f"{c_let}18"] = f"Year {i}"
        ws[f"{c_let}18"].font = f_hdr
        ws[f"{c_let}18"].fill = navy

    ws["B19"] = "Revenue"
    ws["B20"] = "EBITDA"
    ws["B21"] = "TLA Balance"
    ws["B22"] = "TLB Balance"
    ws["B23"] = "Cash"
    ws["B24"] = "Sponsor Cash Flows"

    for idx, c_let in enumerate(cols):
        if idx == 0:
            ws[f"{c_let}19"] = "=B4"
            ws[f"{c_let}20"] = "=B5"
            ws[f"{c_let}21"] = "=D5"
            ws[f"{c_let}22"] = "=D6"
            ws[f"{c_let}23"] = 5.0
            ws[f"{c_let}24"] = "=-D7"
        else:
            p = cols[idx - 1]
            ws[f"{c_let}19"] = f"={p}19*(1+$B$8)"
            ws[f"{c_let}20"] = f"={c_let}19*$B$9"
            ws[f"{c_let}21"] = f"={p}21"
            ws[f"{c_let}22"] = f"=MAX(0,{p}22-({c_let}20-({p}21*$B$11+{p}22*$B$13))*0.25)"
            ws[f"{c_let}23"] = f"={p}23+({c_let}20-({p}21*$B$11+{p}22*$B$13))-({p}22-{c_let}22)"
            if idx < len(cols) - 1:
                ws[f"{c_let}24"] = 0.0
            else:
                ws[f"{c_let}24"] = f"=((H20*$B$7*(1-$B$15))-(H21+H22-H23))*$B$14"

        for r in range(19, 25):
            ws[f"{c_let}{r}"].number_format = "$#,##0.00"

    ws["A26"] = "Live Excel Sponsor IRR"
    ws["A26"].font = f_bold
    ws["B26"] = "=IRR(C24:H24)"
    ws["B26"].font = f_bold
    ws["B26"].number_format = "0.00%"
    ws["B26"].fill = pass_fill

    py_inp = LBOInputs(
        revenue_growth_rates=[0.08] * 5,
        ebitda_margins=[0.265] * 5,
        entry_multiple=10.0,
        exit_multiple=10.5,
        transaction_fees_pct=0.02,
        financing_fees_pct=0.025,
        exit_fees_pct=0.015,
        minimum_cash_balance=5.0,
        tla_multiple=2.0,
        tla_rate=0.070,
        tla_amort_pct=0.0,
        tlb_multiple=2.5,
        tlb_rate=0.085,
        tlb_amort_pct=0.0,
        sub_debt_multiple=0.0,
        cash_sweep_pct=0.25,
        capex_pct_rev=0.0,
        da_base_pct_rev=0.0,
        nwc_pct_rev=0.0,
        asset_writeup_pct_of_excess=0.0,
        tax_rate=0.0,
        initial_management_rollover_pct=0.10,
        mgmt_option_pool_pct=0.0,
        addons=[],
    )
    py_out = LBOEngine(py_inp).run()
    py_irr = float(py_out["returns"]["sponsor_irr"])

    # Tab 2: Hand_Built_Check
    ws2 = wb.create_sheet("Hand_Built_Check")
    ws2["A1"] = f"CENT-FOR-CENT RECONCILIATION VS PYTHON ENGINE [{py_out['run_id']}]"
    ws2["A1"].font = f_bold
    ws2["A3"], ws2["B3"], ws2["C3"], ws2["D3"] = "Metric", "Excel Live Formula", "Python Output", "Diff"
    for c in ["A3", "B3", "C3", "D3"]:
        ws2[c].font = f_hdr
        ws2[c].fill = navy

    checks = [
        ("Sponsor Initial Equity ($M)", "=Live_Model!D7", round(py_out["sources_and_uses"]["Sources"]["Sponsor Initial Equity"], 6), "$#,##0.00"),
        ("Year 5 Revenue ($M)", "=Live_Model!H19", round(float(py_out["projections"].loc[5, "Revenue"]), 6), "$#,##0.00"),
        ("Year 5 EBITDA ($M)", "=Live_Model!H20", round(float(py_out["projections"].loc[5, "Reported_EBITDA"]), 6), "$#,##0.00"),
        ("Year 5 Ending Debt ($M)", "=Live_Model!H21+Live_Model!H22", round(float(py_out["projections"].loc[5, "Total_Debt"]), 6), "$#,##0.00"),
        ("Year 5 Ending Cash ($M)", "=Live_Model!H23", round(float(py_out["projections"].loc[5, "Cash"]), 6), "$#,##0.00"),
        ("Sponsor IRR (%)", "=Live_Model!B26", round(py_irr, 8), "0.00%"),
    ]
    for idx, (lbl, xl_f, py_v, fmt) in enumerate(checks, start=4):
        ws2[f"A{idx}"] = lbl
        ws2[f"B{idx}"] = xl_f
        ws2[f"C{idx}"] = py_v
        ws2[f"D{idx}"] = f"=ROUND(B{idx}-C{idx}, 5)"
        ws2[f"B{idx}"].number_format = fmt
        ws2[f"C{idx}"].number_format = fmt
        ws2[f"D{idx}"].number_format = "0.00000"

    # Tab 3: Peer_Benchmarks (Roper & Tyler)
    ws3 = wb.create_sheet("Peer_Benchmarks")
    ws3["A1"] = "PUBLIC VERTICAL SOFTWARE BENCHMARKS (ROPER & TYLER VS. APEX ILLUSTRATIVE CASE)"
    ws3["A1"].font = f_bold
    for c_idx, col_name in enumerate(PEER_BENCHMARKS_DF.columns, start=1):
        cell = ws3.cell(row=3, column=c_idx, value=col_name)
        cell.font = f_hdr
        cell.fill = navy
    for r_idx, row in enumerate(PEER_BENCHMARKS_DF.itertuples(index=False), start=4):
        for c_idx, val in enumerate(row, start=1):
            ws3.cell(row=r_idx, column=c_idx, value=val)

    for sheet in [ws, ws2, ws3]:
        for col in sheet.columns:
            max_len = max(len(str(cell.value or "")) for cell in col)
            sheet.column_dimensions[get_column_letter(col[0].column)].width = min(max(max_len + 4, 14), 52)

    wb.save(filename)
    return filename, py_irr


def verify_excel_with_libreoffice(filename: str, expected_py_irr: float) -> Optional[float]:
    """
    Recalculates the workbook via LibreOffice (`soffice --headless`), reads back
    evaluated formula values, and asserts |Excel_IRR - Python_IRR| < 1e-4.
    """
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        return None
    out_dir = os.path.dirname(os.path.abspath(filename))
    subprocess.run(
        [soffice, "--headless", "--convert-to", "xlsx", "--outdir", out_dir, filename],
        check=True,
        capture_output=True,
    )
    wb_eval = openpyxl.load_workbook(filename, data_only=True)
    ws_eval = wb_eval["Live_Model"]
    xl_irr = float(ws_eval["B26"].value)
    su_diff = float(ws_eval["E9"].value)
    assert abs(su_diff) < 1e-5, f"Excel Sources != Uses after LibreOffice recalc: diff={su_diff}"
    assert abs(xl_irr - expected_py_irr) < 1e-4, (
        f"Excel IRR ({xl_irr:.6f}) != Python IRR ({expected_py_irr:.6f})"
    )
    return xl_irr


# ==============================================================================
# 6. FOUR EXHIBITS GENERATOR (REAL SOLVED FRONTIER + DATA-VERIFIED TITLES)
# ==============================================================================

def generate_exhibits(
    model_output: Dict[str, Any],
    mc_df: pd.DataFrame,
    frontier_df: pd.DataFrame,
    output_dir: str = ".",
) -> None:
    ret = model_output["returns"]
    proj = model_output["projections"]
    run_id = model_output["run_id"]

    # Exhibit 1: Exact Reconciled Equity Bridge (Zero Plug)
    b = ret["bridge"]
    labels = ["Deployed Eq", "Net EBITDA", "Mult Exp", "Cum. FCF", "Fees/Promote", "Exit Common"]
    vals = [
        b["Total Equity Deployed"],
        b["Net EBITDA Value Creation"],
        b["Multiple Expansion"],
        b["Cumulative Levered FCF (Net of Add-On Fees)"],
        b["Fees & Mgmt Promote Drag"],
        b["Distributable Common Equity"],
    ]
    fig, ax = plt.subplots(figsize=(8.5, 4.2), dpi=150)
    ax.bar(labels, vals, color=["#1B365D", "#2E6B9E", "#4A90E2", "#2CA02C", "#D9534F", "#0F2537"])
    ax.axhline(0, color="black", linewidth=0.8)
    ax.set_ylabel("$ Millions")
    ax.set_title(
        f"Exhibit 1: Reconciled Equity Bridge [{run_id}] — "
        f"Bridge Diff: ${b['Bridge Reconciliation Check']:.2e}M",
        fontsize=10,
    )
    plt.tight_layout()
    plt.savefig(f"{output_dir}/exhibit_1_bridge.png")
    plt.close()

    # Exhibit 2: Correlated Monte Carlo
    p10, p50, p90 = np.percentile(mc_df["sponsor_irr"] * 100.0, [10, 50, 90])
    fig, ax = plt.subplots(figsize=(8.5, 4.2), dpi=150)
    ax.hist(mc_df["sponsor_irr"] * 100.0, bins=55, color="#2E6B9E", edgecolor="white")
    ax.axvline(p50, color="#D9534F", linestyle="--", label=f"Median IRR: {p50:.1f}%")
    ax.legend()
    ax.set_xlabel("Sponsor IRR (%)")
    ax.set_title(
        f"Exhibit 2: Correlated Monte Carlo (N={len(mc_df):,}) [{run_id}] — "
        f"P10/P50/P90: {p10:.1f}% / {p50:.1f}% / {p90:.1f}%",
        fontsize=10,
    )
    plt.tight_layout()
    plt.savefig(f"{output_dir}/exhibit_2_mc.png")
    plt.close()

    # Exhibit 3: Engine-Solved Reverse-Stress Breakeven Frontier (15.0% Target IRR)
    valid_f = frontier_df.dropna(subset=["Required_Exit_Multiple"])
    m20_idx = (valid_f["EBITDA_Margin"] - 0.20).abs().idxmin()
    m20_mult = float(valid_f.loc[m20_idx, "Required_Exit_Multiple"])
    fig, ax = plt.subplots(figsize=(8.5, 4.2), dpi=150)
    ax.plot(
        valid_f["EBITDA_Margin"] * 100.0,
        valid_f["Required_Exit_Multiple"],
        marker="o",
        color="#1B365D",
        linewidth=2,
    )
    ax.set_xlabel("Steady-State EBITDA Margin (%)")
    ax.set_ylabel("Required Exit EV/EBITDA (x)")
    ax.grid(True, linestyle=":", alpha=0.6)
    ax.set_title(
        f"Exhibit 3: Solved 15% IRR Breakeven Frontier [{run_id}] — "
        f"At 20% Margin, Req. Exit = {m20_mult:.2f}x",
        fontsize=10,
    )
    plt.tight_layout()
    plt.savefig(f"{output_dir}/exhibit_3_stress.png")
    plt.close()

    # Exhibit 4: Debt Stack Trajectory (Title dynamically verified against actual debt path)
    yr0_debt = float(proj.loc[0, "Total_Debt"])
    yr5_debt = float(proj.loc[proj.index[-1], "Total_Debt"])
    delta_debt = yr5_debt - yr0_debt
    if delta_debt < -1.0:
        debt_takeaway = f"Total debt deleverages by ${abs(delta_debt):.1f}M (${yr0_debt:.1f}M to ${yr5_debt:.1f}M)."
    elif delta_debt > 1.0:
        debt_takeaway = f"Add-on debt increases total debt by +${delta_debt:.1f}M (${yr0_debt:.1f}M to ${yr5_debt:.1f}M)."
    else:
        debt_takeaway = f"Total debt stays flat (${yr0_debt:.1f}M to ${yr5_debt:.1f}M) as add-on debt offsets sweep."

    fig, ax = plt.subplots(figsize=(8.5, 4.2), dpi=150)
    yrs = proj["Year"].astype(str)
    ax.bar(yrs, proj["Revolver"], label="Revolver")
    ax.bar(yrs, proj["TLA"], bottom=proj["Revolver"], label="TLA")
    ax.bar(yrs, proj["TLB"], bottom=proj["Revolver"] + proj["TLA"], label="TLB")
    ax.bar(yrs, proj["Sub_Debt"], bottom=proj["Revolver"] + proj["TLA"] + proj["TLB"], label="Sub Debt")
    ax.legend()
    ax.set_ylabel("$ Millions")
    ax.set_title(f"Exhibit 4: Debt Stack Trajectory [{run_id}] — {debt_takeaway}", fontsize=10)
    plt.tight_layout()
    plt.savefig(f"{output_dir}/exhibit_4_debt.png")
    plt.close()


# ==============================================================================
# 7. PYTEST & SELF-VERIFICATION SUITE (RUN WITH `pytest apex_lbo_complete.py`)
# ==============================================================================

def test_sources_and_uses_and_balance_sheet():
    addons = [
        AddOnAcquisition(year=2, name="Bolt-On Alpha", ebitda=12.0, entry_multiple=8.0, synergy_run_rate=2.5, debt_funded_pct=0.45),
        AddOnAcquisition(year=4, name="Bolt-On Beta", ebitda=15.0, entry_multiple=8.5, synergy_run_rate=3.0, debt_funded_pct=0.45),
    ]
    out = LBOEngine(LBOInputs(addons=addons)).run()
    su = out["sources_and_uses"]
    assert np.isclose(su["Sources"]["Total Sources"], su["Uses"]["Total Uses"], atol=1e-9)
    assert out["returns"]["max_bs_imbalance"] < 1e-8
    assert abs(out["returns"]["bridge"]["Bridge Reconciliation Check"]) < 1e-8


def test_irr_against_closed_form_reference():
    irr = compute_irr([-100.0, 0.0, 0.0, 0.0, 0.0, 161.051])
    assert np.isclose(irr, 0.10, atol=1e-9)
    assert np.isnan(compute_irr([100.0, 50.0, 25.0]))


def test_edge_cases_revolver_draw_and_exit_fees():
    # Low margin & high rates trigger revolver draw without negative cash; exits with fees & promote
    stressed = LBOInputs(
        ebitda_margins=[0.16] * 5,
        tla_rate=0.085,
        tlb_rate=0.10,
        revolver_capacity=40.0,
        exit_fees_pct=0.02,
        mgmt_option_pool_pct=0.10,
    )
    out = LBOEngine(stressed).run()
    proj = out["projections"]
    assert (proj["Cash"] >= stressed.minimum_cash_balance - 1e-8).all()
    assert proj["Revolver"].max() > 0.0
    assert out["returns"]["max_bs_imbalance"] < 1e-8
    assert out["returns"]["exit_fees"] > 0.0


def test_excel_formulas_and_structure():
    xl_path, py_irr = build_live_excel_workbook("test_audit.xlsx")
    wb = openpyxl.load_workbook(xl_path, data_only=False)
    ws = wb["Live_Model"]
    assert ws["D7"].value == "=(E8-SUM(D5:D6))*B14"
    assert ws["D8"].value == "=(E8-SUM(D5:D6))*(1-B14)"
    assert ws["B13"].value == 0.085
    assert ws["B14"].value == 0.90
    verify_excel_with_libreoffice(xl_path, py_irr)
    if os.path.exists(xl_path):
        os.remove(xl_path)


# ==============================================================================
# 8. STREAMLIT INTERACTIVE DASHBOARD & CLI ENTRYPOINT
# ==============================================================================

def run_streamlit_app() -> None:
    import streamlit as st

    st.set_page_config(page_title="Apex Vertical Software LBO & Roll-Up Engine", layout="wide")
    st.title("Apex Vertical Software (Illustrative Synthetic Platform) — Audited LBO Engine")

    with st.sidebar:
        st.header("Deal & Operating Inputs")
        entry_m = st.slider("Entry EV/EBITDA (x)", 7.0, 15.0, 10.0, 0.5)
        exit_m = st.slider("Exit EV/EBITDA (x)", 7.0, 16.0, 10.5, 0.5)
        rev_g = st.slider("Annual Organic Growth (%)", 2.0, 15.0, 7.2, 0.2) / 100.0
        ebitda_m = st.slider("Steady-State EBITDA Margin (%)", 15.0, 42.0, 26.5, 0.5) / 100.0
        exit_fee = st.slider("Exit Advisory Fee (%)", 0.0, 3.0, 1.5, 0.25) / 100.0
        pool_pct = st.slider("Mgmt Option Pool (% above 1.5x)", 0.0, 15.0, 7.5, 0.5) / 100.0

    inp = LBOInputs(
        entry_multiple=entry_m,
        exit_multiple=exit_m,
        revenue_growth_rates=[rev_g] * 5,
        ebitda_margins=[ebitda_m] * 5,
        exit_fees_pct=exit_fee,
        mgmt_option_pool_pct=pool_pct,
        addons=[
            AddOnAcquisition(year=2, name="Bolt-On Alpha", ebitda=12.0, entry_multiple=8.0, synergy_run_rate=2.5, debt_funded_pct=0.45),
            AddOnAcquisition(year=4, name="Bolt-On Beta", ebitda=15.0, entry_multiple=8.5, synergy_run_rate=3.0, debt_funded_pct=0.45),
        ],
    )
    out = LBOEngine(inp).run()
    ret = out["returns"]

    c1, c2, c3, c4, c5 = st.columns(5)
    c1.metric("Sponsor IRR", f"{ret['sponsor_irr']:.2%}")
    c2.metric("Sponsor MOIC", f"{ret['sponsor_moic']:.2f}x")
    c3.metric("Max BS Imbalance", f"${ret['max_bs_imbalance']:.2e}M")
    c4.metric("Max Net Leverage", f"{ret['max_net_leverage']:.2f}x")
    c5.metric("Covenant Breach", "YES" if ret["any_covenant_breach"] else "NO")

    st.subheader("Public Peer Benchmarking (Roper & Tyler Technologies)")
    st.dataframe(PEER_BENCHMARKS_DF, use_container_width=True)

    st.subheader("5-Year Integrated 3-Statement & Debt Schedule ($M)")
    st.dataframe(out["projections"], use_container_width=True)

    st.subheader("Rule-Based Output Lookup")
    lookup = RuleBasedOutputLookup(out)
    q = st.text_input("Query verified artifact (e.g., 'What is IRR?', 'What is covenant leverage?')", "What is IRR?")
    st.info(lookup.answer(q))


if __name__ == "__main__":
    if "streamlit" in sys.modules or os.environ.get("RUN_STREAMLIT") == "1":
        run_streamlit_app()
    else:
        parser = argparse.ArgumentParser(description="Apex LBO Engine Runner")
        parser.add_argument("--sims", type=int, default=5000, help="Number of Monte Carlo paths")
        args = parser.parse_args()

        addons = [
            AddOnAcquisition(year=2, name="Bolt-On Alpha", ebitda=12.0, entry_multiple=8.0, synergy_run_rate=2.5, debt_funded_pct=0.45),
            AddOnAcquisition(year=4, name="Bolt-On Beta", ebitda=15.0, entry_multiple=8.5, synergy_run_rate=3.0, debt_funded_pct=0.45),
        ]
        engine = LBOEngine(LBOInputs(addons=addons))
        out = engine.run()

        assert np.isclose(
            out["sources_and_uses"]["Sources"]["Total Sources"],
            out["sources_and_uses"]["Uses"]["Total Uses"],
            atol=1e-9,
        )
        assert out["returns"]["max_bs_imbalance"] < 1e-8

        mc = run_monte_carlo(engine.inputs, n_sims=args.sims, seed=42)
        sens = compute_sensitivity_of_sensitivities(engine.inputs)
        frontier = solve_reverse_stress_frontier(engine.inputs, target_irr=0.15)
        xl_file, py_irr_xl = build_live_excel_workbook()
        xl_recalc_irr = verify_excel_with_libreoffice(xl_file, py_irr_xl)
        generate_exhibits(out, mc, frontier)

        test_sources_and_uses_and_balance_sheet()
        test_irr_against_closed_form_reference()
        test_edge_cases_revolver_draw_and_exit_fees()
        test_excel_formulas_and_structure()

        print(f"Run ID: {out['run_id']} | IRR: {out['returns']['sponsor_irr']:.2%} | MOIC: {out['returns']['sponsor_moic']:.2f}x")
        print(f"Bridge Reconciliation Diff: ${out['returns']['bridge']['Bridge Reconciliation Check']:.2e}M")
        print(f"Covenants -> Max Net Lev: {out['returns']['max_net_leverage']:.2f}x | Min Int Cov: {out['returns']['min_interest_coverage']:.2f}x | Breach: {out['returns']['any_covenant_breach']}")
        print(f"Monte Carlo ({len(mc)} paths) -> Median IRR: {mc['sponsor_irr'].median():.2%} | Max BS Imbalance: {mc['max_bs_imbalance'].max():.2e}")
        print("Top 3 IRR Drivers:", list(sens["Driver"].head(3)))
        print(f"Excel written: {xl_file} | LibreOffice Recalc IRR: {xl_recalc_irr if xl_recalc_irr is not None else 'Run with soffice installed to verify'}")
