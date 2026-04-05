"""
SaaS Financial Model Generator
Takes questionnaire responses (JSON) and generates a populated Excel model.

Usage:
    from generate_model import generate
    output_path = generate(responses_dict, template_path, output_path)

Or CLI:
    python generate_model.py responses.json --template template.xlsx --output model.xlsx
"""
import json, sys, shutil
from pathlib import Path
from openpyxl import load_workbook
from datetime import datetime

# ============================================================
# FIELD → CELL MAPPING
# Every questionnaire field maps to an INPUTS cell (sheet, row, col)
# ============================================================
FIELD_MAP = {
    # Section 1: Company Info
    'company_name':         ('INPUTS', 5,  3),
    'funding_stage':        ('INPUTS', 7,  3),
    'country':              ('INPUTS', 8,  3),
    'state_province':       ('INPUTS', 9,  3),
    'legal_entity_name':    ('INPUTS', 10, 3),
    'incorporation_jurisdiction': ('INPUTS', 11, 3),

    # Section 2: Time & Currency
    'model_start_date':     ('INPUTS', 14, 3),  # ISO date string
    'forecast_horizon':     ('INPUTS', 15, 3),
    'base_currency':        ('INPUTS', 16, 3),
    'reporting_units':      ('INPUTS', 17, 3),
    'fiscal_year_end':      ('INPUTS', 18, 3),

    # Section 3: Accounting
    'accounting_standard':  ('INPUTS', 21, 3),

    # Section 4: Revenue Model
    'sub_revenue_approach': ('INPUTS', 29, 3),
    'usage_revenue':        ('INPUTS', 30, 3),
    'ps_revenue':           ('INPUTS', 31, 3),
    'onboarding_fees':      ('INPUTS', 32, 3),
    'billing_cycle':        ('INPUTS', 35, 3),
    'annual_contract_mix':  ('INPUTS', 37, 3),
    'quarterly_contract_mix':('INPUTS', 38, 3),
    'monthly_contract_mix': ('INPUTS', 39, 3),
    'mtm_contract_mix':     ('INPUTS', 40, 3),
    'avg_contract_length':  ('INPUTS', 42, 3),
    'recognition_method':   ('INPUTS', 43, 3),
    'opening_mrr':          ('INPUTS', 47, 3),
    'pre_revenue':          ('INPUTS', 48, 3),
    'avg_months_remaining': ('INPUTS', 49, 3),
    'historical_renewal_rate':('INPUTS', 50, 3),
    'new_mrr_m1':           ('INPUTS', 54, 3),
    'new_mrr_growth_rate':  ('INPUTS', 55, 3),
    'expansion_mrr_rate':   ('INPUTS', 56, 3),
    'contraction_mrr_rate': ('INPUTS', 57, 3),
    'gross_churn_rate':     ('INPUTS', 58, 3),
    'reactivation_mrr_m1':  ('INPUTS', 59, 3),
    'arpu':                 ('INPUTS', 62, 3),
    'arpu_growth_rate':     ('INPUTS', 63, 3),
    'onboarding_fee_amount':('INPUTS', 64, 3),

    # Section 5: Headcount
    'benefits_load':        ('INPUTS', 67, 3),
    'payroll_tax_rate':     ('INPUTS', 68, 3),
    'rd_benchmark_low':     ('INPUTS', 72, 3),
    'rd_benchmark_high':    ('INPUTS', 73, 3),
    'sm_benchmark_low':     ('INPUTS', 74, 3),
    'sm_benchmark_high':    ('INPUTS', 75, 3),
    'ga_benchmark_low':     ('INPUTS', 76, 3),
    'ga_benchmark_high':    ('INPUTS', 77, 3),

    # Section 6: COGS
    'target_gross_margin':  ('INPUTS', 80, 3),
    'gm_warning_threshold': ('INPUTS', 81, 3),
    'hosting_pct':          ('INPUTS', 82, 3),
    'payment_processing_pct':('INPUTS', 83, 3),
    'third_party_api_pct':  ('INPUTS', 84, 3),

    # Section 7: CAC & Efficiency
    'cac_payback_smb':      ('INPUTS', 87, 3),
    'cac_payback_mm':       ('INPUTS', 88, 3),
    'ltv_cac_min':          ('INPUTS', 89, 3),
    'magic_number_target':  ('INPUTS', 90, 3),

    # Section 8: BS & Working Capital
    'opening_cash':         ('INPUTS', 93, 3),
    'ar_collection_method': ('INPUTS', 94, 3),
    'ar_days':              ('INPUTS', 95, 3),
    'ap_days':              ('INPUTS', 96, 3),
    'opening_ar':           ('INPUTS', 97, 3),
    'opening_deferred_rev': ('INPUTS', 98, 3),

    # Section 9: Tax & NOL
    'federal_tax_rate':     ('INPUTS', 101, 3),
    'provincial_tax_rate':  ('INPUTS', 102, 3),
    'nol_opening':          ('INPUTS', 104, 3),
    'loss_application_limit':('INPUTS', 105, 3),

    # Section 10: SAFE & Instruments
    'has_safes':            ('INPUTS', 108, 3),
    'safe1_amount':         ('INPUTS', 111, 3),
    'safe1_val_cap':        ('INPUTS', 112, 3),
    'safe1_discount':       ('INPUTS', 113, 3),
    'safe1_mfn':            ('INPUTS', 114, 3),
    'safe1_issue_date':     ('INPUTS', 115, 3),
    'safe1_classification': ('INPUTS', 116, 3),
    'safe2_amount':         ('INPUTS', 119, 3),
    'safe2_val_cap':        ('INPUTS', 120, 3),
    'safe2_discount':       ('INPUTS', 121, 3),
    'safe2_mfn':            ('INPUTS', 122, 3),
    'safe2_issue_date':     ('INPUTS', 123, 3),
    'safe2_classification': ('INPUTS', 124, 3),
    'has_conv_notes':       ('INPUTS', 126, 3),
    'cn_principal':         ('INPUTS', 128, 3),
    'cn_interest_rate':     ('INPUTS', 129, 3),
    'cn_issue_date':        ('INPUTS', 130, 3),
    'cn_maturity_date':     ('INPUTS', 131, 3),
    'has_venture_debt':     ('INPUTS', 133, 3),
    'vd_principal':         ('INPUTS', 135, 3),
    'vd_interest_rate':     ('INPUTS', 136, 3),
    'vd_draw_date':         ('INPUTS', 137, 3),
    'vd_io_period':         ('INPUTS', 138, 3),
    'vd_amort_period':      ('INPUTS', 139, 3),

    # Section 11: Equity Raise
    'raise_mode':           ('INPUTS', 142, 3),
    'raise_amount':         ('INPUTS', 143, 3),
    'raise_date':           ('INPUTS', 144, 3),
    'runway_trigger':       ('INPUTS', 145, 3),
    'post_money_valuation': ('INPUTS', 146, 3),

    # Section 12: Scenarios
    'active_scenario':      ('INPUTS', 149, 3),
    'revenue_sensitivity':  ('INPUTS', 150, 3),
    'burn_sensitivity':     ('INPUTS', 151, 3),
    'churn_sensitivity':    ('INPUTS', 152, 3),

    # Section 13: Usage Revenue
    'usage_metric1_name':   ('INPUTS', 161, 3),
    'usage_metric1_price':  ('INPUTS', 162, 3),
    'usage_metric1_volume': ('INPUTS', 163, 3),
    'usage_metric1_growth': ('INPUTS', 164, 3),
    'usage_metric1_has_min':('INPUTS', 165, 3),
    'usage_metric1_min_amt':('INPUTS', 166, 3),
    'usage_metric2_name':   ('INPUTS', 169, 3),
    'usage_metric2_price':  ('INPUTS', 170, 3),
    'usage_metric2_volume': ('INPUTS', 171, 3),
    'usage_metric2_growth': ('INPUTS', 172, 3),
    'usage_metric2_has_min':('INPUTS', 173, 3),
    'usage_metric2_min_amt':('INPUTS', 174, 3),
    'usage_metric3_name':   ('INPUTS', 177, 3),
    'usage_metric3_price':  ('INPUTS', 178, 3),
    'usage_metric3_volume': ('INPUTS', 179, 3),
    'usage_metric3_growth': ('INPUTS', 180, 3),
    'usage_metric3_has_min':('INPUTS', 181, 3),
    'usage_metric3_min_amt':('INPUTS', 182, 3),

    # Section 14: PS Revenue
    'ps_take_rate':         ('INPUTS', 188, 3),
    'ps_impl_fee':          ('INPUTS', 189, 3),
    'ps_delivery_months':   ('INPUTS', 190, 3),
    'ps_starting_engagements':('INPUTS', 193, 3),
    'ps_engagement_value':  ('INPUTS', 194, 3),
    'ps_engagement_growth': ('INPUTS', 195, 3),
}

# HEADCOUNT hire rows: each department has 10 slots
# Columns: B=Name, C=Dept, D=Start Month, E=Base Salary, F=Equity Grant
HIRE_SLOTS = {
    'R&D': list(range(10, 20)),   # rows 10-19
    'S&M': list(range(23, 33)),   # rows 23-32
    'CS':  list(range(36, 46)),   # rows 36-45
    'G&A': list(range(49, 59)),   # rows 49-58
}


def write_value(ws, row, col, value):
    """Write a value, converting date strings to datetime objects."""
    if isinstance(value, str) and len(value) == 10 and value[4] == '-':
        try:
            value = datetime.strptime(value, '%Y-%m-%d').date()
            ws.cell(row=row, column=col).number_format = 'YYYY-MM-DD'
        except ValueError:
            pass
    ws.cell(row=row, column=col, value=value)


def write_hires(wb, hires):
    """
    Write headcount hires to HEADCOUNT tab.
    
    hires: list of dicts with keys:
        name, dept (R&D|S&M|CS|G&A), start_month, base_salary, equity_grant
    """
    ws = wb['HEADCOUNT']
    
    # Track which slot to use per department
    slot_idx = {dept: 0 for dept in HIRE_SLOTS}
    
    for hire in hires:
        dept = hire['dept']
        if dept not in HIRE_SLOTS:
            print(f"  Warning: unknown dept '{dept}', skipping {hire.get('name','')}")
            continue
        
        idx = slot_idx[dept]
        if idx >= len(HIRE_SLOTS[dept]):
            print(f"  Warning: {dept} full (10 slots), skipping {hire.get('name','')}")
            continue
        
        row = HIRE_SLOTS[dept][idx]
        ws.cell(row=row, column=2, value=hire.get('name', ''))
        ws.cell(row=row, column=3, value=dept)
        ws.cell(row=row, column=4, value=hire.get('start_month', 1))
        ws.cell(row=row, column=5, value=hire.get('base_salary', 0))
        ws.cell(row=row, column=6, value=hire.get('equity_grant', 0))
        
        slot_idx[dept] = idx + 1
    
    # Clear remaining slots (zero out unused rows)
    for dept, rows in HIRE_SLOTS.items():
        for i in range(slot_idx[dept], len(rows)):
            row = rows[i]
            ws.cell(row=row, column=2, value=None)
            ws.cell(row=row, column=4, value=1)
            ws.cell(row=row, column=5, value=0)
            ws.cell(row=row, column=6, value=0)


def generate(responses: dict, template_path: str, output_path: str) -> str:
    """
    Generate a populated SaaS financial model from questionnaire responses.
    
    Args:
        responses: dict with keys matching FIELD_MAP keys + optional 'hires' list
        template_path: path to the template Excel file
        output_path: path for the generated output file
    
    Returns:
        output_path on success
    """
    # Copy template
    shutil.copy2(template_path, output_path)
    wb = load_workbook(output_path)
    
    # Write INPUTS fields
    written = 0
    for field_name, value in responses.items():
        if field_name == 'hires':
            continue  # handled separately
        
        if field_name in FIELD_MAP:
            sheet, row, col = FIELD_MAP[field_name]
            ws = wb[sheet]
            write_value(ws, row, col, value)
            written += 1
        else:
            print(f"  Warning: unknown field '{field_name}', skipping")
    
    # Write hires
    if 'hires' in responses and responses['hires']:
        write_hires(wb, responses['hires'])
        print(f"  {len(responses['hires'])} hires written")
    
    # Save
    wb.save(output_path)
    print(f"  {written} fields written to INPUTS")
    print(f"  Saved to {output_path}")
    
    return output_path


# ============================================================
# SAMPLE RESPONSES (for testing)
# ============================================================
SAMPLE_RESPONSES = {
    # Section 1
    'company_name': 'Acme SaaS Inc.',
    'funding_stage': 'Seed',
    'country': 'United States',
    'state_province': 'Delaware',
    'legal_entity_name': 'Acme SaaS Inc.',
    'incorporation_jurisdiction': 'Delaware',
    
    # Section 2
    'model_start_date': '2025-01-01',
    'forecast_horizon': 24,
    'base_currency': 'USD',
    'reporting_units': 'Actuals',
    'fiscal_year_end': 'December',
    
    # Section 3
    'accounting_standard': 'GAAP',
    
    # Section 4: Revenue
    'sub_revenue_approach': 'Aggregate',
    'usage_revenue': 'No',
    'ps_revenue': 'No',
    'onboarding_fees': 'No',
    'billing_cycle': 'Annual',
    'annual_contract_mix': 0.60,
    'quarterly_contract_mix': 0.10,
    'monthly_contract_mix': 0.20,
    'mtm_contract_mix': 0.10,
    'avg_contract_length': 12,
    'recognition_method': 'Ratably',
    'opening_mrr': 10000,
    'pre_revenue': 'No',
    'avg_months_remaining': 8,
    'historical_renewal_rate': 0.85,
    'new_mrr_m1': 5000,
    'new_mrr_growth_rate': 0.08,
    'expansion_mrr_rate': 0.05,
    'contraction_mrr_rate': 0.01,
    'gross_churn_rate': 0.015,
    'reactivation_mrr_m1': 0,
    'arpu': 500,
    'arpu_growth_rate': 0.05,
    
    # Section 5: Headcount
    'benefits_load': 0.17,
    'payroll_tax_rate': 0.08,
    
    # Section 6: COGS
    'target_gross_margin': 0.75,
    'gm_warning_threshold': 0.65,
    'hosting_pct': 0.05,
    'payment_processing_pct': 0.025,
    'third_party_api_pct': 0.02,
    
    # Section 8: BS
    'opening_cash': 750000,
    'ar_collection_method': 'AR Days',
    'ar_days': 30,
    'ap_days': 30,
    'opening_ar': 0,
    'opening_deferred_rev': 0,
    
    # Section 9: Tax
    'federal_tax_rate': 0.21,
    'provincial_tax_rate': 0,
    'nol_opening': 0,
    'loss_application_limit': 0.80,
    
    # Section 10: SAFE
    'has_safes': 'Yes',
    'safe1_amount': 500000,
    'safe1_val_cap': 8000000,
    'safe1_discount': 0.20,
    'safe1_mfn': 'No',
    'safe1_issue_date': '2024-06-01',
    'safe1_classification': 'Equity',
    'safe2_amount': 0,
    'has_conv_notes': 'No',
    'has_venture_debt': 'No',
    
    # Section 11: Raise
    'raise_mode': 'Lump Sum',
    'raise_amount': 3000000,
    'raise_date': '2025-09-01',
    'post_money_valuation': 15000000,
    
    # Section 12: Scenarios
    'active_scenario': 'Base',
    'revenue_sensitivity': 0,
    'burn_sensitivity': 0,
    'churn_sensitivity': 0,
    
    # Hires
    'hires': [
        {'name': 'CTO', 'dept': 'R&D', 'start_month': 1, 'base_salary': 190000, 'equity_grant': 60000},
        {'name': 'Senior Engineer', 'dept': 'R&D', 'start_month': 1, 'base_salary': 150000, 'equity_grant': 35000},
        {'name': 'Engineer', 'dept': 'R&D', 'start_month': 4, 'base_salary': 130000, 'equity_grant': 25000},
        {'name': 'Engineer', 'dept': 'R&D', 'start_month': 9, 'base_salary': 130000, 'equity_grant': 25000},
        {'name': 'VP Sales', 'dept': 'S&M', 'start_month': 3, 'base_salary': 170000, 'equity_grant': 45000},
        {'name': 'AE', 'dept': 'S&M', 'start_month': 6, 'base_salary': 100000, 'equity_grant': 15000},
        {'name': 'Marketing', 'dept': 'S&M', 'start_month': 6, 'base_salary': 110000, 'equity_grant': 15000},
        {'name': 'CSM', 'dept': 'CS', 'start_month': 1, 'base_salary': 95000, 'equity_grant': 10000},
        {'name': 'Support', 'dept': 'CS', 'start_month': 12, 'base_salary': 80000, 'equity_grant': 5000},
        {'name': 'CEO', 'dept': 'G&A', 'start_month': 1, 'base_salary': 200000, 'equity_grant': 100000},
        {'name': 'Finance', 'dept': 'G&A', 'start_month': 6, 'base_salary': 120000, 'equity_grant': 20000},
    ],
}


if __name__ == '__main__':
    if len(sys.argv) > 1 and sys.argv[1] != '--sample':
        # Load from JSON file
        with open(sys.argv[1]) as f:
            responses = json.load(f)
        template = sys.argv[2] if len(sys.argv) > 2 else 'SaaS_Financial_Model_v4.xlsx'
        output = sys.argv[3] if len(sys.argv) > 3 else 'generated_model.xlsx'
    else:
        # Use sample responses
        responses = SAMPLE_RESPONSES
        template = 'SaaS_Financial_Model_v4.xlsx'
        output = 'generated_model.xlsx'
    
    print(f"Generating model from {'sample data' if len(sys.argv) <= 1 or sys.argv[1] == '--sample' else sys.argv[1]}...")
    generate(responses, template, output)
    print("Done. Run recalc.py on the output to calculate formulas.")
