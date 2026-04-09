"""
SaaS Financial Model Platform — Self-Contained Web App
Run: python app.py
Open: http://localhost:8000

Deployment: push to Railway, Replit, or any Python host.
Requirements: pip install fastapi uvicorn python-multipart openpyxl
"""
import json, shutil, tempfile, os
from pathlib import Path
from datetime import datetime
from fastapi import FastAPI, Request
from fastapi.responses import HTMLResponse, FileResponse, JSONResponse
import uvicorn

# Import the generation engine
from generate_model import generate, FIELD_MAP
from calc import compute

app = FastAPI(title="SaaS Financial Model Generator")
TEMPLATE_PATH = Path(__file__).parent / "SaaS_Financial_Model_v4_2.xlsx"

# ============================================================
# HTML INTAKE FORM (self-contained, no build step)
# ============================================================
HTML_PAGE = r"""<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1.0">
<title>SaaS Financial Model</title>
<link href="https://fonts.googleapis.com/css2?family=DM+Sans:wght@400;500;600;700&display=swap" rel="stylesheet">
<script src="https://cdn.jsdelivr.net/npm/chart.js@4.4.1/dist/chart.umd.min.js"></script>
<style>
*, *::before, *::after { box-sizing: border-box; margin: 0; padding: 0; }
body { font-family: 'DM Sans', sans-serif; background: #0f1623; color: #e2e8f0; min-height: 100vh; }
.app { max-width: 1440px; margin: 0 auto; padding: 1.5rem; }
.app-header { display: flex; justify-content: space-between; align-items: baseline; margin-bottom: 1.25rem; }
.app-header h1 { font-size: 1.35rem; font-weight: 700; letter-spacing: -0.02em; }
.app-header .subtitle { font-size: 0.75rem; color: #64748b; }
.layout { display: grid; grid-template-columns: minmax(0, 1fr) 460px; gap: 1.5rem; align-items: start; }
@media (max-width: 1100px) { .layout { grid-template-columns: 1fr; } .dashboard { position: static !important; } }

/* Inputs column */
.inputs-col { min-width: 0; }
.steps { display: flex; gap: 4px; margin-bottom: 1rem; flex-wrap: wrap; }
.step-btn { flex: 1 1 auto; min-width: 70px; padding: 0.45rem 0.5rem; font-size: 0.68rem; font-weight: 500; border: none; border-radius: 6px; cursor: pointer; transition: all 0.15s; font-family: inherit; }
.step-btn.active { background: #2563eb; color: white; }
.step-btn.done { background: #334155; color: #cbd5e1; }
.step-btn.future { background: #1e293b; color: #475569; }
.card { background: #161c26; border-radius: 12px; padding: 1.25rem 1.5rem; margin-bottom: 1rem; }
.section-title { font-size: 0.9rem; font-weight: 600; margin-bottom: 0.25rem; }
.section-desc { font-size: 0.7rem; color: #64748b; margin-bottom: 1rem; }
.section-divider { border-bottom: 1px solid #334155; padding-bottom: 0.6rem; margin-bottom: 1rem; }
.grid { display: grid; grid-template-columns: 1fr 1fr; gap: 0 1.25rem; }
.field { margin-bottom: 0.85rem; }
.field label { display: block; font-size: 0.75rem; font-weight: 500; color: #94a3b8; margin-bottom: 0.25rem; }
.field .hint { font-size: 0.62rem; color: #475569; margin-top: 0.2rem; }
input, select { width: 100%; padding: 0.45rem 0.7rem; background: #1e293b; border: 1px solid #334155; border-radius: 6px; color: #e2e8f0; font-size: 0.82rem; font-family: inherit; }
input:focus, select:focus { border-color: #3b82f6; outline: none; }
.toggle { display: inline-flex; gap: 2px; background: #1e293b; border: 1px solid #334155; border-radius: 6px; padding: 2px; }
.toggle button { padding: 0.3rem 0.9rem; border: none; border-radius: 4px; font-size: 0.75rem; font-weight: 500; cursor: pointer; background: transparent; color: #64748b; font-family: inherit; }
.toggle button.active { background: #2563eb; color: white; }
.pct-wrap, .currency-wrap { display: flex; align-items: center; gap: 0.4rem; }
.pct-wrap span, .currency-wrap span { color: #64748b; font-size: 0.75rem; }
.nav { display: flex; justify-content: space-between; margin-top: 1rem; }
.btn { padding: 0.55rem 1.3rem; border: none; border-radius: 8px; font-size: 0.82rem; font-weight: 500; cursor: pointer; font-family: inherit; }
.btn-secondary { background: #334155; color: #cbd5e1; }
.btn-secondary:hover { background: #475569; }
.btn-secondary:disabled { opacity: 0.3; cursor: not-allowed; }
.btn-primary { background: #2563eb; color: white; }
.btn-primary:hover { background: #3b82f6; }
.btn-generate { width: 100%; padding: 0.8rem; background: #2563eb; color: white; border: none; border-radius: 8px; font-size: 0.88rem; font-weight: 600; cursor: pointer; font-family: inherit; }
.btn-generate:hover { background: #3b82f6; }
.btn-generate:disabled { background: #334155; color: #64748b; cursor: not-allowed; }
.hire-row { display: flex; gap: 0.4rem; align-items: center; padding: 0.4rem; background: rgba(30,41,59,0.5); border: 1px solid #334155; border-radius: 6px; margin-bottom: 0.4rem; }
.hire-row input, .hire-row select { padding: 0.3rem 0.45rem; font-size: 0.75rem; }
.hire-row .name-input { flex: 1; min-width: 0; }
.hire-row .dept-select { width: 62px; }
.hire-row .mo-input { width: 42px; text-align: center; }
.hire-row .sal-input { width: 84px; }
.hire-row .eq-input { width: 68px; }
.hire-row .remove-btn { background: none; border: none; color: #64748b; cursor: pointer; font-size: 1.1rem; padding: 0 0.35rem; }
.hire-row .remove-btn:hover { color: #ef4444; }
.add-btn { padding: 0.4rem 0.9rem; background: #334155; border: none; border-radius: 6px; color: #94a3b8; font-size: 0.75rem; cursor: pointer; font-family: inherit; margin-top: 0.4rem; }
.add-btn:hover { background: #475569; }
.conditional { margin-top: 0.9rem; padding: 0.85rem; background: rgba(30,41,59,0.5); border: 1px solid #334155; border-radius: 8px; }
.conditional-label { font-size: 0.68rem; font-weight: 500; color: #60a5fa; margin-bottom: 0.65rem; letter-spacing: 0.05em; }
.loading { display: none; text-align: center; padding: 1.5rem; }
.loading.show { display: block; }
.spinner { display: inline-block; width: 22px; height: 22px; border: 3px solid #334155; border-top-color: #3b82f6; border-radius: 50%; animation: spin 0.8s linear infinite; }
@keyframes spin { to { transform: rotate(360deg); } }

/* Dashboard column */
.dashboard { position: sticky; top: 1.5rem; background: #161c26; border-radius: 12px; padding: 1.25rem; max-height: calc(100vh - 3rem); overflow-y: auto; }
.dash-header { display: flex; justify-content: space-between; align-items: center; margin-bottom: 0.85rem; padding-bottom: 0.75rem; border-bottom: 1px solid #334155; }
.dash-title { font-size: 0.82rem; font-weight: 600; letter-spacing: 0.02em; }
.dash-status { font-size: 0.65rem; color: #64748b; display: flex; align-items: center; gap: 0.35rem; }
.dash-status.live::before { content: ''; width: 6px; height: 6px; background: #10b981; border-radius: 50%; display: inline-block; }
.dash-status.calc::before { content: ''; width: 6px; height: 6px; background: #f59e0b; border-radius: 50%; display: inline-block; animation: pulse 0.8s infinite; }
@keyframes pulse { 0%,100%{opacity:1} 50%{opacity:0.3} }
.tile-grid { display: grid; grid-template-columns: 1fr 1fr; gap: 0.55rem; margin-bottom: 1rem; }
.tile { background: rgba(30,41,59,0.6); border: 1px solid #334155; border-radius: 8px; padding: 0.7rem 0.8rem; }
.tile .tile-label { font-size: 0.6rem; font-weight: 500; color: #64748b; letter-spacing: 0.06em; text-transform: uppercase; margin-bottom: 0.3rem; }
.tile .tile-value { font-size: 1.05rem; font-weight: 600; color: #e2e8f0; letter-spacing: -0.01em; line-height: 1.1; }
.tile .tile-sub { font-size: 0.62rem; color: #64748b; margin-top: 0.25rem; }
.tile.accent-green .tile-value { color: #10b981; }
.tile.accent-red .tile-value { color: #ef4444; }
.tile.accent-amber .tile-value { color: #f59e0b; }
.chart-wrap { background: rgba(30,41,59,0.3); border: 1px solid #334155; border-radius: 8px; padding: 0.85rem; margin-bottom: 0.75rem; }
.chart-title { font-size: 0.72rem; font-weight: 600; color: #cbd5e1; margin-bottom: 0.55rem; letter-spacing: 0.02em; }
.chart-wrap canvas { max-height: 180px; }
.dash-error { font-size: 0.7rem; color: #ef4444; padding: 0.5rem 0.75rem; background: rgba(239,68,68,0.1); border: 1px solid rgba(239,68,68,0.3); border-radius: 6px; margin-bottom: 0.75rem; display: none; }
.dash-error.show { display: block; }
</style>
</head>
<body>
<div class="app">
  <div class="app-header">
    <div>
      <h1>SaaS Financial Model</h1>
      <div class="subtitle">Adjust assumptions on the left — dashboard updates live.</div>
    </div>
  </div>

  <div class="layout">
    <!-- LEFT: inputs -->
    <div class="inputs-col">
      <div class="steps" id="steps"></div>
      <div class="card" id="form-area"></div>
      <div class="loading" id="loading"><div class="spinner"></div><p style="margin-top:0.75rem;color:#94a3b8;font-size:0.8rem">Generating your Excel model...</p></div>
      <div class="nav">
        <button class="btn btn-secondary" id="back-btn" onclick="prevStep()" disabled>Back</button>
        <button class="btn btn-primary" id="next-btn" onclick="nextStep()">Continue</button>
      </div>
    </div>

    <!-- RIGHT: dashboard -->
    <div class="dashboard">
      <div class="dash-header">
        <div class="dash-title">LIVE DASHBOARD · M24</div>
        <div class="dash-status live" id="dash-status">live</div>
      </div>
      <div class="dash-error" id="dash-error"></div>
      <div class="tile-grid" id="tile-grid"></div>
      <div class="chart-wrap">
        <div class="chart-title">P&L · Revenue / Gross Profit / EBITDA</div>
        <canvas id="pnl-chart"></canvas>
      </div>
      <div class="chart-wrap">
        <div class="chart-title">Cash Trajectory</div>
        <canvas id="cash-chart"></canvas>
      </div>
      <button class="btn-generate" id="generate-btn" onclick="generateModel()">Download Excel Model</button>
    </div>
  </div>
</div>

<script>
const STEP_NAMES = ['Company', 'Revenue', 'Team', 'Costs', 'Funding', 'Advanced'];
let step = 0;
let data = {
  company_name:'Acme SaaS', funding_stage:'Seed', country:'United States', state_province:'Delaware',
  legal_entity_name:'Acme SaaS Inc.', incorporation_jurisdiction:'Delaware',
  model_start_date:'2025-01-01', forecast_horizon:24, base_currency:'USD', reporting_units:'Actuals',
  fiscal_year_end:'December', accounting_standard:'GAAP',
  sub_revenue_approach:'Aggregate', usage_revenue:'No', ps_revenue:'No', onboarding_fees:'No',
  billing_cycle:'Annual', annual_contract_mix:0.6, quarterly_contract_mix:0.1,
  monthly_contract_mix:0.2, mtm_contract_mix:0.1, avg_contract_length:12, recognition_method:'Ratably',
  opening_mrr:10000, pre_revenue:'No', avg_months_remaining:0, historical_renewal_rate:0.85,
  new_mrr_m1:5000, new_mrr_growth_rate:0.08, expansion_mrr_rate:0.05, contraction_mrr_rate:0.01,
  gross_churn_rate:0.015, reactivation_mrr_m1:0, arpu:500, arpu_growth_rate:0.05,
  onboarding_fee_amount:0,
  benefits_load:0.17, payroll_tax_rate:0.09,
  target_gross_margin:0.75, gm_warning_threshold:0.65,
  hosting_pct:0.05, payment_processing_pct:0.025, third_party_api_pct:0.02,
  cac_payback_smb:12, cac_payback_mm:18, ltv_cac_min:3, magic_number_target:0.75,
  opening_cash:750000, ar_collection_method:'AR Days', ar_days:30, ap_days:30,
  opening_ar:0, opening_deferred_rev:0,
  federal_tax_rate:0.21, provincial_tax_rate:0, nol_opening:0, loss_application_limit:0.8,
  has_safes:'No', safe1_amount:0, safe1_val_cap:0, safe1_discount:0.2, safe1_mfn:'No',
  safe1_issue_date:'', safe1_classification:'Equity', safe2_amount:0,
  has_conv_notes:'No', cn_principal:0, cn_interest_rate:0.06,
  has_venture_debt:'No', vd_principal:0,
  raise_mode:'Lump Sum', raise_amount:3000000, raise_date:'2025-09-01', runway_trigger:3, post_money_valuation:15000000,
  active_scenario:'Base', revenue_sensitivity:0, burn_sensitivity:0, churn_sensitivity:0,
  usage_metric1_name:'', usage_metric1_price:0, usage_metric1_volume:0, usage_metric1_growth:0.1,
  usage_metric1_has_min:'No', usage_metric1_min_amt:0,
  ps_take_rate:0.5, ps_impl_fee:5000, ps_delivery_months:2,
  ps_starting_engagements:0, ps_engagement_value:2500, ps_engagement_growth:0.05,
};
let hires = [
  {name:'CTO', dept:'R&D', start_month:1, base_salary:190000, equity_grant:60000},
  {name:'Senior Engineer', dept:'R&D', start_month:1, base_salary:150000, equity_grant:35000},
  {name:'Engineer', dept:'R&D', start_month:4, base_salary:130000, equity_grant:25000},
  {name:'VP Sales', dept:'S&M', start_month:3, base_salary:170000, equity_grant:45000},
  {name:'AE', dept:'S&M', start_month:6, base_salary:100000, equity_grant:15000},
  {name:'CSM', dept:'CS', start_month:1, base_salary:95000, equity_grant:10000},
  {name:'CEO', dept:'G&A', start_month:1, base_salary:200000, equity_grant:100000},
];

// ---- input helper ----
function f(id,label,type,key,hint,opts) {
  let v = data[key]; let inp;
  if (type==='select') {
    inp = `<select onchange="data['${key}']=this.value;render();schedule()">${opts.map(o=>`<option${v===o?' selected':''}>${o}</option>`).join('')}</select>`;
  } else if (type==='toggle') {
    inp = `<div class="toggle">${opts.map(o=>`<button class="${v===o?'active':''}" onclick="data['${key}']='${o}';render();schedule()">${o}</button>`).join('')}</div>`;
  } else if (type==='pct') {
    inp = `<div class="pct-wrap"><input type="number" step="0.1" value="${v!=null?(v*100).toFixed(1):''}" oninput="data['${key}']=this.value===''?0:Number(this.value)/100;schedule()"><span>%</span></div>`;
  } else if (type==='currency') {
    inp = `<div class="currency-wrap"><span>$</span><input type="number" value="${v||''}" oninput="data['${key}']=Number(this.value)||0;schedule()"></div>`;
  } else if (type==='number') {
    inp = `<input type="number" value="${v||''}" oninput="data['${key}']=Number(this.value)||0;schedule()">`;
  } else {
    inp = `<input type="${type||'text'}" value="${v||''}" oninput="data['${key}']=this.value;schedule()">`;
  }
  return `<div class="field"><label>${label}</label>${inp}${hint?`<div class="hint">${hint}</div>`:''}</div>`;
}

function renderSteps() {
  document.getElementById('steps').innerHTML = STEP_NAMES.map((s,i)=>
    `<button class="step-btn ${i===step?'active':i<step?'done':'future'}" onclick="step=${i};render()">${s}</button>`
  ).join('');
}

function renderHires() {
  return hires.map((h,i)=>`<div class="hire-row">
    <input class="name-input" placeholder="Role" value="${h.name}" oninput="hires[${i}].name=this.value;schedule()">
    <select class="dept-select" onchange="hires[${i}].dept=this.value;schedule()">${['R&D','S&M','CS','G&A'].map(d=>`<option${h.dept===d?' selected':''}>${d}</option>`).join('')}</select>
    <input class="mo-input" type="number" min="1" max="24" value="${h.start_month}" oninput="hires[${i}].start_month=Number(this.value);schedule()" title="Start month">
    <div class="currency-wrap"><span>$</span><input class="sal-input" type="number" value="${h.base_salary||''}" oninput="hires[${i}].base_salary=Number(this.value);schedule()" placeholder="Salary"></div>
    <div class="currency-wrap"><span>Eq</span><input class="eq-input" type="number" value="${h.equity_grant||''}" oninput="hires[${i}].equity_grant=Number(this.value);schedule()" placeholder="Grant"></div>
    <button class="remove-btn" onclick="hires.splice(${i},1);render();schedule()">&times;</button>
  </div>`).join('');
}

function getStepHTML() {
  if (step===0) return `
    <div class="section-divider"><div class="section-title">Company Information</div></div>
    <div class="grid">
      ${f(0,'Company name','text','company_name')}
      ${f(0,'Legal entity name','text','legal_entity_name')}
      ${f(0,'Funding stage','select','funding_stage','',['Pre-Seed','Seed','Series A','Series B'])}
      ${f(0,'Country','select','country','',['United States','Canada','United Kingdom','Australia','Other'])}
      ${f(0,'State / Province','text','state_province')}
      ${f(0,'Incorporation','text','incorporation_jurisdiction')}
    </div>
    <div class="section-divider"><div class="section-title">Model Setup</div></div>
    <div class="grid">
      ${f(0,'Model start date','date','model_start_date')}
      ${f(0,'Currency','select','base_currency','',['USD','CAD','GBP','EUR','AUD'])}
      ${f(0,'Accounting standard','toggle','accounting_standard','',['GAAP','IFRS'])}
      ${f(0,'Fiscal year end','select','fiscal_year_end','',['December','March','June','September'])}
    </div>`;

  if (step===1) return `
    <div class="section-divider"><div class="section-title">Revenue Model</div></div>
    <div class="grid">
      ${f(0,'Pre-revenue company?','toggle','pre_revenue','',['No','Yes'])}
      ${f(0,'Subscription approach','select','sub_revenue_approach','',['Aggregate','Segment','Cohort','Named Accounts'])}
      ${data.pre_revenue==='No'?f(0,'Opening MRR','currency','opening_mrr','Starting MRR at model start'):''}
      ${f(0,'New MRR — Month 1','currency','new_mrr_m1')}
      ${f(0,'New MRR monthly growth','pct','new_mrr_growth_rate')}
      ${f(0,'ARPU (monthly)','currency','arpu')}
      ${f(0,'ARPU annual growth','pct','arpu_growth_rate')}
      ${f(0,'Gross churn rate (monthly)','pct','gross_churn_rate','Target: <1.5% SMB')}
      ${data.pre_revenue==='No'?f(0,'Expansion MRR rate','pct','expansion_mrr_rate'):''}
      ${data.pre_revenue==='No'?f(0,'Contraction MRR rate','pct','contraction_mrr_rate'):''}
      ${f(0,'Billing cycle','select','billing_cycle','',['Annual','Monthly','Quarterly','Month-to-Month','Mixed'])}
      ${f(0,'Avg contract length (mo)','number','avg_contract_length')}
    </div>
    <div class="section-divider"><div class="section-title">Additional Revenue Streams</div></div>
    <div class="grid">
      ${f(0,'Usage revenue?','toggle','usage_revenue','',['No','Yes'])}
      ${f(0,'Professional services?','toggle','ps_revenue','',['No','Yes'])}
    </div>
    ${data.usage_revenue==='Yes'?`<div class="conditional"><div class="conditional-label">USAGE METRIC</div><div class="grid">
      ${f(0,'Metric name','text','usage_metric1_name','e.g. API Calls')}
      ${f(0,'Unit price ($)','number','usage_metric1_price')}
      ${f(0,'Starting monthly volume','number','usage_metric1_volume')}
      ${f(0,'Volume monthly growth','pct','usage_metric1_growth')}
    </div></div>`:''}
    ${data.ps_revenue==='Yes'?`<div class="conditional"><div class="conditional-label">PROFESSIONAL SERVICES</div><div class="grid">
      ${f(0,'Implementation take rate','pct','ps_take_rate')}
      ${f(0,'Avg implementation fee','currency','ps_impl_fee')}
      ${f(0,'Delivery duration (months)','number','ps_delivery_months')}
    </div></div>`:''}`;

  if (step===2) return `
    <div class="section-divider"><div class="section-title">Headcount Plan</div><div class="section-desc">Up to 10 per department (R&D, S&M, CS, G&A)</div></div>
    <div class="grid" style="margin-bottom:1rem">
      ${f(0,'Benefits load','pct','benefits_load')}
      ${f(0,'Payroll tax rate','pct','payroll_tax_rate')}
    </div>
    <div style="font-size:0.68rem;color:#64748b;margin-bottom:0.4rem;display:flex;gap:0.4rem;padding:0 0.4rem">
      <span style="flex:1">Role</span><span style="width:62px">Dept</span><span style="width:42px">Mo</span><span style="width:84px;text-align:right">Salary</span><span style="width:68px;text-align:right">Equity</span><span style="width:20px"></span>
    </div>
    ${renderHires()}
    <button class="add-btn" onclick="hires.push({name:'',dept:'R&D',start_month:1,base_salary:0,equity_grant:0});render();schedule()">+ Add Hire</button>`;

  if (step===3) return `
    <div class="section-divider"><div class="section-title">COGS & Margins</div></div>
    <div class="grid">
      ${f(0,'Target gross margin','pct','target_gross_margin','SaaS target: 70-80%+')}
      ${f(0,'Hosting / infrastructure (% rev)','pct','hosting_pct')}
      ${f(0,'Payment processing (% rev)','pct','payment_processing_pct')}
      ${f(0,'Third-party APIs (% rev)','pct','third_party_api_pct')}
    </div>
    <div class="section-divider"><div class="section-title">Efficiency Targets</div></div>
    <div class="grid">
      ${f(0,'CAC payback — SMB (months)','number','cac_payback_smb')}
      ${f(0,'LTV:CAC minimum','number','ltv_cac_min')}
      ${f(0,'Magic Number target','number','magic_number_target')}
    </div>`;

  if (step===4) return `
    <div class="section-divider"><div class="section-title">Cash & Working Capital</div></div>
    <div class="grid">
      ${f(0,'Opening cash balance','currency','opening_cash')}
      ${f(0,'AR days (DSO)','number','ar_days')}
      ${f(0,'AP days (DPO)','number','ap_days')}
    </div>
    <div class="section-divider"><div class="section-title">SAFE Notes</div></div>
    ${f(0,'Company has SAFEs?','toggle','has_safes','',['No','Yes'])}
    ${data.has_safes==='Yes'?`<div class="conditional"><div class="conditional-label">SAFE 1</div><div class="grid">
      ${f(0,'Amount','currency','safe1_amount')}
      ${f(0,'Valuation cap','currency','safe1_val_cap')}
      ${f(0,'Discount rate','pct','safe1_discount')}
      ${f(0,'Issue date','date','safe1_issue_date')}
      ${f(0,'Classification','toggle','safe1_classification','',['Equity','Liability'])}
    </div></div>`:''}
    <div class="section-divider"><div class="section-title">Equity Raise</div></div>
    <div class="grid">
      ${f(0,'Planned raise amount','currency','raise_amount')}
      ${f(0,'Planned raise date','date','raise_date')}
      ${f(0,'Post-money valuation','currency','post_money_valuation')}
    </div>`;

  if (step===5) return `
    <div class="section-divider"><div class="section-title">Tax & NOL</div></div>
    <div class="grid">
      ${f(0,'Federal tax rate','pct','federal_tax_rate')}
      ${f(0,'State/provincial tax rate','pct','provincial_tax_rate')}
      ${f(0,'NOL opening balance','currency','nol_opening')}
      ${f(0,'Loss application limit','pct','loss_application_limit','US post-2017: 80%')}
    </div>
    <div class="section-divider"><div class="section-title">Scenario Overlays</div><div class="section-desc">Sensitivity adjustments on top of base case</div></div>
    <div class="grid">
      ${f(0,'Revenue sensitivity','pct','revenue_sensitivity')}
      ${f(0,'Burn sensitivity','pct','burn_sensitivity')}
      ${f(0,'Churn sensitivity','pct','churn_sensitivity')}
    </div>`;

  return '';
}

function render() {
  renderSteps();
  document.getElementById('form-area').innerHTML = getStepHTML();
  document.getElementById('back-btn').disabled = step===0;
  document.getElementById('next-btn').disabled = step===STEP_NAMES.length-1;
  document.getElementById('next-btn').textContent = step===STEP_NAMES.length-1?'Done':'Continue';
}

function nextStep() { if(step<STEP_NAMES.length-1){step++;render();} }
function prevStep() { if(step>0){step--;render();} }

// ---- Live dashboard ----
let pnlChart = null;
let cashChart = null;
let computeTimer = null;

function fmtCurrency(n) {
  if (typeof n !== 'number' || !isFinite(n)) return '—';
  const a = Math.abs(n);
  if (a >= 1e6) return '$' + (n/1e6).toFixed(2) + 'M';
  if (a >= 1e3) return '$' + (n/1e3).toFixed(1) + 'k';
  return '$' + Math.round(n).toLocaleString();
}
function fmtPct(n, decimals=1) {
  if (typeof n !== 'number' || !isFinite(n)) return '—';
  return (n*100).toFixed(decimals) + '%';
}
function fmtMultiple(n) {
  if (typeof n !== 'number' || !isFinite(n)) return '—';
  return n.toFixed(1) + 'x';
}
function fmtRunway(v) {
  if (typeof v === 'string') return v;
  if (typeof v !== 'number' || !isFinite(v)) return '—';
  return v.toFixed(1) + ' mo';
}

function schedule() {
  clearTimeout(computeTimer);
  computeTimer = setTimeout(runCompute, 250);
}

async function runCompute() {
  const status = document.getElementById('dash-status');
  status.className = 'dash-status calc';
  status.textContent = 'calculating';
  const errBox = document.getElementById('dash-error');
  errBox.classList.remove('show');

  const payload = {...data, hires: hires.filter(h=>h.base_salary>0)};
  try {
    const resp = await fetch('/compute', {
      method: 'POST',
      headers: {'Content-Type': 'application/json'},
      body: JSON.stringify(payload)
    });
    const json = await resp.json();
    if (json.error) throw new Error(json.error);
    renderDashboard(json);
    status.className = 'dash-status live';
    status.textContent = 'live';
  } catch(e) {
    errBox.textContent = 'Compute error: ' + e.message;
    errBox.classList.add('show');
    status.className = 'dash-status';
    status.textContent = 'error';
  }
}

function renderDashboard(r) {
  const k = r.kpis;
  const tiles = [
    {label:'Ending ARR', value: fmtCurrency(k.ending_arr)},
    {label:'Ending MRR', value: fmtCurrency(k.ending_mrr)},
    {label:'Customers', value: k.total_customers?.toLocaleString() || '—'},
    {label:'ARPU (TTM)', value: fmtCurrency(k.arpu_ttm)},
    {label:'Gross Margin (TTM)', value: fmtPct(k.gross_margin_ttm)},
    {label:'EBITDA (TTM)', value: fmtCurrency(k.ebitda_ttm), accent: k.ebitda_ttm>=0?'green':'red'},
    {label:'Ending Cash', value: fmtCurrency(k.ending_cash), accent: k.ending_cash<=0?'red':null},
    {label:'Runway', value: fmtRunway(k.runway), accent: typeof k.runway==='string'&&k.runway==='Out of cash'?'red':(typeof k.runway==='string'?'green':'amber')},
    {label:'NRR', value: fmtPct(k.nrr)},
    {label:'LTV : CAC', value: fmtMultiple(k.ltv_cac)},
    {label:'CAC Payback', value: k.cac_payback>0?k.cac_payback.toFixed(1)+' mo':'—'},
    {label:'Rule of 40', value: fmtPct(k.rule_of_40,0), accent: k.rule_of_40>=0.4?'green':'amber'},
  ];
  document.getElementById('tile-grid').innerHTML = tiles.map(t =>
    `<div class="tile${t.accent?' accent-'+t.accent:''}"><div class="tile-label">${t.label}</div><div class="tile-value">${t.value}</div></div>`
  ).join('');

  const labels = r.months.map(m=>'M'+m);
  const pnlData = {
    labels,
    datasets: [
      {label:'Revenue', data: r.revenue, borderColor:'#3b82f6', backgroundColor:'transparent', tension:0.3, borderWidth:2, pointRadius:0},
      {label:'Gross Profit', data: r.gross_profit, borderColor:'#10b981', backgroundColor:'transparent', tension:0.3, borderWidth:2, pointRadius:0},
      {label:'EBITDA', data: r.ebitda, borderColor:'#f59e0b', backgroundColor:'transparent', tension:0.3, borderWidth:2, pointRadius:0},
    ]
  };
  const chartOpts = {
    responsive:true, maintainAspectRatio:false,
    plugins: {
      legend:{labels:{color:'#94a3b8', font:{size:10}, boxWidth:12, padding:8}},
      tooltip:{callbacks:{label:ctx=>ctx.dataset.label+': '+fmtCurrency(ctx.raw)}},
    },
    scales: {
      x:{ticks:{color:'#64748b', font:{size:9}, maxTicksLimit:12}, grid:{color:'rgba(51,65,85,0.3)'}},
      y:{ticks:{color:'#64748b', font:{size:9}, callback:v=>fmtCurrency(v)}, grid:{color:'rgba(51,65,85,0.3)'}},
    }
  };

  if (pnlChart) { pnlChart.data = pnlData; pnlChart.update('none'); }
  else { pnlChart = new Chart(document.getElementById('pnl-chart'), {type:'line', data:pnlData, options:chartOpts}); }

  const cashData = {
    labels,
    datasets: [
      {label:'Ending Cash', data: r.cash_ending, borderColor:'#8b5cf6', backgroundColor:'rgba(139,92,246,0.15)', tension:0.3, borderWidth:2, pointRadius:0, fill:true},
    ]
  };
  if (cashChart) { cashChart.data = cashData; cashChart.update('none'); }
  else { cashChart = new Chart(document.getElementById('cash-chart'), {type:'line', data:cashData, options:chartOpts}); }
}

async function generateModel() {
  let btn = document.getElementById('generate-btn');
  btn.disabled = true; btn.textContent = 'Generating Excel...';
  document.getElementById('loading').classList.add('show');

  let payload = {...data, hires: hires.filter(h=>h.base_salary>0)};
  try {
    let resp = await fetch('/generate', {
      method: 'POST',
      headers: {'Content-Type': 'application/json'},
      body: JSON.stringify(payload)
    });
    if (!resp.ok) throw new Error('Generation failed');
    let blob = await resp.blob();
    let url = URL.createObjectURL(blob);
    let a = document.createElement('a');
    a.href = url;
    a.download = (data.company_name||'SaaS_Model').replace(/\s+/g,'_') + '_Financial_Model.xlsx';
    a.click();
    URL.revokeObjectURL(url);
    btn.textContent = 'Downloaded — Download Again?';
    btn.disabled = false;
  } catch(e) {
    btn.textContent = 'Error — Try Again';
    btn.disabled = false;
    console.error(e);
  }
  document.getElementById('loading').classList.remove('show');
}

render();
runCompute();
</script>
</body>
</html>"""


@app.get("/", response_class=HTMLResponse)
async def index():
    return HTML_PAGE


@app.post("/compute")
async def compute_endpoint(request: Request):
    """Accept JSON inputs, return computed KPIs + 24-month series for live dashboard."""
    try:
        inputs = await request.json()
        inputs["hires"] = [h for h in (inputs.get("hires") or []) if h.get("base_salary")]
        results = compute(inputs)
        return JSONResponse(results)
    except Exception as e:
        return JSONResponse({"error": str(e)}, status_code=400)


@app.post("/generate")
async def generate_endpoint(request: Request):
    """Accept JSON config, generate Excel model, return as download."""
    responses = await request.json()

    # Create temp output file
    with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as tmp:
        output_path = tmp.name

    try:
        generate(responses, str(TEMPLATE_PATH), output_path)

        # Return the file
        company = responses.get("company_name", "SaaS_Model").replace(" ", "_")
        filename = f"{company}_Financial_Model.xlsx"

        return FileResponse(
            output_path,
            media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            filename=filename,
            background=None,
        )
    except Exception as e:
        if os.path.exists(output_path):
            os.remove(output_path)
        return JSONResponse({"error": str(e)}, status_code=500)


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 8000))
    print("Starting SaaS Financial Model Platform...")
    print(f"Open http://localhost:{port} in your browser")
    uvicorn.run(app, host="0.0.0.0", port=port)
