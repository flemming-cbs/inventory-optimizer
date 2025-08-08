# inventory_optimizer_streamlit_v2.py
# Streamlit app: Multi-SKU Inventory Optimizer (English UI)
# Features:
# - Upload multi-SKU Excel/CSV (template downloadable) with per-SKU MOQ
# - Calculates recommended coverage (via Monte-Carlo), monthly varying safety stock,
#   target stock, month-by-month simulated future stock (t=0..t+12)
# - Rounds orders up to MOQ when ordering
# - Chart: current stock (t=0) and future stock as grey bars, demand as orange line,
#   safety stock as black line. SKU filter available.

import streamlit as st
import pandas as pd
import numpy as np
from io import BytesIO
import matplotlib.pyplot as plt
from math import ceil

st.set_page_config(page_title="Inventory Optimizer — Multi-SKU", layout="wide")
st.title("Inventory Optimizer — Multi-SKU")
st.markdown("Upload a multi-SKU file or use the sample dataset. The app returns recommended coverage, safety stock, target stock, MOQ-aware order suggestions and a simulation chart (t=0..t+12).")

# -------------------- Template generator --------------------

def create_template_bytes():
    cols = [
        'SKU', 'MAPE_pct', 'Supply_Lead_Time_months', 'Service_Level_pct', 'Order_Frequency_months',
        'Baseline_Start_Inventory', 'Price_per_unit_eur', 'Minimum_Order_Quantity'
    ] + [f'Forecast_t+{i}' for i in range(1,13)]

    example = [
        ['SKU_ABC', 15, 2, 95, 1, 3000, 12.5, 100] + [250,260,245,240,260,270,275,280,290,300,285,270],
        ['SKU_DEF', 25, 1, 95, 1, 1500, 8.0, 50] + [120,125,115,130,135,140,145,150,160,155,150,145]
    ]
    df = pd.DataFrame(example, columns=cols)
    out = BytesIO()
    with pd.ExcelWriter(out, engine='openpyxl') as writer:
        df.to_excel(writer, sheet_name='SKUs', index=False)
    return out.getvalue()

st.sidebar.header('Template & Upload')
st.sidebar.download_button('Download Excel Template (sheet: SKUs)', create_template_bytes(), file_name='inventory_template_multi_sku.xlsx', mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

uploaded = st.sidebar.file_uploader('Upload CSV or Excel (sheet name: SKUs)', type=['csv','xlsx'])
use_example = st.sidebar.checkbox('Use example data (embedded)', value=(uploaded is None))

@st.cache_data
def load_input(uploaded, use_example):
    if use_example:
        return pd.read_excel(BytesIO(create_template_bytes()), sheet_name='SKUs')
    if uploaded is None:
        return None
    name = uploaded.name.lower()
    try:
        if name.endswith('.csv'):
            df = pd.read_csv(uploaded)
        else:
            xls = pd.read_excel(uploaded, sheet_name=None)
            if 'SKUs' in xls:
                df = xls['SKUs']
            else:
                df = list(xls.values())[0]
    except Exception as e:
        st.error(f'Error reading file: {e}')
        return None
    return df

df_input = load_input(uploaded, use_example)
if df_input is None:
    st.info('Please upload a file or enable "Use example data" from the sidebar.')
    st.stop()

# Basic validation
required_cols = ['SKU','MAPE_pct','Supply_Lead_Time_months','Service_Level_pct','Order_Frequency_months','Baseline_Start_Inventory','Price_per_unit_eur','Minimum_Order_Quantity'] + [f'Forecast_t+{i}' for i in range(1,13)]
missing = [c for c in required_cols if c not in df_input.columns]
if missing:
    st.error(f'Missing required columns in input: {missing}')
    st.stop()

st.subheader('Input data (preview)')
st.dataframe(df_input.head(50), use_container_width=True)

# -------------------- Simulation helpers --------------------

def z_from_service_level(service_level_pct):
    s = service_level_pct/100.0
    # simple mapping; for production use inverse normal CDF
    if s >= 0.999:
        return 3.09
    if s >= 0.995:
        return 2.575
    if s >= 0.99:
        return 2.33
    if s >= 0.98:
        return 2.05
    if s >= 0.95:
        return 1.65
    return 1.28

# Monte-Carlo SKU simulation used to evaluate a candidate coverage

def simulate_mc_for_coverage(forecasts12, mape_pct, lead_time_months, order_freq_months, coverage_months, mc_runs=200, months_sim=240):
    np.random.seed(0)
    pattern = np.array(forecasts12)
    reps = int(ceil(months_sim/12))
    forecast_series = np.tile(pattern, reps)[:months_sim]
    sigma = mape_pct/100.0

    fill_rates = []
    avg_start_inventories = []

    for r in range(mc_runs):
        errors = np.random.normal(0, sigma, months_sim)
        demand = forecast_series * (1 + errors)
        demand = np.clip(demand, 0.0, None)

        inventory = 0.0
        outstanding = []  # (arrival_month, qty)
        start_invs = []
        sales = []

        lt = max(0, int(round(lead_time_months)))
        ord_freq = max(1,int(round(order_freq_months)))

        for m in range(months_sim):
            # receive arrivals
            arrivals = sum(q for (am,q) in outstanding if am==m)
            inventory += arrivals
            outstanding = [(am,q) for (am,q) in outstanding if am>m]

            # order at order points
            if (m % ord_freq) == 0:
                future_slice = forecast_series[m:m+12]
                if len(future_slice) < 12:
                    future_slice = np.pad(future_slice,(0,12-len(future_slice)),'edge')
                expected_12m = np.mean(future_slice)
                order_up_to = coverage_months * expected_12m
                order_qty = max(0.0, order_up_to - inventory)
                if order_qty>0:
                    outstanding.append((m+lt, order_qty))

            start_invs.append(inventory)
            sold = min(inventory, demand[m])
            sales.append(sold)
            inventory -= sold

        fill_rates.append(sum(sales)/sum(demand))
        avg_start_inventories.append(np.mean(start_invs))

    return np.mean(fill_rates), np.mean(avg_start_inventories)

# Find minimal coverage via scanning candidates

def find_min_coverage(forecasts12, mape_pct, lead_time_months, order_freq_months, service_target_pct, candidates, mc_runs):
    for cov in candidates:
        fill_rate, avg_start = simulate_mc_for_coverage(forecasts12, mape_pct, lead_time_months, order_freq_months, cov, mc_runs=mc_runs)
        if fill_rate >= service_target_pct/100.0:
            return cov, fill_rate, avg_start
    # if none reach target, return max candidate
    cov = candidates[-1]
    fill_rate, avg_start = simulate_mc_for_coverage(forecasts12, mape_pct, lead_time_months, order_freq_months, cov, mc_runs=mc_runs)
    return cov, fill_rate, avg_start

# -------------------- Parameters in sidebar --------------------
st.sidebar.header('Simulation settings')
c_min = st.sidebar.number_input('Min coverage months', value=1.0, step=0.1, format='%.2f')
c_max = st.sidebar.number_input('Max coverage months', value=4.0, step=0.1, format='%.2f')
c_step = st.sidebar.number_input('Coverage step', value=0.1, step=0.05, format='%.2f')
mc_runs = st.sidebar.number_input('Monte Carlo runs per candidate', value=300, min_value=50, max_value=2000, step=50)
seed = st.sidebar.number_input('Random seed', value=42)
np.random.seed(int(seed))
coverage_candidates = list(np.round(np.arange(c_min, c_max+c_step/2, c_step),2))

# -------------------- Process each SKU --------------------
outputs = []
for idx,row in df_input.iterrows():
    sku = row['SKU']
    mape = float(row['MAPE_pct'])
    lead = float(row['Supply_Lead_Time_months'])
    service = float(row['Service_Level_pct'])
    order_freq = float(row['Order_Frequency_months'])
    baseline = float(row['Baseline_Start_Inventory'])
    price = float(row['Price_per_unit_eur'])
    moq = float(row['Minimum_Order_Quantity'])
    forecasts12 = [float(row[f'Forecast_t+{i}']) for i in range(1,13)]

    # find minimal coverage
    chosen_cov, achieved_fill, avg_start_inv = find_min_coverage(forecasts12, mape, lead, order_freq, service, coverage_candidates, int(mc_runs))

    # baseline sim at 3.0 months
    _, avg_start_baseline = simulate_mc_for_coverage(forecasts12, mape, lead, order_freq, 3.0, mc_runs=int(mc_runs))

    # compute monthly safety stock (varying) and monthly target stock
    z = z_from_service_level(service)
    avg_monthly = np.mean(forecasts12)
    safety_monthly = []
    target_monthly = []
    for f in forecasts12:
        sigma = (mape/100.0) * f  # approx stddev proportional to forecast amount
        ss = z * sigma * np.sqrt(max(1,lead))
        safety_monthly.append(ss)
        target_monthly.append(ss + f*lead)

    # Build 12-month forward simulation of inventory (t=0 baseline -> t+1..t+12)
    months = list(range(0,13))  # 0..12
    stock_series = [baseline]
    outstanding = []  # (arrival_month, qty)
    inventory = baseline
    lt = max(0, int(round(lead)))
    ord_freq = max(1, int(round(order_freq)))

    for m in range(1,13):
        # month index for forecasts list is m-1
        # receive arrivals
        arrivals = sum(q for (am,q) in outstanding if am==m)
        inventory += arrivals
        outstanding = [(am,q) for (am,q) in outstanding if am>m]

        # decide if place order at start of this month (assume order at months that are multiple of order_freq from t=0)
        if ((m-1) % ord_freq) == 0:
            # compute next 12-month avg from this point (pad with last value if necessary)
            future = forecasts12[m-1: m-1+12]
            if len(future) < 12:
                future = future + [forecasts12[-1]]*(12-len(future))
            expected_12m = np.mean(future)
            order_up_to = chosen_cov * expected_12m
            order_qty = max(0.0, order_up_to - inventory)
            # apply MOQ rounding (only if order_qty > 0)
            if order_qty > 0 and moq > 0:
                # round up to nearest MOQ multiple
                order_qty = ceil(order_qty / moq) * moq
            if order_qty > 0:
                outstanding.append((m+lt, order_qty))

        # demand
        demand = forecasts12[m-1]
        sold = min(inventory, demand)
        inventory = inventory - sold
        stock_series.append(inventory)

    # calculate inventory reduction vs baseline
    inv_reduction_amt = max(0.0, avg_start_baseline - avg_start_inv)
    inv_reduction_pct = (inv_reduction_amt / avg_start_baseline * 100.0) if avg_start_baseline>0 else 0.0
    capital_baseline = avg_start_baseline * price
    capital_new = avg_start_inv * price

    outputs.append({
        'SKU': sku,
        'Chosen_Coverage_months': chosen_cov,
        'Achieved_Fill_Rate': round(achieved_fill,4),
        'Avg_Start_Inventory_new': round(avg_start_inv,2),
        'Avg_Start_Inventory_baseline_3m': round(avg_start_baseline,2),
        'Inventory_Reduction_units': round(inv_reduction_amt,2),
        'Inventory_Reduction_pct': round(inv_reduction_pct,2),
        'Target_Stock_month1_units': round(target_monthly[0],2),
        'Safety_Stock_month1_units': round(safety_monthly[0],2),
        'Price_per_unit_eur': round(price,2),
        'MOQ_units': moq,
        'Capital_baseline_eur': round(capital_baseline,2),
        'Capital_new_eur': round(capital_new,2),
        'Capital_saving_eur': round(capital_baseline - capital_new,2),
        'Stock_series_t0_to_t12': stock_series,
        'Forecasts_t1_to_t12': forecasts12,
        'Safety_monthly': safety_monthly
    })

# Convert outputs to DataFrame for display (flatten some columns)
df_out = pd.DataFrame([{k:v for k,v in o.items() if k not in ['Stock_series_t0_to_t12','Forecasts_t1_to_t12','Safety_monthly']} for o in outputs])

st.subheader('Results (per SKU)')
st.dataframe(df_out, use_container_width=True)

# allow downloads
@st.cache_data
def to_excel_bytes(df_inputs, outputs):
    out = BytesIO()
    with pd.ExcelWriter(out, engine='openpyxl') as writer:
        df_inputs.to_excel(writer, sheet_name='Inputs', index=False)
        pd.DataFrame(outputs).to_excel(writer, sheet_name='Results', index=False)
    return out.getvalue()

st.download_button('Download Results (Excel)', to_excel_bytes(df_input, outputs), file_name='inventory_results.xlsx', mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

# -------------------- Charting & SKU filter --------------------
st.subheader('SKU detail chart')
sku_list = [o['SKU'] for o in outputs]
selected_sku = st.selectbox('Select SKU', sku_list)
sel = next(o for o in outputs if o['SKU']==selected_sku)

# prepare chart data
stock = sel['Stock_series_t0_to_t12']  # length 13
forecasts = sel['Forecasts_t1_to_t12']  # length 12
safety = sel['Safety_monthly']  # length 12

# x-axis labels t=0..t+12
x_labels = ['t=0'] + [f't+{i}' for i in range(1,13)]

fig, ax = plt.subplots(figsize=(10,5))
# bars: current stock and future stock (as grey bars). We'll plot bars at positions 0..12
ax.bar(range(len(stock)), stock, color='lightgray', label='Stock (t=0..t+12)')
# demand as orange line over t+1..t+12 (align to positions 1..12)
ax.plot(range(1,13), forecasts, marker='o', linestyle='-', color='orange', label='Demand (t+1..t+12)')
# safety as black line at positions 1..12
ax.plot(range(1,13), safety, marker='None', linestyle='-', color='black', label='Safety Stock (monthly)')

ax.set_xticks(range(len(x_labels)))
ax.set_xticklabels(x_labels, rotation=45)
ax.set_xlabel('Time')
ax.set_ylabel('Quantity')
ax.set_title(f'Stock, Demand and Safety Stock for {selected_sku}')
ax.legend()
st.pyplot(fig)

st.caption('Notes: This prototype uses simplified assumptions: MAPE is used as a proportional std deviation to generate multiplicative forecast errors during Monte-Carlo. Lead time is rounded to integer months for arrival simulation. MOQ is applied by rounding up order quantities to nearest multiple. Adjust simulation settings and logic for your specific supply chain characteristics.')
