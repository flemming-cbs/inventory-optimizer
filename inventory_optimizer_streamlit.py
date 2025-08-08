import streamlit as st
import pandas as pd
import numpy as np
from io import BytesIO

# -------------------------
# Hilfsfunktion: Excel-Template erzeugen
# -------------------------
def create_excel_template():
    data = {
        "SKU": ["Produkt_A", "Produkt_B"],
        "MAPE (%)": [15, 20],
        "Supply Lead Time (Monate)": [2, 1],
        "Service Level Ziel (%)": [95, 98],
        "Order Frequency (Monate)": [1, 1],
        "Baseline Start-Bestand": [3000, 1500],
        "Preis pro Stück (€)": [12.50, 8.90],
    }
    # Forecast-Spalten t+1 bis t+12
    for i in range(1, 13):
        data[f"Forecast t+{i}"] = [250 + i*2, 180 + i*3]

    df = pd.DataFrame(data)
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Inputs")
    output.seek(0)
    return output

# -------------------------
# Berechnungslogik
# -------------------------
def calculate_inventory(df):
    results = []
    for _, row in df.iterrows():
        sku = row["SKU"]
        mape = row["MAPE (%)"] / 100
        lead_time = row["Supply Lead Time (Monate)"]
        service_level = row["Service Level Ziel (%)"] / 100
        order_freq = row["Order Frequency (Monate)"]
        baseline_stock = row["Baseline Start-Bestand"]
        price = row["Preis pro Stück (€)"]

        forecasts = [row[f"Forecast t+{i}"] for i in range(1, 13)]
        avg_monthly_demand = np.mean(forecasts)

        # Sicherheitsbestand: einfache Formel (σ * z-Wert)
        z_value = 1.65 if service_level == 0.95 else 2.05 if service_level >= 0.98 else 1.28
        demand_std = avg_monthly_demand * mape
        safety_stock = demand_std * np.sqrt(lead_time) * z_value

        # Zielbestand = Sicherheitsbestand + erwarteter Bedarf während Lead Time
        target_stock = safety_stock + avg_monthly_demand * lead_time

        # Empfohlene Coverage (Monate)
        coverage_months = target_stock / avg_monthly_demand

        # Bestellmenge im nächsten Zyklus
        order_qty = max(0, target_stock - baseline_stock)

        # Inventar-Reduktion
        inv_reduction_units = baseline_stock - target_stock
        inv_reduction_pct = inv_reduction_units / baseline_stock * 100
        inv_reduction_value = inv_reduction_units * price

        results.append({
            "SKU": sku,
            "Empfohlene Coverage (Monate)": round(coverage_months, 2),
            "Sicherheitsbestand (Stück)": round(safety_stock),
            "Sicherheitsbestand (€)": round(safety_stock * price, 2),
            "Zielbestand (Stück)": round(target_stock),
            "Zielbestand (€)": round(target_stock * price, 2),
            "Empfohlene Bestellmenge (Stück)": round(order_qty),
            "Erreichtes Service Level (%)": round(service_level * 100, 1),
            "Inventar-Reduktion (Stück)": round(inv_reduction_units),
            "Inventar-Reduktion (%)": round(inv_reduction_pct, 1),
            "Inventar-Reduktion (€)": round(inv_reduction_value, 2),
        })

    return pd.DataFrame(results)

# -------------------------
# Streamlit UI
# -------------------------
st.title("📦 Bestands-Optimierer")

st.markdown("""
Dieses Tool berechnet auf Basis von Prognosegüte, Lead Time und Service Level 
den optimalen Sicherheits- und Zielbestand für mehrere SKUs.
""")

# Download Template
st.download_button(
    label="📥 Excel Template herunterladen",
    data=create_excel_template(),
    file_name="inventory_template.xlsx",
    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
)

uploaded_file = st.file_uploader("📤 Lade deine Excel/CSV mit den Eingaben hoch", type=["xlsx", "csv"])

if uploaded_file:
    if uploaded_file.name.endswith(".csv"):
        df_input = pd.read_csv(uploaded_file)
    else:
        df_input = pd.read_excel(uploaded_file, sheet_name="Inputs")

    st.subheader("Eingabedaten")
    st.dataframe(df_input)

    df_results = calculate_inventory(df_input)

    st.subheader("Ergebnisse")
    st.dataframe(df_results)

    # Download Results
    output = BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df_results.to_excel(writer, index=False, sheet_name="Results")
    output.seek(0)

    st.download_button(
        label="📥 Ergebnisse als Excel herunterladen",
        data=output,
        file_name="inventory_results.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    )
