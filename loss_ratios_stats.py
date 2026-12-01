import os
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import matplotlib.dates as mdates
import seaborn as sns
from scipy import stats

def main():
    file_name = "ceded_premiums_matches_extended.xlsx"
    sheet_name = "Unique Ceded Premiums"
    
    if not os.path.exists(file_name):
        raise FileNotFoundError(f"Could not find '{file_name}'. Ensure it is in your working directory.")

    df = pd.read_excel(file_name, sheet_name=sheet_name)
    df.columns = df.columns.str.strip()

    # Automatically map size_millions / Size to Sidecar Capitalization ($M) if missing
    if "Sidecar Capitalization ($M)" not in df.columns:
        if "size_millions" in df.columns:
            df["Sidecar Capitalization ($M)"] = pd.to_numeric(df["size_millions"], errors="coerce")
        elif "Size" in df.columns:
            df["Sidecar Capitalization ($M)"] = pd.to_numeric(
                df["Size"].astype(str).str.replace(r'[^\d.]', '', regex=True), errors="coerce"
            )

    # -------------------------------------------------------------------------
    # 1. FILTER & CLEAN DATA (Only Verified Loss Ratios)
    # -------------------------------------------------------------------------
    loss_df = df.dropna(subset=["Sidecar Loss Ratio (%)"]).copy()
    loss_df["Sidecar Loss Ratio (%)"] = pd.to_numeric(loss_df["Sidecar Loss Ratio (%)"], errors="coerce")
    loss_df["Ceded Premiums ($M)"] = pd.to_numeric(loss_df["Ceded Premiums ($M)"], errors="coerce")
    loss_df["Sidecar Year"] = pd.to_numeric(loss_df["Sidecar Year"], errors="coerce")
    loss_df["Sidecar Capitalization ($M)"] = pd.to_numeric(loss_df["Sidecar Capitalization ($M)"], errors="coerce")

    print(f"Found {len(loss_df)} records with verified Loss Ratio figures.")

    # -------------------------------------------------------------------------
    # GRAPHIC 1: MT. LOGAN RE HISTORICAL LOSS RATIO TREND & RECAPITALIZATION TIMELINE
    # -------------------------------------------------------------------------
    logan_df = loss_df[loss_df["Reinsurance Sidecar"].str.contains("Logan", case=False, na=False)].sort_values("Sidecar Year").copy()
    logan_df["Date"] = pd.to_datetime(logan_df["Sidecar Year"].astype(int).astype(str) + "-01-01")

    fig1, ax1 = plt.subplots(figsize=(13, 7.5), dpi=100)
    ax1.plot(logan_df["Date"], logan_df["Sidecar Loss Ratio (%)"], marker='o', color='#1F4E79', linewidth=2.5, markersize=8, label="Mt. Logan Re Loss Ratio (%)", zorder=3)
    ax1.axhline(100, color='#D9534F', linestyle='--', linewidth=1.5, label="100% Breakeven Line", zorder=2)

    for _, row in logan_df.iterrows():
        dt = row["Date"]
        yr = row["Sidecar Year"]
        lr = row["Sidecar Loss Ratio (%)"]
        if pd.notnull(dt) and pd.notnull(lr):
            if yr in [2017, 2018]:
                ax1.annotate(f"{lr:.1f}%", (dt, lr), textcoords="offset points", xytext=(0, 10), ha='center', fontweight='bold', color='#D9534F', fontsize=9.5)
            elif yr in [2015, 2016]:
                ax1.annotate(f"{lr:.1f}%", (dt, lr), textcoords="offset points", xytext=(0, -14), ha='center', fontweight='bold', fontsize=8.5)
            else:
                ax1.annotate(f"{lr:.1f}%", (dt, lr), textcoords="offset points", xytext=(0, 8), ha='center', fontweight='bold', fontsize=8.5)

    recap_events = [
        {"date": "2013-01-01", "label": "Inception (Jan 2013)\n$250M", "y": 142, "ha": "left", "x_off": 5},
        {"date": "2014-10-01", "label": "Recap (Oct 2014)\n~$480M", "y": 115, "ha": "right", "x_off": -5},
        {"date": "2015-01-01", "label": "Recap (Jan 2015)\n~$810M", "y": 142, "ha": "left", "x_off": 5},
        {"date": "2016-01-01", "label": "Recap 2016:\n• Jan: $860M\n• Apr: $1.00B", "y": 80, "ha": "right", "x_off": -6},
        {"date": "2017-07-01", "label": "Recap (Jul 2017)\n$949M", "y": 60, "ha": "right", "x_off": -6},
        {"date": "2018-01-01", "label": "Recap (Jan 2018)\n$1.03B", "y": 42, "ha": "left", "x_off": 6}
    ]

    for event in recap_events:
        event_date = pd.to_datetime(event["date"])
        ax1.axvline(x=event_date, color='crimson', linestyle='--', linewidth=1.2, alpha=0.75, zorder=1)
        ax1.annotate(
            event["label"],
            xy=(event_date, event["y"]),
            xytext=(event["x_off"], 0),
            textcoords="offset points",
            color='crimson',
            fontsize=8,
            fontweight='bold',
            ha=event["ha"],
            va='center',
            bbox=dict(boxstyle='round,pad=0.25', facecolor='white', edgecolor='crimson', alpha=0.9, linewidth=0.8)
        )

    ax1.xaxis.set_major_locator(mdates.YearLocator())
    ax1.xaxis.set_major_formatter(mdates.DateFormatter('%Y'))
    fig1.autofmt_xdate(rotation=45)

    ax1.set_title("1. Mt. Logan Re Volatility & Sidecar Capitalization Timeline (2013–2024)\n[Property Catastrophe Tail Risk Impact & Recapitalization Events]", fontsize=12, fontweight="bold", pad=15)
    ax1.set_xlabel("Sidecar Year", fontsize=9.5, fontweight="bold")
    ax1.set_ylabel("Sidecar Loss Ratio (%)", fontsize=9.5, fontweight="bold")
    ax1.set_ylim(10, 165)
    ax1.grid(True, linestyle=":", alpha=0.6)
    ax1.legend(loc="upper right", frameon=True, facecolor="white")
    fig1.tight_layout()

    # -------------------------------------------------------------------------
    # GRAPHIC 2: SPONSOR / SIDECAR AVERAGE LOSS RATIO COMPARISON
    # -------------------------------------------------------------------------
    fig2, ax2 = plt.subplots(figsize=(7.5, 5.0), dpi=100)
    sponsor_avg = loss_df.groupby("Sponsor")["Sidecar Loss Ratio (%)"].agg(["mean", "count"]).reset_index()
    bars = ax2.bar(sponsor_avg["Sponsor"], sponsor_avg["mean"], color=["#5B9BD5", "#ED7D31"], edgecolor="black", width=0.45)
    
    for bar in bars:
        h = bar.get_height()
        ax2.annotate(f"{h:.1f}%", xy=(bar.get_x() + bar.get_width()/2, h), xytext=(0, 4),
                    textcoords="offset points", ha='center', va='bottom', fontweight='bold')

    ax2.set_title("2. Average Loss Ratio by Sponsor (Verified Records)", fontsize=11, fontweight="bold", pad=12)
    ax2.set_ylabel("Mean Loss Ratio (%)", fontsize=9.5, fontweight="bold")
    ax2.set_ylim(0, max(sponsor_avg["mean"]) * 1.25)
    ax2.grid(axis='y', linestyle=":", alpha=0.6)
    fig2.tight_layout()

    # -------------------------------------------------------------------------
    # GRAPHIC 3: CEDED PREMIUM VOLUME VS. LOSS RATIO (LINEAR REGRESSION)
    # -------------------------------------------------------------------------
    fig3, ax3 = plt.subplots(figsize=(8.0, 5.5), dpi=100)
    scatter_df = loss_df.dropna(subset=["Ceded Premiums ($M)", "Sidecar Loss Ratio (%)"])

    x = scatter_df["Ceded Premiums ($M)"].values
    y = scatter_df["Sidecar Loss Ratio (%)"].values

    ax3.scatter(x, y, color="#1F4E79", edgecolor="black", s=80, alpha=0.8, label="Observed Data", zorder=2)

    if len(x) > 1:
        res = stats.linregress(x, y)
        x_seq = np.linspace(x.min(), x.max(), 100)
        y_pred = res.slope * x_seq + res.intercept

        ax3.plot(x_seq, y_pred, color="crimson", linewidth=2, linestyle="-", label="Linear Regression Fit", zorder=3)

        stats_text = (
            f"Linear Regression:\n"
            f"Slope: {res.slope:.4f}\n"
            f"Intercept: {res.intercept:.2f}\n"
            f"R²: {res.rvalue**2:.4f}\n"
            f"p-value: {res.pvalue:.4f}\n"
            f"Std Error: {res.stderr:.4f}"
        )
        ax3.text(0.05, 0.95, stats_text, transform=ax3.transAxes, verticalalignment='top',
                 bbox=dict(boxstyle='round,pad=0.5', facecolor='white', edgecolor='gray', alpha=0.9),
                 fontsize=9, family='monospace')

    ax3.set_title("3. Ceded Premium Volume vs. Sidecar Loss Ratio", fontsize=11, fontweight="bold", pad=12)
    ax3.set_xlabel("Ceded Premiums ($M)", fontsize=9.5, fontweight="bold")
    ax3.set_ylabel("Sidecar Loss Ratio (%)", fontsize=9.5, fontweight="bold")
    ax3.grid(True, linestyle=":", alpha=0.6)
    ax3.legend(loc="upper right", frameon=True, facecolor="white")
    fig3.tight_layout()

    # -------------------------------------------------------------------------
    # GRAPHIC 4: MT. LOGAN RE CAPITALIZATION OVER TIME BAR GRAPH
    # -------------------------------------------------------------------------
    fig4, ax4 = plt.subplots(figsize=(10.0, 5.5), dpi=100)
    logan_cap = logan_df.dropna(subset=["Sidecar Capitalization ($M)"])

    if not logan_cap.empty:
        bars4 = ax4.bar(logan_cap["Sidecar Year"].astype(int).astype(str), logan_cap["Sidecar Capitalization ($M)"],
                        color="#1F4E79", edgecolor="black", width=0.5)
        
        for bar in bars4:
            h = bar.get_height()
            ax4.annotate(f"${h:.0f}M", xy=(bar.get_x() + bar.get_width()/2, h), xytext=(0, 4),
                        textcoords="offset points", ha='center', va='bottom', fontweight='bold', fontsize=8.5)

    ax4.set_title("4. Mt. Logan Re Capitalization Over Time (2013–2024)", fontsize=11, fontweight="bold", pad=12)
    ax4.set_xlabel("Sidecar Year", fontsize=9.5, fontweight="bold")
    ax4.set_ylabel("Sidecar Capitalization ($M)", fontsize=9.5, fontweight="bold")
    ax4.grid(axis='y', linestyle=":", alpha=0.6)
    fig4.tight_layout()

    # -------------------------------------------------------------------------
    # GRAPHIC 5: SIDECAR CAPITALIZATION VS. LOSS RATIO (LINEAR REGRESSION)
    # -------------------------------------------------------------------------
    fig5, ax5 = plt.subplots(figsize=(8.0, 5.5), dpi=100)
    cap_scatter_df = loss_df.dropna(subset=["Sidecar Capitalization ($M)", "Sidecar Loss Ratio (%)"]).copy()

    x_cap = cap_scatter_df["Sidecar Capitalization ($M)"].values
    y_cap = cap_scatter_df["Sidecar Loss Ratio (%)"].values

    ax5.scatter(x_cap, y_cap, color="#1F4E79", edgecolor="black", s=80, alpha=0.8, label="Observed Data", zorder=2)

    if len(x_cap) > 1:
        res_cap = stats.linregress(x_cap, y_cap)
        x_cap_seq = np.linspace(x_cap.min(), x_cap.max(), 100)
        y_cap_pred = res_cap.slope * x_cap_seq + res_cap.intercept

        ax5.plot(x_cap_seq, y_cap_pred, color="crimson", linewidth=2, linestyle="-", label="Linear Regression Fit", zorder=3)

        stats_text_cap = (
            f"Linear Regression:\n"
            f"Slope: {res_cap.slope:.4f}\n"
            f"Intercept: {res_cap.intercept:.2f}\n"
            f"R²: {res_cap.rvalue**2:.4f}\n"
            f"p-value: {res_cap.pvalue:.4f}\n"
            f"Std Error: {res_cap.stderr:.4f}"
        )
        ax5.text(0.05, 0.95, stats_text_cap, transform=ax5.transAxes, verticalalignment='top',
                 bbox=dict(boxstyle='round,pad=0.5', facecolor='white', edgecolor='gray', alpha=0.9),
                 fontsize=9, family='monospace')

    ax5.set_title("5. Sidecar Capitalization vs. Sidecar Loss Ratio", fontsize=11, fontweight="bold", pad=12)
    ax5.set_xlabel("Sidecar Capitalization ($M)", fontsize=9.5, fontweight="bold")
    ax5.set_ylabel("Sidecar Loss Ratio (%)", fontsize=9.5, fontweight="bold")
    ax5.grid(True, linestyle=":", alpha=0.6)
    ax5.legend(loc="upper right", frameon=True, facecolor="white")
    fig5.tight_layout()

    plt.show()

if __name__ == "__main__":
    main()
