import os
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import scipy.stats as stats
from matplotlib.patches import Patch

def main():
    # -------------------------------------------------------------------------
    # 1. FILE PATH DEFINITIONS & DATA LOADING
    # -------------------------------------------------------------------------
    file_name = "ceded_premiums_matches.xlsx"
    sheet_name = "Unique Ceded Premiums"
    
    # Verify local existence of Excel file
    if not os.path.exists(file_name):
        raise FileNotFoundError(
            f"Could not find '{file_name}' in your current working directory ({os.getcwd()}).\n"
            f"Please ensure the Excel file is saved in this directory!"
        )

    print(f"Reading '{sheet_name}' from {file_name}...")
    
    try:
        df = pd.read_excel(file_name, sheet_name=sheet_name)
        # Strip trailing/leading spaces from headers
        df.columns = df.columns.str.strip()
    except Exception as e:
        print(f"Error reading the Excel sheet: {e}")
        print("Please verify that openpyxl is installed in your conda environment: pip install openpyxl")
        return

    # -------------------------------------------------------------------------
    # SPONSOR COLOR MAPPING & SCHEME DEFINITIONS
    # -------------------------------------------------------------------------
    sponsor_colors = {
        "W. R. Berkley Corporation": "#5B9BD5",  # Light Blue
        "AXIS Capital": "#70AD47",               # Green
        "RenaissanceRe": "#7030A0",              # Purple
        "Everest Re": "#ED7D31",                 # Orange
        "Aspen": "#FFC000"                        # Yellow
    }
    
    fit_line_color = "#D9534F"                   # Red for all regression lines

    def get_color_list(sponsor_series):
        return [sponsor_colors.get(s, "#A5A5A5") for s in sponsor_series]

    # Clean data subset
    reg_df = df.dropna(subset=["size_millions", "Ceded Premiums ($M)"]).copy()
    total_n = len(reg_df)

    # Common legend handles for sponsors
    sponsor_handles = [
        Patch(facecolor=color, edgecolor="black", label=sp.replace(" Corporation", "")) 
        for sp, color in sponsor_colors.items() if sp in reg_df["Sponsor"].values
    ]

    # -------------------------------------------------------------------------
    # WINDOW 1: OVERALL SCATTER PLOT (RAW DATA ONLY - NO FIT LINE)
    # -------------------------------------------------------------------------
    print("Generating Window #1: Overall Scatter Plot (Raw Data)...")
    fig1 = plt.figure(1, figsize=(7.5, 6.0), dpi=100)
    ax1 = fig1.add_subplot(111)
    
    # Scatter plot color-coded by sponsor
    ax1.scatter(
        reg_df["size_millions"], reg_df["Ceded Premiums ($M)"], 
        color=get_color_list(reg_df["Sponsor"]), 
        edgecolor="black", linewidth=0.8, s=90, alpha=0.9, zorder=3
    )
    
    ax1.set_title("Net Ceded Premiums vs. Sidecar Capitalization", fontsize=20, fontweight="bold", pad=12)
    ax1.set_xlabel("Sidecar Capitalization ($M)", fontsize=15, fontweight="bold")
    ax1.set_ylabel("Net Ceded Premiums ($M)", fontsize=15, fontweight="bold")
    ax1.grid(True, linestyle=":", alpha=0.6)
    ax1.set_xlim(left=0)
    ax1.set_ylim(bottom=0)
    
    # n = 28 Marker Box
    ax1.text(
        0.04, 0.94, f"n = {total_n}", transform=ax1.transAxes, fontsize=10, fontweight='bold',
        verticalalignment='top', bbox=dict(boxstyle='round,pad=0.5', facecolor='white', alpha=0.92, edgecolor='#CCCCCC')
    )
    
    ax1.legend(
        handles=sponsor_handles, 
        loc="lower right", 
        fontsize=8.5, 
        frameon=True, 
        facecolor="white", 
        title="Sponsors",
        title_fontsize=9.5
    )
    fig1.tight_layout()

    # -------------------------------------------------------------------------
    # WINDOWS 2 - 6: INDIVIDUAL SPONSOR LINEAR REGRESSIONS
    # -------------------------------------------------------------------------
    sponsors_list = list(sponsor_colors.keys())
    
    for idx, sponsor_name in enumerate(sponsors_list, start=2):
        print(f"Generating Window #{idx}: Linear Regression for {sponsor_name}...")
        
        sp_df = reg_df[reg_df["Sponsor"] == sponsor_name].copy()
        x_sp = sp_df["size_millions"].values
        y_sp = sp_df["Ceded Premiums ($M)"].values
        n_sp = len(x_sp)
        
        fig = plt.figure(idx, figsize=(7.5, 6.0), dpi=100)
        ax = fig.add_subplot(111)
        
        sp_color = sponsor_colors[sponsor_name]
        
        # Plot Scatter Points
        ax.scatter(
            x_sp, y_sp, 
            color=sp_color, edgecolor="black", linewidth=0.8, s=95, alpha=0.9, zorder=3,
            label=f"{sponsor_name} Points"
        )
        
        if n_sp > 1:
            slope, intercept, r_val, p_val, std_err = stats.linregress(x_sp, y_sp)
            x_margin = max(15, (x_sp.max() - x_sp.min()) * 0.15) if x_sp.max() != x_sp.min() else 20
            x_line = np.linspace(max(0, x_sp.min() - x_margin), x_sp.max() + x_margin, 100)
            y_line = slope * x_line + intercept
            
            # Red Line of Best Fit
            ax.plot(
                x_line, y_line, 
                color=fit_line_color, linestyle="--", linewidth=2.0, 
                label=f"Fit Line ($y = {slope:.3f}x + {intercept:.3f}$)"
            )
            
            stats_text = f"r = {r_val:.4f}\nR² = {r_val**2:.4f}\nSlope = {slope:.4f}\nn = {n_sp}"
        else:
            stats_text = f"n = {n_sp}\n(Insufficient points for regression)"

        ax.set_title(f"Capital Efficiency Ratio: {sponsor_name}", fontsize=20, fontweight="bold", pad=12)
        ax.set_xlabel("Sidecar Capitalization ($M)", fontsize=15, fontweight="bold")
        ax.set_ylabel("Net Ceded Premiums ($M)", fontsize=15, fontweight="bold")
        ax.grid(True, linestyle=":", alpha=0.6)
        
        # Display Stats Box (No p-value)
        ax.text(
            0.04, 0.94, stats_text, transform=ax.transAxes, fontsize=9.0,
            verticalalignment='top', bbox=dict(boxstyle='round,pad=0.5', facecolor='white', alpha=0.92, edgecolor='#CCCCCC')
        )
        
        ax.legend(loc="lower right", fontsize=8.5, frameon=True, facecolor="white")
        fig.tight_layout()

    # -------------------------------------------------------------------------
    # WINDOW 7: EXPOSURE GROUP EFFICIENCY ("Real Exposure Group", EXCLUDING "Other")
    # -------------------------------------------------------------------------
    print("Generating Window #7: Real Exposure Group Capital Efficiency (Excluding 'Other')...")
    group_col = "Real Exposure Group"
    
    group_df = df.dropna(subset=["size_millions", "Ceded Premiums ($M)", group_col]).copy()
    
    # Exclude "Other" from analysis
    group_df = group_df[group_df[group_col] != "Other"].copy()
    
    group_df["Ceded Premium Ratio"] = group_df["Ceded Premiums ($M)"] / group_df["size_millions"]

    # Calculate Raw Simple Average
    raw_averages = group_df.groupby(group_col)["Ceded Premium Ratio"].mean() * 100

    # Calculate Sponsor-Weighted Group Average (to neutralize representation bias)
    sponsor_group_means = group_df.groupby([group_col, "Sponsor"])["Ceded Premium Ratio"].mean()
    weighted_averages = sponsor_group_means.groupby(group_col).mean() * 100

    comp_df = pd.DataFrame({
        "Unweighted (Raw) Mean": raw_averages,
        "Sponsor-Weighted Mean": weighted_averages
    }).sort_values(by="Sponsor-Weighted Mean", ascending=True)

    fig7 = plt.figure(7, figsize=(8.0, 6.0), dpi=100)
    ax7 = fig7.add_subplot(111)

    y_indices = np.arange(len(comp_df))
    bar_width = 0.35

    rects1 = ax7.barh(y_indices + bar_width/2, comp_df["Unweighted (Raw) Mean"], bar_width, label='Raw Simple Average', color='#A5A5A5', edgecolor="black", linewidth=0.5)
    rects2 = ax7.barh(y_indices - bar_width/2, comp_df["Sponsor-Weighted Mean"], bar_width, label='Sponsor-Weighted Average (Unbiased)', color='#1F4E79', edgecolor="black", linewidth=0.5)

    for rect in rects1:
        w = rect.get_width()
        ax7.annotate(f'{w:.1f}%', xy=(w, rect.get_y() + rect.get_height() / 2), xytext=(4, 0),
                     textcoords="offset points", ha='left', va='center', fontsize=8.5, fontweight='bold', color='#444444')

    for rect in rects2:
        w = rect.get_width()
        ax7.annotate(f'{w:.1f}%', xy=(w, rect.get_y() + rect.get_height() / 2), xytext=(4, 0),
                     textcoords="offset points", ha='left', va='center', fontsize=8.5, fontweight='bold', color='#1F4E79')

    ax7.set_title("Capital Efficiency by Exposure Group", fontsize=20, fontweight="bold", pad=12)
    ax7.set_xlabel("Average Capital Efficiency (%)", fontsize=20, fontweight="bold")
    ax7.set_yticks(y_indices)
    ax7.set_yticklabels(comp_df.index, fontsize=9.5)
    
    max_val = max(comp_df["Unweighted (Raw) Mean"].max(), comp_df["Sponsor-Weighted Mean"].max())
    ax7.set_xlim(0, max_val * 1.18)
    
    ax7.xaxis.grid(True, linestyle="--", alpha=0.6)
    ax7.set_axisbelow(True)
    ax7.legend(loc="lower right", fontsize=8.5, frameon=True, facecolor="white", shadow=True)
    fig7.tight_layout()

    # Save images locally
    plt.figure(1); plt.savefig("1_overall_scatter_raw.png", bbox_inches='tight', dpi=300)
    for i, sp in enumerate(sponsors_list, start=2):
        plt.figure(i); plt.savefig(f"{i}_regression_{sp.replace(' ', '_').replace('.', '')}.png", bbox_inches='tight', dpi=300)
    plt.figure(7); plt.savefig("7_real_exposure_group_efficiency.png", bbox_inches='tight', dpi=300)

    # -------------------------------------------------------------------------
    # POSITION AND DISPLAY ALL 7 WINDOWS ON SCREEN
    # -------------------------------------------------------------------------
    try:
        for fig_num in range(1, 8):
            mng = plt.figure(fig_num).canvas.manager
            # Stagger windows so all 7 are accessible on screen
            x_pos = 30 + ((fig_num - 1) % 4) * 380
            y_pos = 50 + ((fig_num - 1) // 4) * 420
            mng.window.geometry(f"420+380+{x_pos}+{y_pos}")
    except Exception:
        pass

    print("\n" + "="*65)
    print(" ALL 7 GRAPHICS GENERATED AND DISPLAYING ON YOUR SCREEN ")
    print("="*65)
    
    plt.show()

if __name__ == "__main__":
    main()
