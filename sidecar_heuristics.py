import os
import re
import html
import pandas as pd
from collections import Counter
import matplotlib.pyplot as plt
import seaborn as sns

def analyze_and_plot_heuristics():
    FILE_NAME = "proven_sidecar_contexts_2.xlsx"
    
    if not os.path.exists(FILE_NAME):
        print(f"Error: Missing workspace file '{FILE_NAME}'")
        return

    xl = pd.ExcelFile(FILE_NAME)
    
    # --------------------------------------------------------------------------
    # 1. TEXT WASHING SETUP & PHRASE OVERRIDES
    # --------------------------------------------------------------------------
    stop_words = {
        'the', 'a', 'an', 'and', 'of', 'to', 'in', 'is', 'for', 'with', 'on', 'by', 'at', 
        'from', 'this', 'was', 'were', 'our', 'we', 'inc', 'corporation', 'company', 
        'limited', 'ltd', 'year', 'ended', 'december', 'september', 'january', 'june',
        'effective', 'during', 'approximately', 'total', 'respectfully', 'statements',
        'consolidated', 'financial', 'notes', 'accompanying', 'period', 'through', 'under'
    }
    
    currency_units = {
        'million', 'billion', 'millionaire', 'billionaire', 'dollars', 'dollar', 
        'usd', 'amount', 'amounts', 'size', 'sum', 'value', 'values', 'capitalized'
    }
    
    master_exclusion_set = stop_words.union(currency_units)

    expert_structural_weights = {
        "third party": 0.95, "commitments": 1.00, "issued": 0.95, "issuance": 0.95, 
        "contributions": 0.90, "of which": 0.85, "backed": 0.85, "equity": 0.80, 
        "funding": 0.75, "invested": 0.70, "the company": 0.50, "reinsurance": 0.60
    }

    # Custom multi-word tokenizer
    def extract_custom_tokens(text):
        normalized = html.unescape(text).lower()
        normalized = normalized.replace("third-party", "third party")
        
        found_phrases = []
        target_phrases = ["third party", "of which", "the company"]
        for phrase in target_phrases:
            if phrase in normalized:
                found_phrases.append(phrase)
                normalized = normalized.replace(phrase, " ")
                
        words = re.findall(r'\b[a-z]{4,}\b', normalized)
        valid_words = [w for w in words if w not in master_exclusion_set]
        return set(found_phrases + valid_words)

    # --------------------------------------------------------------------------
    # LAYER A: UNIQUE SHEET FREQUENCY DISTRIBUTION (FIGURE 1 & FIGURE 4 SETUP)
    # --------------------------------------------------------------------------
    unique_sheet = [s for s in xl.sheet_names if "unique" in s.lower()][0]
    print(f"Ingesting text tokens from vocabulary census sheet: '{unique_sheet}'...")
    df_unique = xl.parse(unique_sheet)

    global_frequencies = Counter()
    sponsor_usage = {}
    total_sponsors_unique = df_unique['Sponsor'].nunique()

    matrix_data_unique = []
    for _, row in df_unique.iterrows():
        sponsor = str(row.get('Sponsor', '')).strip()
        sponsor_lower = sponsor.lower()
        snippet = str(row.get('Verbatim Snippet', ''))
        
        normalized_snippet = html.unescape(snippet).lower().replace("third-party", "third party")
        row_tokens = extract_custom_tokens(snippet)
        
        for token in row_tokens:
            global_frequencies[token] += 1
            if token not in sponsor_usage:
                sponsor_usage[token] = set()
            sponsor_usage[token].add(sponsor_lower)

    compiled_heuristics = []
    for word, count in global_frequencies.items():
        unique_sponsors_using_word = len(sponsor_usage[word])
        sdi = unique_sponsors_using_word / total_sponsors_unique
        base_weight = expert_structural_weights.get(word, 0.40)
        finalized_potency_weight = count * (sdi ** 2) * base_weight
        
        compiled_heuristics.append({
            "Heuristic Word": word,
            "Unique Sheet Frequency": count,
            "Sponsor Count": unique_sponsors_using_word,
            "Sponsor Diversity Index (SDI)": round(sdi, 3),
            "Finalized Potency Weight": round(finalized_potency_weight, 4)
        })

    df_distribution = pd.DataFrame(compiled_heuristics).sort_values(by="Finalized Potency Weight", ascending=False)
    df_distribution.to_csv("pure_contextual_heuristic_distribution.csv", index=False)
    top_heuristics = df_distribution.head(10)["Heuristic Word"].tolist()

    # Generate Figure 1: Unique Sheet Potency
    print("Generating Figure 1: Unique Sheet Heuristic Potency Distribution...")
    df_plot1 = df_distribution.head(12).copy()
    sns.set_theme(style="whitegrid")
    fig1, ax1 = plt.subplots(figsize=(12, 6))
    sns.barplot(x="Finalized Potency Weight", y="Heuristic Word", data=df_plot1, ax=ax1, hue="Heuristic Word", palette="viridis", legend=False, alpha=0.85)
    ax1.set_title("Top Contextual Heuristics", fontsize=20, pad=15, weight='bold')
    ax1.set_xlabel("Weight", weight='bold', fontsize=15)
    ax1.set_ylabel("Heuristic Word", weight='bold', fontsize=15)
    
    for i, (idx, row) in enumerate(df_plot1.iterrows()):
        ax1.text(row["Finalized Potency Weight"] + (df_plot1["Finalized Potency Weight"].max() * 0.01), i, 
                 f"Freq: {int(row['Unique Sheet Frequency'])} | Unique Sponsors: {int(row['Sponsor Count'])}", va='center', fontsize=9, weight='semibold', color='#333333')
    plt.tight_layout()
    plt.savefig("heuristic_potency_distribution.png", dpi=300)

    # Secondary Pass over Unique Sheet to Extract Counts for Figure 4 Matrix Mapping
    for _, row in df_unique.iterrows():
        sponsor = str(row.get('Sponsor', '')).strip()
        snippet = str(row.get('Verbatim Snippet', ''))
        normalized_snippet = html.unescape(snippet).lower().replace("third-party", "third party")
        
        for heuristic in top_heuristics:
            if heuristic in normalized_snippet:
                count_in_snippet = normalized_snippet.count(heuristic)
                matrix_data_unique.append({"Sponsor": sponsor, "Heuristic": heuristic, "Count": count_in_snippet})
            else:
                if " " not in heuristic:
                    matches = re.findall(rf'\b{heuristic}\b', normalized_snippet)
                    if matches:
                        matrix_data_unique.append({"Sponsor": sponsor, "Heuristic": heuristic, "Count": len(matches)})

    # Generate Figure 4: Exposure Matrix for Unique Worksheet
    df_matrix_unique_raw = pd.DataFrame(matrix_data_unique)
    if not df_matrix_unique_raw.empty:
        print("Generating Figure 4: Cross-Sponsor Heuristic Exposure Matrix (Deduplicated Unique Baseline)...")
        df_pivot_unique = df_matrix_unique_raw.pivot_table(index="Sponsor", columns="Heuristic", values="Count", aggfunc="sum").fillna(0).astype(int)
        df_pivot_unique = df_pivot_unique.reindex(columns=[h for h in top_heuristics if h in df_pivot_unique.columns])

        fig4, ax4 = plt.subplots(figsize=(14, 8))
        sns.heatmap(df_pivot_unique, annot=True, fmt="d", cmap="Purples", linewidths=.6, cbar_kws={'label': 'Unique Snippet Occurrences'}, ax=ax4, annot_kws={"weight": "bold", "size": 15})
        ax4.set_title("Heuristic Frequency by Sponsor", fontsize=20, pad=15, weight='bold')
        ax4.set_xlabel("Top Heuristics", fontsize=15, weight='bold')
        ax4.set_ylabel("Sponsors", fontsize=15, weight='bold')
        plt.xticks(rotation=25, ha='right')
        plt.tight_layout()
        plt.savefig("sponsor_heuristic_matrix_unique.png", dpi=300)

    # --------------------------------------------------------------------------
    # LAYER B: CUMULATIVE MATRIX TRACKING & CUMULATIVE BAR CHART (FIGURE 2 & 3)
    # --------------------------------------------------------------------------
    verified_sheet = [s for s in xl.sheet_names if "verified" in s.lower() or "clean" in s.lower()][0]
    print(f"\nIngesting cumulative references from production sheet: '{verified_sheet}'...")
    df_verified = xl.parse(verified_sheet)
    
    global_frequencies_cum = Counter()
    sponsor_usage_cum = {}
    total_sponsors_verified = df_verified['Sponsor'].nunique()

    matrix_data = []
    for _, row in df_verified.iterrows():
        sponsor = str(row.get('Sponsor', '')).strip()
        sponsor_lower = sponsor.lower()
        snippet = str(row.get('Verbatim Snippet', ''))
        
        normalized_snippet = html.unescape(snippet).lower().replace("third-party", "third party")
        row_tokens_cum = extract_custom_tokens(snippet)
        
        for token in row_tokens_cum:
            global_frequencies_cum[token] += 1
            if token not in sponsor_usage_cum:
                sponsor_usage_cum[token] = set()
            sponsor_usage_cum[token].add(sponsor_lower)
        
        for heuristic in top_heuristics:
            if heuristic in normalized_snippet:
                count_in_snippet = normalized_snippet.count(heuristic)
                matrix_data.append({"Sponsor": sponsor, "Heuristic": heuristic, "Count": count_in_snippet})
            else:
                if " " not in heuristic:
                    matches = re.findall(rf'\b{heuristic}\b', normalized_snippet)
                    if matches:
                        matrix_data.append({"Sponsor": sponsor, "Heuristic": heuristic, "Count": len(matches)})

    # Generate Figure 2: Cumulative Heatmap Matrix
    df_matrix_raw = pd.DataFrame(matrix_data)
    if not df_matrix_raw.empty:
        print("Generating Figure 2: Cross-Sponsor Heuristic Concentration Matrix (Cumulative)...")
        df_pivot = df_matrix_raw.pivot_table(index="Sponsor", columns="Heuristic", values="Count", aggfunc="sum").fillna(0).astype(int)
        df_pivot = df_pivot.reindex(columns=[h for h in top_heuristics if h in df_pivot.columns])

        fig2, ax2 = plt.subplots(figsize=(14, 8))
        sns.heatmap(df_pivot, annot=True, fmt="d", cmap="YlGnBu", linewidths=.6, cbar_kws={'label': 'Unique Snippet Occurrences'}, ax=ax2, annot_kws={"weight": "bold", "size": 15})
        ax2.set_title("Heuristic Frequency by Sponsor (Cumulative)", fontsize=20, pad=15, weight='bold')
        ax2.set_xlabel("Top Heuristics", fontsize=15, weight='bold')
        ax2.set_ylabel("Sponsors", fontsize=15, weight='bold')
        plt.xticks(rotation=25, ha='right')
        plt.tight_layout()
        plt.savefig("sponsor_heuristic_matrix.png", dpi=300)

    # Generate Figure 3: Identical Potency Chart mapped over "Verified Clean Contexts"
    print("Generating Figure 3: Verified Clean Contexts Heuristic Potency Distribution...")
    compiled_heuristics_cum = []
    for word, count in global_frequencies_cum.items():
        unique_sponsors_using_word = len(sponsor_usage_cum[word])
        sdi = unique_sponsors_using_word / total_sponsors_verified
        base_weight = expert_structural_weights.get(word, 0.40)
        finalized_potency_weight = count * (sdi ** 2) * base_weight
        
        compiled_heuristics_cum.append({
            "Heuristic Word": word,
            "Verified Sheet Frequency": count,
            "Sponsor Count": unique_sponsors_using_word,
            "Finalized Potency Weight": round(finalized_potency_weight, 4)
        })

    df_distribution_cum = pd.DataFrame(compiled_heuristics_cum).sort_values(by="Finalized Potency Weight", ascending=False)
    df_plot3 = df_distribution_cum.head(12).copy()
    
    fig3, ax3 = plt.subplots(figsize=(12, 6))
    sns.barplot(x="Finalized Potency Weight", y="Heuristic Word", data=df_plot3, ax=ax3, hue="Heuristic Word", palette="magma", legend=False, alpha=0.85)
    ax3.set_title("Top Contextual Heuristics (Cumulative)", fontsize=20, pad=15, weight='bold')
    ax3.set_xlabel("Weight", weight='bold', fontsize=15)
    ax3.set_ylabel("Heuristic Word", weight='bold', fontsize=15)
    
    for i, (idx, row) in enumerate(df_plot3.iterrows()):
        ax3.text(row["Finalized Potency Weight"] + (df_plot3["Finalized Potency Weight"].max() * 0.01), i, 
                 f"Freq: {int(row['Verified Sheet Frequency'])} | Unique Sponsors: {int(row['Sponsor Count'])}", va='center', fontsize=9, weight='semibold', color='#333333')
    plt.tight_layout()
    plt.savefig("heuristic_potency_distribution_cumulative.png", dpi=300)
    print("Success! Generated all four comparative visual layouts.")
    
    plt.show()

if __name__ == "__main__":
    analyze_and_plot_heuristics()
