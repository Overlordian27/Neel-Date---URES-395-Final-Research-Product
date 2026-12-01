import os
import re
import html
import urllib.request
import pandas as pd
import numpy as np


def clean_html_content(raw_html):
    """
    Strips raw HTML tags and boilerplate code to create
    a clean, standardized text stream for regex window analysis.
    """
    text = html.unescape(raw_html)
    text = re.sub(r'<script[^>]*>[\s\S]*?</script>', ' ', text, flags=re.IGNORECASE)
    text = re.sub(r'<style[^>]*>[\s\S]*?</style>', ' ', text, flags=re.IGNORECASE)
    text = re.sub(r'<[^>]+>', ' ', text)
    text = re.sub(r'\s+', ' ', text)
    return text.lower().replace("third-party", "third party")


def run_generalized_sidecar_predictor():

    DATA_MASTER = "artemis_final_sponsor_matches.xlsx"
    CONTEXT_MASTER = "proven_sidecar_contexts_2.xlsx"

    if not os.path.exists(DATA_MASTER) or not os.path.exists(CONTEXT_MASTER):
        print("CRITICAL ERROR: High-priority data source files missing from workspace folder.")
        return

    print("Initializing Unsupervised Context Predictor Engine...")

    # --------------------------------------------------------------------------
    # 1. LOAD MASTER REFERENCE DATABASE FOR DATE/SIZE INTEGRITY
    # --------------------------------------------------------------------------
    print("Caching timeline benchmarks from master Artemis database...")
    df_artemis = pd.read_excel(DATA_MASTER, sheet_name="Data")

    # Create standardized lookup keys combining Sponsor + Sidecar vehicle name
    df_artemis['lookup_key'] = (
        df_artemis['Sponsor'].astype(str).str.strip().str.lower()
        + "|||"
        + df_artemis['Reinsurance Sidecar'].astype(str).str.strip().str.lower()
    )
    artemis_lookup = df_artemis.set_index('lookup_key')

    # --------------------------------------------------------------------------
    # 2. LOAD AND STABILIZE HEURISTIC CORE VALUES (THE "UNIQUE" FILTER)
    # --------------------------------------------------------------------------
    xl_context = pd.ExcelFile(CONTEXT_MASTER)
    df_unique = xl_context.parse(
        [s for s in xl_context.sheet_names if "unique" in s.lower()][0]
    )

    expert_weights = {
        "third party": 1.00,
        "commitments": 1.00,
        "issued": 0.95,
        "issuance": 0.95,
        "contributions": 0.90,
        "of which": 0.85,
        "backed": 0.85,
        "equity": 0.80,
        "funding": 0.75,
        "invested": 0.70,
        "the company": 0.50,
        "reinsurance": 0.60,
    }

    heuristic_vocab = {}

    for _, row in df_unique.iterrows():
        snippet = html.unescape(
            str(row.get('Verbatim Snippet', ''))
        ).lower().replace("third-party", "third party")

        for word in expert_weights.keys():
            if word in snippet:
                heuristic_vocab[word] = expert_weights[word]

    # --------------------------------------------------------------------------
    # 3. INGEST HISTORICAL FILING LOOPS (THE "VERIFIED CLEAN" TRACKING)
    # --------------------------------------------------------------------------
    df_verified_clean = xl_context.parse(
        [
            s
            for s in xl_context.sheet_names
            if "verified" in s.lower() or "clean" in s.lower()
        ][0]
    )

    predictions_ledger = []

    print("Processing structural loops across target listings...")

    for idx, row in df_verified_clean.iterrows():

        sponsor = str(row.get('Sponsor', '')).strip()
        sidecar_actual_name = str(row.get('Sidecar Name', '')).strip()

        # Pull transactional timeline keys dynamically out of Master Database
        lookup_key = sponsor.lower() + "|||" + sidecar_actual_name.lower()

        master_date = "N/A"
        master_actual_size = np.nan

        if lookup_key in artemis_lookup.index:

            match_row = artemis_lookup.loc[lookup_key]

            # Handle standard Series vs DataFrame extraction variants gracefully
            if isinstance(match_row, pd.DataFrame):
                match_row = match_row.iloc[0]

            master_date = str(match_row.get('Date', 'N/A')).strip()
            master_actual_size = match_row.get('size_millions', np.nan)

        else:
            # Fallback to local context file values if lookup window drops out
            master_date = str(row.get('Date', 'N/A')).strip()
            master_actual_size = row.get('Actual Size ($M)', np.nan)

        # Strip text fragment trackers to globally parse the entire document blindly
        raw_url = str(row.get('Direct Highlight Hyperlink', ''))
        unbiased_url = (
            raw_url.split('#::text=')[0]
            if '#::text=' in raw_url
            else raw_url
        )

        # --------------------------------------------------------------------------
        # 4. GLOBAL SOURCE DOCUMENT ACQUISITION LAYER
        # --------------------------------------------------------------------------
        global_text_stream = ""

        if unbiased_url.startswith("http"):
            try:
                print(
                    f" -> Live fetching full unbiased document context for: "
                    f"{sponsor} ({sidecar_actual_name})..."
                )

                req = urllib.request.Request(
                    unbiased_url,
                    headers={
                        'User-Agent': (
                            'Mozilla/5.0 (Windows NT 10.0; Win64; x64)'
                        )
                    },
                )

                with urllib.request.urlopen(req, timeout=15) as response:
                    raw_html = response.read().decode(
                        'utf-8',
                        errors='ignore'
                    )
                    global_text_stream = clean_html_content(raw_html)

            except Exception as e:
                print(
                    f"    [Warning] Network download bypassed or timed out: {e}"
                )

        if not global_text_stream:
            print("    [Fallback] Processing via localized text segment matrix...")
            global_text_stream = html.unescape(
                str(row.get('Verbatim Snippet', ''))
            ).lower().replace("third-party", "third party")

        # --------------------------------------------------------------------------
        # 5. SLIDING WINDOW CONTEXT EVALUATOR & SCORING ARRAY
        # --------------------------------------------------------------------------
        money_regex = r'\$\s*([0-9]+(?:\.[0-9]+)?)\s*(million|billion|m|b)?\b'
        candidates = list(re.finditer(money_regex, global_text_stream))

        best_candidate_size = "Extraction Failed"
        highest_calculated_score = -1.0
        matched_context_text = ""

        for match in candidates:

            try:
                raw_num = float(match.group(1))
            except ValueError:
                continue

            scale = match.group(2)

            normalized_val_m = raw_num
            if scale in ['billion', 'b']:
                normalized_val_m = raw_num * 1000.0

            if normalized_val_m < 1.0 or normalized_val_m > 15000.0:
                continue

            match_start, match_end = match.start(), match.end()

            window_start = max(0, match_start - 250)
            window_end = min(len(global_text_stream), match_end + 250)

            context_window_text = global_text_stream[
                window_start:window_end
            ]

            base_window_score = 0.0

            for key_token, weight in heuristic_vocab.items():

                if key_token in context_window_text:

                    token_positions = [
                        m.start()
                        for m in re.finditer(
                            re.escape(key_token),
                            context_window_text
                        )
                    ]

                    min_distance = (
                        min([abs(pos - 250) for pos in token_positions])
                        if token_positions
                        else 250
                    )

                    distance_penalty_factor = (
                        1.0 / (1.0 + (min_distance * 0.005))
                    )

                    base_window_score += (
                        weight * distance_penalty_factor
                    )

            if base_window_score > highest_calculated_score:
                highest_calculated_score = base_window_score
                best_candidate_size = normalized_val_m
                matched_context_text = context_window_text.strip()

        # Calculate residual scaling errors
        error_margin = np.nan
        is_accurate = "N/A"

        if (
            isinstance(master_actual_size, (int, float))
            and isinstance(best_candidate_size, (int, float))
        ):
            error_margin = float(
                best_candidate_size - master_actual_size
            )

            is_accurate = (
                "True Match"
                if abs(error_margin) < 0.01
                else "Variance Flagged"
            )

        predictions_ledger.append(
            {
                "Unique Sponsor Target": sponsor,
                "Hidden Tracked Vehicle": sidecar_actual_name,
                "Date": master_date,
                "Predicted Size ($M)": best_candidate_size,
                "Actual Size ($M)": master_actual_size,
                "Absolute Scale Variance": (
                    error_margin
                    if pd.notna(error_margin)
                    else "N/A"
                ),
                "Algorithmic Prediction Success State": is_accurate,
                "Heuristic Window Confidence Score": (
                    round(highest_calculated_score, 4)
                    if highest_calculated_score >= 0
                    else 0.0
                ),
                "Unbiased Evaluation SEC URL": unbiased_url,
                "Isolated Extraction Text Window": (
                    matched_context_text[:120] + "..."
                    if matched_context_text
                    else "None Detected"
                ),
            }
        )

    # --------------------------------------------------------------------------
    # 6. STRUCTURED EXCEL SHEET GENERATOR & NATIVE LAUNCH
    # --------------------------------------------------------------------------
    df_output = pd.DataFrame(predictions_ledger)

    output_filename = "generalized_sidecar_predictions.xlsx"

    with pd.ExcelWriter(
        output_filename,
        engine='openpyxl'
    ) as writer:
        df_output.to_excel(
            writer,
            sheet_name="Predictive Metrics Ledger",
            index=False,
        )

    print("\nSuccess! Structured data models compiled cleanly.")
    print(
        f"Output File saved to local workspace path: '{output_filename}'"
    )

    try:
        os.startfile(output_filename)
        print(
            "Launching display application layout on system window engine."
        )
    except Exception as e:
        print(
            f"Note: Excel generated successfully. "
            f"System auto-open bypassed: {e}"
        )


if __name__ == "__main__":

    run_generalized_sidecar_predictor()
