import json
import os

RAW_INPUT_FILE = "ai_valuations.json"
ADJUSTED_OUTPUT_FILE = "ai_valuations_adjusted.json"


def process_valuations(input_path=RAW_INPUT_FILE, output_path=ADJUSTED_OUTPUT_FILE):
    """
    Reads pure raw LLM outputs from input_path, applies Quality-Based Exit Multipliers,
    and outputs a fresh adjusted dataset to output_path. Safe to run infinitely.
    """
    if not os.path.exists(input_path):
        print(f"❌ Error: Raw file '{input_path}' not found.")
        return

    with open(input_path, 'r', encoding='utf-8') as f:
        raw_data = json.load(f)

    adjusted_records = []

    for item in raw_data:
        # Create a deep copy of the raw record
        record = json.loads(json.dumps(item))

        # 1. Store unadjusted baseline for auditability
        record["raw_price_targets"] = item.get("price_targets", {}).copy()

        # 2. Clean & normalize Quality Score
        raw_q = record.get("quality_score", 0)
        q_score = raw_q / 100.0 if raw_q > 1.0 else raw_q
        record["quality_score"] = round(q_score, 4)

        # 3. Determine Tiered Multiplier & Categorization
        if q_score >= 0.80:
            category = "Great"
            multiplier = 1.50  # Expands 10x EV/OE -> 15x EV/OE
            status = "INVESTABLE"
        elif q_score >= 0.60:
            category = "Good"
            multiplier = 1.15  # Expands 10x EV/OE -> 11.5x EV/OE
            status = "INVESTABLE"
        else:
            category = "Gruesome"
            multiplier = 0.0
            status = "REJECTED_QUALITY_FLOOR"

        record["asset_categorization"] = category
        record["valuation_status"] = status

        # 4. Apply Multiplier
        if status == "INVESTABLE":
            record["price_targets"] = {
                tier: round(price * multiplier, 2)
                for tier, price in record["raw_price_targets"].items()
            }
        else:
            record["price_targets"] = {tier: None for tier in record["raw_price_targets"]}

        # 5. Calculate Entry Spread vs Spot Price
        mkt_price = record.get("current_market_price")
        std_entry = record["price_targets"].get("standard_entry")

        if status == "INVESTABLE" and mkt_price and std_entry:
            vs_entry = round(((mkt_price - std_entry) / std_entry) * 100, 2)
            record["vs_standard_entry_pct"] = f"{vs_entry:+.2f}%"
        else:
            record["vs_standard_entry_pct"] = "N/A"

        adjusted_records.append(record)

    # Always overwrite the derived output file with fresh data
    with open(output_path, 'w', encoding='utf-8') as f:
        json.dump(adjusted_records, f, indent=2, ensure_ascii=False)

    print(f"✅ Processed {len(adjusted_records)} equities from '{input_path}' -> Saved to '{output_path}'.")


if __name__ == "__main__":
    process_valuations()