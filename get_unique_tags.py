import pandas as pd
import re
import math

INPUT_FILE = "input.xlsx"
OUTPUT_PREFIX = "output"
MAX_ROWS = 500


def clean_value(text):
    text = text.strip()
    text = re.sub(r'[^a-zA-Z0-9\-_ ]', '', text)
    text = re.sub(r'\s+', ' ', text)
    text = text.strip()
    return text


def extract_unique_values(series):
    unique_values = {}
    # key = lowercase version, value = original cleaned text

    for cell in series.dropna():
        items = str(cell).split(",")

        for item in items:
            clean_item = clean_value(item)
            if clean_item:
                key = clean_item.lower()
                if key not in unique_values:
                    unique_values[key] = clean_item  # preserve original capitalization

    return list(unique_values.values())


def process_excel(input_file):
    df = pd.read_excel(input_file)

    # Normalize column names
    df.columns = df.columns.str.strip().str.lower()

    print("📄 Detected columns:", list(df.columns))

    final_data = []

    column_mapping = {
        "genre": "genre",
        "mood": "mood",
        "tags": "tags"
    }

    found_any_column = False

    for column, label_type in column_mapping.items():
        if column in df.columns:
            found_any_column = True
            print(f"✅ Processing column: {column}")

            unique_values = extract_unique_values(df[column])

            for value in unique_values:
                final_data.append({
                    "name": value,
                    "labelType": label_type
                })
        else:
            print(f"⚠️ Skipping missing column: {column}")

    # ❌ If no valid columns found → stop
    if not found_any_column:
        raise ValueError("❌ No valid columns (Genre/Mood/Tags) found in file.")

    final_df = pd.DataFrame(final_data)

    # ✅ Safe sort (only if data exists)
    if not final_df.empty:
        final_df = final_df.sort_values(by=["labelType", "name"]).reset_index(drop=True)

    return final_df


def split_and_save(df):
    total_rows = len(df)

    if total_rows == 0:
        print("❌ No data to write.")
        return

    num_files = math.ceil(total_rows / MAX_ROWS)

    print(f"📊 Total rows: {total_rows}")
    print(f"📁 Creating {num_files} file(s)...")

    for i in range(num_files):
        start = i * MAX_ROWS
        end = start + MAX_ROWS

        chunk = df.iloc[start:end]

        excel_file = f"{OUTPUT_PREFIX}_{i+1}.xlsx"
        csv_file = f"{OUTPUT_PREFIX}_{i+1}.csv"

        chunk.to_excel(excel_file, index=False)
        chunk.to_csv(csv_file, index=False)

        print(f"✅ Created: {excel_file} & {csv_file}")


if __name__ == "__main__":
    final_df = process_excel(INPUT_FILE)
    split_and_save(final_df)
