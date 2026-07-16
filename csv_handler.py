import pandas as pd


def load_csv(file_path):

    df = pd.read_csv(file_path, encoding='utf-8-sig')

    # Remove hidden spaces/BOM characters
    df.columns = df.columns.str.strip()

    print("Detected Columns:")
    print(df.columns.tolist())

    required_columns = [
        'date',
        'morning_in',
        'morning_out',
        'afternoon_in',
        'afternoon_out',
        'accomplishment'
    ]

    for col in required_columns:
        if col not in df.columns:
            raise ValueError(f"Missing required column: '{col}'\n\n"
                             f"Your CSV must have these columns:\n"
                             f"  date, morning_in, morning_out, "
                             f"afternoon_in, afternoon_out, accomplishment\n\n"
                             f"Found columns: {df.columns.tolist()}")

    # Normalize date column to YYYY-MM-DD regardless of input format
    # Handles: 3/3/2025, 03/03/2025, 2025-03-03, March 3 2025, etc.
    df['date'] = pd.to_datetime(df['date'], dayfirst=False).dt.strftime('%Y-%m-%d')

    return df