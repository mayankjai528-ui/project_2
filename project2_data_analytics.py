import pandas as pd
from pathlib import Path

PROJECT_DIR = Path(__file__).resolve().parent
INPUT_FILE = PROJECT_DIR / 'Dataset for Data Analytics.xlsx'
OUTPUT_FILE = PROJECT_DIR / 'Dataset for Data Analytics - EDA Summary.xlsx'


def main():
    if not INPUT_FILE.exists():
        raise FileNotFoundError(f'Missing input file: {INPUT_FILE}')

    df = pd.read_excel(INPUT_FILE)

    # Basic shape and missing values
    summary = {
        'Metric': [
            'Total rows',
            'Total columns',
            'Missing values',
            'Duplicate rows',
        ],
        'Value': [
            len(df),
            len(df.columns),
            int(df.isna().sum().sum()),
            int(df.duplicated().sum()),
        ],
    }
    summary_df = pd.DataFrame(summary)

    # Numeric descriptive statistics
    numeric_df = df.select_dtypes(include='number')
    numeric_stats = numeric_df.describe().T
    numeric_stats['missing'] = numeric_df.isna().sum()

    # Categorical value counts for key columns
    categorical_columns = [
        'Product',
        'PaymentMethod',
        'OrderStatus',
        'CouponCode',
        'ReferralSource',
    ]
    categorical_counts = {}
    for col in categorical_columns:
        if col in df.columns:
            counts = df[col].fillna('Missing').value_counts(dropna=False)
            categorical_counts[col] = counts

    # Save analysis to a workbook
    with pd.ExcelWriter(OUTPUT_FILE, engine='openpyxl') as writer:
        df.to_excel(writer, sheet_name='Raw Data', index=False)
        summary_df.to_excel(writer, sheet_name='Dataset Summary', index=False)
        numeric_stats.to_excel(writer, sheet_name='Numeric Stats')

        for col, counts in categorical_counts.items():
            counts_df = counts.reset_index()
            counts_df.columns = [col, 'Count']
            counts_df.to_excel(writer, sheet_name=f'{col} Counts', index=False)

    print(f'EDA summary written to: {OUTPUT_FILE}')


if __name__ == '__main__':
    main()
