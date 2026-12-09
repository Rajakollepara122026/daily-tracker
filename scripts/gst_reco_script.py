import pandas as pd

def reconcile_gst(books_file, gstr2b_file, output_file="Reco_Report.xlsx"):
    # Load files
    df_books = pd.read_excel(books_file)
    df_2b = pd.read_excel(gstr2b_file)

    # Standardize column names (Clean spaces and lowercase)
    df_books.columns = df_books.columns.str.strip().str.lower()
    df_2b.columns = df_2b.columns.str.strip().str.lower()

    # Create matching key: GSTIN + Invoice Number
    df_books['key'] = df_books['gstin'].astype(str).str.strip() + "-" + df_books['invoice_no'].astype(str).str.strip()
    df_2b['key'] = df_2b['gstin'].astype(str).str.strip() + "-" + df_2b['invoice_no'].astype(str).str.strip()

    # Merge / Compare datasets
    merged = pd.merge(df_books, df_2b, on='key', how='outer', suffixes=('_books', '_2b'), indicator=True)

    # Categorize results
    exact_matched = merged[(merged['_merge'] == 'both') & (abs(merged['tax_books'] - merged['tax_2b']) <= 1)]
    tax_mismatch = merged[(merged['_merge'] == 'both') & (abs(merged['tax_books'] - merged['tax_2b']) > 1)]
    missing_in_2b = merged[merged['_merge'] == 'left_only']
    missing_in_books = merged[merged['_merge'] == 'right_only']

    # Export to Excel report
    with pd.ExcelWriter(output_file, engine='openpyxl') as writer:
        exact_matched.to_excel(writer, sheet_name="Matched", index=False)
        tax_mismatch.to_excel(writer, sheet_name="Tax Mismatch", index=False)
        missing_in_2b.to_excel(writer, sheet_name="Missing in 2B", index=False)
        missing_in_books.to_excel(writer, sheet_name="Not in Books", index=False)

    print(f"Reconciliation Complete! Saved to {output_file}")

# Example Run:
# reconcile_gst("Books_April.xlsx", "GSTR2B_April.xlsx")
