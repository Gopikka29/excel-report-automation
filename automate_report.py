import pandas as pd
from openpyxl import load_workbook
from openpyxl.chart import BarChart, Reference

def load_data(path="raw_data.xlsx"):
    # expects columns: Date, Category, Amount, Description (Description optional)
    return pd.read_excel(path)

def clean_data(df):
    # Basic cleaning steps
    df = df.copy()
    # Drop completely empty rows
    df.dropna(how="all", inplace=True)
    # Ensure Date column exists and parse it
    if "Date" in df.columns:
        df['Date'] = pd.to_datetime(df['Date'], errors='coerce')
    # Ensure Amount column numeric
    if "Amount" in df.columns:
        df['Amount'] = pd.to_numeric(df['Amount'], errors='coerce').fillna(0)
    # Fill missing Category
    if "Category" in df.columns:
        df['Category'] = df['Category'].fillna("Unknown")
    return df

def create_summary(df):
    # Group by Category and sum Amount
    if "Category" in df.columns and "Amount" in df.columns:
        summary = df.groupby("Category", dropna=False)["Amount"].sum().reset_index()
        summary = summary.sort_values("Amount", ascending=False)
    else:
        summary = pd.DataFrame(columns=["Category", "Amount"])
    return summary

def save_report(cleaned_df, summary_df, out_path="Final_Report.xlsx"):
    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        cleaned_df.to_excel(writer, sheet_name="Cleaned Data", index=False)
        summary_df.to_excel(writer, sheet_name="Summary", index=False)

    # Add a bar chart on the Summary sheet
    wb = load_workbook(out_path)
    ws = wb["Summary"]

    if summary_df.shape[0] >= 1:
        chart = BarChart()
        chart.title = "Category-wise Amount"
        # data including header row
        data = Reference(ws, min_col=2, min_row=1, max_row=len(summary_df)+1)
        cats = Reference(ws, min_col=1, min_row=2, max_row=len(summary_df)+1)
        chart.add_data(data, titles_from_data=True)
        chart.set_categories(cats)
        ws.add_chart(chart, "E2")
        wb.save(out_path)

def main():
    print("Loading raw_data.xlsx...")
    df = load_data("raw_data.xlsx")
    print(f"Loaded {len(df)} rows.")
    cleaned = clean_data(df)
    print(f"After cleaning: {len(cleaned)} rows.")
    summary = create_summary(cleaned)
    print("Summary created:")
    print(summary.head())
    save_report(cleaned, summary)
    print("Final_Report.xlsx written successfully.")

if __name__ == '__main__':
    main()