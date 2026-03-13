import pandas as pd
import numpy as np
import os

# Define output directory and helper function
output_dir = r"C:/Users/junaid.wash/PycharmProjects/Files/Work Orders"

def path(filename):
    return os.path.join(output_dir, filename)

# Define the full path to the Excel file
file_path = r"C:/Users/junaid.wash/PycharmProjects/Files/Work Orders/Cut to Pack-2-Sep-2025.xlsx"

# Load the Excel file and check available sheets
excel_file = pd.ExcelFile(file_path)
print("Available sheets:", excel_file.sheet_names)

# Load the 01-Sep sheet
df_01Sep = pd.read_excel(file_path, sheet_name='01-Sep')
print("Shape of 01-Sep sheet:", df_01Sep.shape)
print("\nColumn names:")
print(df_01Sep.columns.tolist())

# Identify the columns we need:
print("\nTarget columns identified:")
print("Till Date Cutting Recvd.:", df_01Sep.columns[12])
print("Till Date SEW Output Unit#01:", df_01Sep.columns[26])
print("Till Date SEW Output Unit#02:", df_01Sep.columns[27])
print("Till Date Wash Output Unit#01:", df_01Sep.columns[43])
print("Till Date Wash Output Unit#02:", df_01Sep.columns[44])
print("Till Date Pack Unit 1:", df_01Sep.columns[60])
print("Till Date Pack Unit 2:", df_01Sep.columns[61])

# Reference columns
print("\nReference columns:")
print("Customer:", df_01Sep.columns[0])
print("PO#:", df_01Sep.columns[1])
print("PO# with Color:", df_01Sep.columns[2])

# Extract the relevant columns and create a clean dataset
# FIXED: Use exact column names as they appear in the DataFrame
columns_to_keep = [
    'Customer',
    'PO#',
    'PO# with Color',
    'Till Date\nCutting\nRecvd.',
    'Till Date SEW\nOutput Unit#01',     # SEW Unit 1 (FIXED: added "SEW")
    'Till Date SEW\nOutput Unit#02',     # SEW Unit 2 (FIXED: added "SEW")
    'Till Date Wash\nOutput Unit#01',    # Wash Unit 1 (FIXED: added "Wash")
    'Till Date Wash\nOutput Unit#02',    # Wash Unit 2 (FIXED: added "Wash")
    'Till Date\nPack Unit 1',            # Pack Unit 1
    'Till Date\nPack Unit 2'             # Pack Unit 2
]

# Verify all columns exist in the DataFrame
print("\nVerifying column existence:")
for col in columns_to_keep:
    if col in df_01Sep.columns:
        print(f"✅ '{col}' - Found")
    else:
        print(f"❌ '{col}' - NOT FOUND")

# Create a subset with only these columns
df_clean = df_01Sep[columns_to_keep].copy()

# Remove rows where Customer is NaN (summary rows, etc.)
df_clean = df_clean.dropna(subset=['Customer'])

print(f"\nClean dataset shape: {df_clean.shape}")
print(f"Number of records: {len(df_clean)}")
print("\nFirst few rows:")
print(df_clean.head(3))

# Create df_processed from df_clean
df_processed = df_clean.copy()

# Rename columns for easier handling
column_mapping = {
    'Till Date\nCutting\nRecvd.': 'Till_Date_Cutting_Recvd',
    'Till Date SEW\nOutput Unit#01': 'Till_Date_SEW_Unit1',
    'Till Date SEW\nOutput Unit#02': 'Till_Date_SEW_Unit2',
    'Till Date Wash\nOutput Unit#01': 'Till_Date_Wash_Unit1',
    'Till Date Wash\nOutput Unit#02': 'Till_Date_Wash_Unit2',
    'Till Date\nPack Unit 1': 'Till_Date_Pack_Unit1',
    'Till Date\nPack Unit 2': 'Till_Date_Pack_Unit2'
}

df_processed.rename(columns=column_mapping, inplace=True)

# Convert columns to numeric, replacing any non-numeric values with 0
numeric_columns = [
    'Till_Date_Cutting_Recvd',
    'Till_Date_SEW_Unit1',
    'Till_Date_SEW_Unit2',
    'Till_Date_Wash_Unit1',
    'Till_Date_Wash_Unit2',
    'Till_Date_Pack_Unit1',
    'Till_Date_Pack_Unit2'
]

for col in numeric_columns:
    df_processed[col] = pd.to_numeric(df_processed[col], errors='coerce').fillna(0)

# Create combined totals
df_processed['Till_Date_SEW_Output_Total'] = (
    df_processed['Till_Date_SEW_Unit1'] + 
    df_processed['Till_Date_SEW_Unit2']
)
df_processed['Till_Date_Wash_Output_Total'] = (
    df_processed['Till_Date_Wash_Unit1'] + 
    df_processed['Till_Date_Wash_Unit2']
)
df_processed['Till_Date_Pack_Output_Total'] = (
    df_processed['Till_Date_Pack_Unit1'] + 
    df_processed['Till_Date_Pack_Unit2']
)

# Summary statistics
print("\nSummary Statistics for the processed data:")
print("="*50)
print(df_processed.describe())

print("\n\nData completeness:")
print("="*30)
for col in df_processed.columns[3:]:  # Skip the text columns
    non_null_count = df_processed[col].count()
    total_count = len(df_processed)
    print(f"{col}: {non_null_count}/{total_count} ({non_null_count/total_count*100:.1f}% complete)")

print("\n\nSample of records with all output values:")
print("="*45)
complete_records = df_processed[
    (df_processed['Till_Date_SEW_Output_Total'] > 0) & 
    (df_processed['Till_Date_Wash_Output_Total'] > 0) & 
    (df_processed['Till_Date_Pack_Output_Total'] > 0)
]
print(f"Records with all outputs > 0: {len(complete_records)}")
if len(complete_records) > 0:
    print(complete_records.head())


print("\n" + "="*60)
print("EXPORTING DATA TO MULTIPLE FORMATS")
print("="*60)

# 1. Save main CSV file
output_filename = path("Cut_to_Pack_Output_Summary.csv")
df_processed.to_csv(output_filename, index=False)
print(f"✅ CSV Export: {output_filename}")

# 2. Create comprehensive Excel file with multiple sheets
excel_filename = path("Cut_to_Pack_Analysis_Report.xlsx")
with pd.ExcelWriter(excel_filename, engine="openpyxl") as writer:
    # Main data sheet
    df_processed.to_excel(writer, sheet_name='Raw_Data', index=False)
    
    # Summary by customer
    customer_summary = df_processed.groupby('Customer').agg({
        'Till_Date_Cutting_Recvd': 'sum',
        'Till_Date_SEW_Output_Total': 'sum',
        'Till_Date_Wash_Output_Total': 'sum',
        'Till_Date_Pack_Output_Total': 'sum'
    }).round(0)
    customer_summary.to_excel(writer, sheet_name='Customer_Summary')
    
    # Top performers by SEW output
    top_performers = df_processed.nlargest(20, 'Till_Date_SEW_Output_Total')[
        ['Customer', 'PO#', 'PO# with Color', 'Till_Date_SEW_Output_Total',
         'Till_Date_Wash_Output_Total', 'Till_Date_Pack_Output_Total']
    ]
    top_performers.to_excel(writer, sheet_name='Top_Performers', index=False)
    
    # Records with production issues (high cutting but low output)
    df_processed['Cutting_to_SEW_Efficiency'] = (
        df_processed['Till_Date_SEW_Output_Total'] / 
        df_processed['Till_Date_Cutting_Recvd'].replace(0, 1) * 100
    ).round(2)
    
    low_efficiency = df_processed[
        (df_processed['Till_Date_Cutting_Recvd'] > 0) & 
        (df_processed['Cutting_to_SEW_Efficiency'] < 80)
    ].sort_values('Cutting_to_SEW_Efficiency')[
        ['Customer', 'PO#', 'PO# with Color', 'Till_Date_Cutting_Recvd',
         'Till_Date_SEW_Output_Total', 'Cutting_to_SEW_Efficiency']
    ]
    low_efficiency.to_excel(writer, sheet_name='Low_Efficiency_Records', index=False)

print(f"✅ Excel Export: {excel_filename} (with 4 sheets)")

# 3. Save as JSON for web applications
json_filename = path("Cut_to_Pack_Data.json")
df_processed.to_json(json_filename, orient='records', indent=2)
print(f"✅ JSON Export: {json_filename}")

# 4. Create summary statistics file
stats_filename = path("Summary_Statistics.csv")
summary_stats = df_processed.describe()
summary_stats.to_csv(stats_filename)
print(f"✅ Statistics Export: {stats_filename}")

# 5. Customer-wise performance summary
customer_performance = df_processed.groupby('Customer').agg({
    'PO#': 'count',  # Number of POs
    'Till_Date_Cutting_Recvd': ['sum', 'mean'],
    'Till_Date_SEW_Output_Total': ['sum', 'mean'],
    'Till_Date_Wash_Output_Total': ['sum', 'mean'],
    'Till_Date_Pack_Output_Total': ['sum', 'mean']
}).round(2)

customer_performance.columns = [
    'Total_POs', 'Total_Cutting', 'Avg_Cutting', 'Total_SEW', 'Avg_SEW',
    'Total_Wash', 'Avg_Wash', 'Total_Pack', 'Avg_Pack'
]

customer_perf_filename = path("Customer_Performance_Summary.csv")
customer_performance.to_csv(customer_perf_filename)
print(f"✅ Customer Performance: {customer_perf_filename}")

print(f"\n📊 Dataset contains {len(df_processed)} records")
print(f"📈 Data completeness:")
print(f" - Cutting Output: {df_processed['Till_Date_Cutting_Recvd'].count()}/{len(df_processed)} records")
print(f" - SEW Output: {df_processed['Till_Date_SEW_Output_Total'].count()}/{len(df_processed)} records")
print(f" - Wash Output: {df_processed['Till_Date_Wash_Output_Total'].count()}/{len(df_processed)} records")
print(f" - Pack Output: {df_processed['Till_Date_Pack_Output_Total'].count()}/{len(df_processed)} records")

print("\n" + "="*60)
print("FILES CREATED IN: " + output_dir)
print("="*60)
print("📄 Cut_to_Pack_Output_Summary.csv - Main dataset")
print("📊 Cut_to_Pack_Analysis_Report.xlsx - Excel with 4 sheets:")
print("   • Raw_Data - Complete processed dataset")
print("   • Customer_Summary - Aggregated data by customer")
print("   • Top_Performers - Highest SEW output records")
print("   • Low_Efficiency_Records - Production bottleneck analysis")
print("🔗 Cut_to_Pack_Data.json - JSON format for web apps")
print("📈 Summary_Statistics.csv - Statistical summary")
print("🎯 Customer_Performance_Summary.csv - Customer performance metrics")

print("\n" + "="*60)
print("FINAL DATASET PREVIEW")
print("="*60)
print(df_processed.head(10).to_string(index=False))

print("\n" + "="*60)
print("CUSTOMER PERFORMANCE SUMMARY")
print("="*60)
print(customer_performance.head(10).to_string())