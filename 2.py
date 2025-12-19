import pandas as pd
import matplotlib.pyplot as plt
import matplotlib.dates as mdates
from matplotlib.widgets import CheckButtons, Button
import seaborn as sns
import numpy as np
import os

FILE_PATH = r"C:\Users\shlok\Downloads\Summary_2025-12-05 (1).csv"

COL_DATE = 'Date'
COL_TJO = 'TotalJobOrder'
COL_BU = 'Role Segment'
COL_EMP_TYPE = 'EmploymentType'

FILTER_BUSINESS_UNIT = 'All'
FILTER_EMP_TYPE = 'All'

sns.set_theme(style="whitegrid")

def process_job_orders(file_path):
    if not os.path.exists(file_path):
        print(f"Error: File not found at {file_path}")
        return

    print(f"Loading: {file_path}")

    try:
        if file_path.lower().endswith('.csv'):
            df = pd.read_csv(file_path, sep=None, engine='python')
        else:
            df = pd.read_excel(file_path)
    except Exception as e:
        print(f"Data Load Error: {e}")
        return

    df.columns = [str(c).strip() for c in df.columns]

    if 'Year' in df.columns and 'Month' in df.columns:
        try:
            df[COL_DATE] = pd.to_datetime({'year': df['Year'], 'month': df['Month'], 'day': 1})
        except:
            pass

    print("\n--- DEBUG: FILE STRUCTURE ---")
    print(f"Columns: {list(df.columns)}")
    print("-----------------------------\n")

    required_cols = [COL_DATE, COL_TJO, COL_BU, COL_EMP_TYPE]
    missing = [c for c in required_cols if c not in df.columns]

    if missing:
        print(f"CRITICAL ERROR: Still missing columns: {missing}")
        print("Please check the 'Column Mapping' section at the top of the script.")
        return

    if COL_DATE in df.columns:
        try:
            df[COL_DATE] = pd.to_datetime(df[COL_DATE], errors='coerce')
            df.dropna(subset=[COL_DATE], inplace=True)
            df.sort_values(COL_DATE, inplace=True)
        except Exception as e:
            print(f"Error parsing dates: {e}")
            return

    print("\n--- Available Data Categories ---")
    print(f"Business Units ({COL_BU}): {df[COL_BU].unique() if COL_BU in df.columns else 'N/A'}")
    print(f"Employee Types ({COL_EMP_TYPE}): {df[COL_EMP_TYPE].unique() if COL_EMP_TYPE in df.columns else 'N/A'}")

    filtered_df = df.copy()

    if FILTER_BUSINESS_UNIT != 'All' and COL_BU in df.columns:
        filtered_df = filtered_df[filtered_df[COL_BU] == FILTER_BUSINESS_UNIT]
        print(f"-> Filter Applied: Business Unit = {FILTER_BUSINESS_UNIT}")

    if FILTER_EMP_TYPE != 'All' and COL_EMP_TYPE in df.columns:
        filtered_df = filtered_df[filtered_df[COL_EMP_TYPE] == FILTER_EMP_TYPE]
        print(f"-> Filter Applied: Employee Type = {FILTER_EMP_TYPE}")

    if filtered_df.empty:
        print("\nWarning: Filters resulted in no data. Check spelling of filter variables.")
        return

    monthly_trend = filtered_df.set_index(COL_DATE).resample('M')[COL_TJO].sum()
    
    yearly_total = filtered_df.set_index(COL_DATE).resample('Y')[COL_TJO].sum()
    yearly_total.index = yearly_total.index.year

    bu_summary = filtered_df.groupby(COL_BU)[COL_TJO].sum().sort_values(ascending=True)
    emp_summary = filtered_df.groupby(COL_EMP_TYPE)[COL_TJO].sum().sort_values(ascending=False)

    bu_yearly = filtered_df.pivot_table(index=filtered_df[COL_DATE].dt.year,
                                      columns=COL_BU,
                                      values=COL_TJO,
                                      aggfunc='sum',
                                      fill_value=0)

    emp_yearly = filtered_df.pivot_table(index=filtered_df[COL_DATE].dt.year,
                                      columns=COL_EMP_TYPE,
                                      values=COL_TJO,
                                      aggfunc='sum',
                                      fill_value=0)

    bu_monthly = filtered_df.pivot_table(index=pd.Grouper(key=COL_DATE, freq='M'),
                                      columns=COL_BU,
                                      values=COL_TJO,
                                      aggfunc='sum',
                                      fill_value=0)
    
    emp_monthly = filtered_df.pivot_table(index=pd.Grouper(key=COL_DATE, freq='M'),
                                      columns=COL_EMP_TYPE,
                                      values=COL_TJO,
                                      aggfunc='sum',
                                      fill_value=0)

    # --- ADVANCED STATISTICAL MAPPING FOR EXCEL ---
    print("Calculating Detailed Mapping Statistics...")
    
    stats_rows = []

    def get_stats(series, role_name, emp_name):
        return {
            'Role Segment': role_name,
            'Employment Type': emp_name,
            'Total Job Orders': series.sum(),
            'Monthly Mean': round(series.mean(), 2),
            'Monthly Median': round(series.median(), 2),
            'Monthly Mode': series.mode().iloc[0] if not series.mode().empty else 0,
            'Monthly Std Dev': round(series.std(), 2) if len(series) > 1 else 0.0,
            'Months Active': (series > 0).sum()
        }

    # 1. Intersection: Each Role vs Each Emp Type
    # First, get monthly data for every intersection
    interaction_monthly = filtered_df.groupby([COL_BU, COL_EMP_TYPE, pd.Grouper(key=COL_DATE, freq='M')])[COL_TJO].sum()
    
    # Get list of all unique Roles and Emp Types found
    unique_roles = filtered_df[COL_BU].unique()
    unique_emps = filtered_df[COL_EMP_TYPE].unique()

    for r in unique_roles:
        for e in unique_emps:
            try:
                # Extract time series for this specific combo
                series = interaction_monthly.xs((r, e), level=[0, 1])
                # We reindex to ensure we account for months with 0 orders if needed, 
                # but stats on active months usually implies existing data points.
                if not series.empty:
                    stats_rows.append(get_stats(series, r, e))
            except KeyError:
                # No data for this combination
                continue

    # 2. Aggregates: Role Segment (All Emp Types)
    for r in unique_roles:
        series = bu_monthly[r]
        stats_rows.append(get_stats(series, r, "ALL TYPES"))

    # 3. Aggregates: Emp Type (All Roles)
    for e in unique_emps:
        series = emp_monthly[e]
        stats_rows.append(get_stats(series, "ALL ROLES", e))

    # 4. Grand Total
    stats_rows.append(get_stats(monthly_trend, "GRAND TOTAL", "GRAND TOTAL"))

    # Create DataFrame
    stats_df = pd.DataFrame(stats_rows)
    # Sort for better readability: Role, then Emp
    stats_df = stats_df.sort_values(by=['Role Segment', 'Employment Type'])

    # --- EXCEL EXPORT ---
    output_excel_path = os.path.join(os.path.dirname(file_path), "Job_Order_Stats_Report.xlsx")
    print(f"\nGenerating Excel Report: {output_excel_path} ...")
    
    try:
        with pd.ExcelWriter(output_excel_path, engine='openpyxl') as writer:
            # Main Requested Sheet: Detailed Mapping
            stats_df.to_excel(writer, sheet_name='Detailed_Mapping_Stats', index=False)
            
            # Helper Sheets (Optional, but kept for reference)
            filtered_df.to_excel(writer, sheet_name='Raw_Data_Enriched', index=False)
            
        print("Excel Report saved successfully!")
    except Exception as e:
        print(f"Error saving Excel file: {e}")

    # --- PRINT STATS TO CONSOLE ---
    print("\n" + "="*40)
    print("STATISTICAL REPORT (Overall Monthly Data)")
    print("="*40)
    print(f"Mean (Average/Month):  {monthly_trend.mean():.2f}")
    print(f"Median (Typical Month): {monthly_trend.median():.2f}")
    print(f"Standard Deviation:     {monthly_trend.std():.2f}")
    print("="*40 + "\n")

    plt.figure(figsize=(12, 6))
    plt.plot(monthly_trend.index, monthly_trend.values, marker='o', linewidth=2.5, color='#2c3e50')
    plt.title(f"Total Job Orders (Monthly Trend)", fontsize=14, pad=15)
    plt.ylabel("Job Orders")
    plt.gca().xaxis.set_major_formatter(mdates.DateFormatter('%b-%Y'))
    plt.grid(True, linestyle='--', alpha=0.7)
    plt.tight_layout()

    plt.figure(figsize=(10, 6))
    plt.bar(yearly_total.index, yearly_total.values, color='#3498db', width=0.5)
    plt.title("Total Job Orders (Year-wise)", fontsize=12)
    plt.tight_layout()

    plt.figure(figsize=(10, 6))
    plt.bar(emp_summary.index, emp_summary.values, color='#27ae60', width=0.5)
    plt.title(f"Total by {COL_EMP_TYPE}", fontsize=12)
    plt.tight_layout()

    plt.figure(figsize=(12, 8))
    plt.barh(bu_summary.index, bu_summary.values, color='#e67e22')
    plt.title(f"Total by {COL_BU} (Overall)", fontsize=12)
    plt.tight_layout()

    fig5, ax5 = plt.subplots(figsize=(12, 8))
    bu_yearly.plot(kind='bar', stacked=True, ax=ax5, colormap='tab20')
    ax5.set_title(f"{COL_BU} Year-wise Breakdown", fontsize=12)
    plt.tight_layout()

    fig6, ax6 = plt.subplots(figsize=(12, 8))
    emp_yearly.plot(kind='bar', stacked=True, ax=ax6, colormap='viridis')
    ax6.set_title(f"{COL_EMP_TYPE} Year-wise Breakdown", fontsize=12)
    plt.tight_layout()

    # --- PLOT 7: AGGREGATED Interactive Graph ---
    fig7, ax7 = plt.subplots(figsize=(14, 8))
    plt.subplots_adjust(left=0.3) 

    # Prepare data dictionary: Label -> Series
    all_series = {}
    
    # 1. Roles
    for col in bu_monthly.columns:
        all_series[f"Role: {col}"] = bu_monthly[col]

    # 2. Emp Types
    for col in emp_monthly.columns:
        all_series[f"Emp: {col}"] = emp_monthly[col]

    labels = list(all_series.keys())
    # Start with all unchecked
    visibility = [False] * len(labels)

    def update_graph(event=None):
        ax7.clear()
        
        # 1. Identify Checked Boxes
        active_indices = [i for i, x in enumerate(check.get_status()) if x]
        selected_labels = [labels[i] for i in active_indices]
        
        # 2. Sum the series
        if not selected_labels:
            ax7.text(0.5, 0.5, "Select categories on the left\nto see the Summed Trend", 
                     ha='center', va='center', transform=ax7.transAxes, color='gray')
            ax7.set_title("Aggregated Trend Analysis")
            plt.draw()
            return

        # Initialize Sum with 0s matching the index
        total_series = pd.Series(0, index=monthly_trend.index)
        
        for lbl in selected_labels:
            total_series = total_series.add(all_series[lbl], fill_value=0)
            
        # 3. Calculate Stats for the Summed Line
        mean_val = total_series.mean()
        median_val = total_series.median()
        std_val = total_series.std()
        
        # Mode (take first mode if multiple)
        modes = total_series.mode()
        mode_val = modes.iloc[0] if not modes.empty else 0
        
        # 4. Plot The Main Trend Line
        ax7.plot(total_series.index, total_series.values, marker='o', linewidth=3, color='#2c3e50', label='Sum of Selected')
        
        # 5. Plot The Mean Line
        ax7.axhline(mean_val, color='#e74c3c', linestyle='--', linewidth=2, label=f'Mean ({int(mean_val)})')
        
        # 6. Plot The Median Line
        ax7.axhline(median_val, color='#27ae60', linestyle='-.', linewidth=2, label=f'Median ({int(median_val)})')
        
        # 7. Plot The Mode Line
        ax7.axhline(mode_val, color='#8e44ad', linestyle=':', linewidth=2, label=f'Mode ({int(mode_val)})')
        
        # 8. Plot The Standard Deviation Region (Shaded Area)
        ax7.fill_between(total_series.index, 
                         mean_val - std_val, 
                         mean_val + std_val, 
                         color='#e74c3c', alpha=0.15, label=f'SD Range (+/- {int(std_val)})')
        # Styling
        ax7.set_title("Aggregated Trend with Stats (Mean/Median/Mode/SD)", fontsize=14)
        ax7.set_ylabel("Total Job Orders")
        ax7.xaxis.set_major_formatter(mdates.DateFormatter('%b-%Y'))
        ax7.grid(True, linestyle='--', alpha=0.7)
        ax7.legend(loc='upper right')
        plt.draw()

    # Create Checkbuttons
    rax = plt.axes([0.02, 0.25, 0.22, 0.65], facecolor='#f0f0f0')
    check = CheckButtons(rax, labels, visibility)
    check.on_clicked(update_graph)

    # Helper Buttons
    def select_all(event):
        status = check.get_status()
        for i, is_checked in enumerate(status):
            if not is_checked:
                check.set_active(i)
        update_graph()

    def clear_all(event):
        status = check.get_status()
        for i, is_checked in enumerate(status):
            if is_checked:
                check.set_active(i)
        update_graph()

    ax_all = plt.axes([0.02, 0.15, 0.1, 0.05])
    btn_all = Button(ax_all, 'Select All')
    btn_all.on_clicked(select_all)

    ax_clear = plt.axes([0.14, 0.15, 0.1, 0.05])
    btn_clear = Button(ax_clear, 'Clear All')
    btn_clear.on_clicked(clear_all)

    # Initial Draw
    update_graph()

    print("\n--- Year-wise Summary ---")
    print(yearly_total.to_frame(name="Total"))

    print(f"\n--- {COL_EMP_TYPE} Summary ---")
    print(emp_summary.to_frame(name="Total").sort_values("Total", ascending=False))

    print(f"\n--- {COL_BU} Year-wise Matrix ---")
    print(bu_yearly)

    print(f"\n--- {COL_EMP_TYPE} Year-wise Matrix ---")
    print(emp_yearly)

    print(f"\n--- {COL_BU} Monthly Matrix ---")
    print(bu_monthly.set_index(bu_monthly.index.strftime('%Y-%m')))

    print(f"\n--- {COL_EMP_TYPE} Monthly Matrix ---")
    print(emp_monthly.set_index(emp_monthly.index.strftime('%Y-%m')))

    plt.show()

if __name__ == "__main__":
    process_job_orders(FILE_PATH)