import pandas as pd
import matplotlib.pyplot as plt
from tkinter import Tk, filedialog, messagebox
from docx import Document
from docx.shared import Inches
import os
from datetime import datetime

# --- Step 1: File Picker ---
root = Tk()
root.withdraw()
file_path = filedialog.askopenfilename(
    title="Select Excel file",
    filetypes=[("Excel files", "*.xlsx *.xls")]
)

if not file_path:
    print("❌ No file selected. Exiting.")
    exit()

# --- Step 2: Load Excel File ---
sheet_name = 'Sheet1'
df = pd.read_excel(file_path, sheet_name=sheet_name)

# --- Step 3: Parse Time Column ---
time_col = 'Time of Monitoring Snapshot'
print("\n🔎 First 10 values from 'Time of Monitoring Snapshot':")
print(df[time_col].head(10))

def parse_time_string(tstr):
    try:
        return datetime.strptime(str(tstr).strip(), '%H:%M:%S').time()
    except Exception as e:
        print(f"❌ Failed to parse '{tstr}': {e}")
        return pd.NaT

df['__time_only'] = df[time_col].apply(parse_time_string)
df = df.dropna(subset=['__time_only']).reset_index(drop=True)
print(f"\n🧪 Rows left after time parsing: {len(df)}")

# --- Step 4: Ask for Word Export ---
save_to_word = messagebox.askyesno("Save to Word", "Do you want to save all graphs into a Word document?")
if save_to_word:
    doc = Document()
    doc.add_heading('Work Process Metrics Report', 0)
    img_dir = os.path.join(os.path.dirname(file_path), "temp_graphs")
    os.makedirs(img_dir, exist_ok=True)

    def generate_recommendations(df):
        lines = []
        if 'User ID' in df.columns and 'Memory Consumption (EM and Heap) in kB' in df.columns:
            user_mem = df.groupby('User ID')['Memory Consumption (EM and Heap) in kB'].sum().sort_values(ascending=False)
            if not user_mem.empty:
                top_user = user_mem.idxmax()
                perc = (user_mem.iloc[0] / user_mem.sum()) * 100
                lines.append(f"• User {top_user} is responsible for {perc:.1f}% of total memory usage.")

        if 'Background Job Name' in df.columns and 'CPU Time' in df.columns:
            df['Hour'] = df['__time_only'].apply(lambda t: t.hour if pd.notnull(t) else None)
            job_cpu_by_hour = df.groupby(['Background Job Name', 'Hour'])['CPU Time'].sum()
            if not job_cpu_by_hour.empty:
                job_cpu_peak = job_cpu_by_hour.idxmax()
                job_name, hour = job_cpu_peak
                from datetime import time
                t12 = time(hour).strftime('%I:%M %p')
                lines.append(f"• Job '{job_name}' has the highest CPU consumption, especially after {t12}.")

        if not lines:
            lines.append("• No dominant users or jobs detected for memory or CPU usage.")

        return lines

    doc.add_heading("Smart Recommendations Summary", level=1)
    start_excel_time = df['__time_only'].min().strftime('%I:%M:%S %p')
    end_excel_time = df['__time_only'].max().strftime('%I:%M:%S %p')
    doc.add_paragraph(f"Analysis Time Frame: {start_excel_time} to {end_excel_time}", style='Intense Quote')
    for rec in generate_recommendations(df):
        doc.add_paragraph(rec, style='List Bullet')

# --- Step 5: Categorical Metrics ---
categorical_metrics = [
    'Entry Point',
    'Background Job Name',
    'Table or Action Info',
    'Executed Program',
    'User ID',
    'Work Process Type'
]
top_n = 10

if save_to_word:
    doc.add_heading("Overall Metrics (All Servers Combined)", level=1)

for cat_metric in categorical_metrics:
    if cat_metric in df.columns:
        counts = df[cat_metric].value_counts().head(top_n)
        if counts.empty:
            continue
        plt.figure(figsize=(10, 5))
        bars = counts.plot(kind='bar', color='steelblue')
        plt.title(f"Top {top_n} {cat_metric} - All Servers")
        plt.xlabel(cat_metric)
        plt.ylabel("Count")
        # plt.xticks(rotation=45)
        plt.xticks(rotation=30, ha='right')
        plt.tight_layout()
        plt.grid(True, axis='y')

        for i, v in enumerate(counts.values):
            plt.text(i, v, str(v), ha='center', va='bottom')

        if save_to_word:
            img_path = os.path.join(img_dir, f"ALL_count_{cat_metric.replace(' ', '_')}.png")
            plt.savefig(img_path)
            plt.close()
            doc.add_heading(f"{cat_metric} - All Servers", level=2)
            doc.add_picture(img_path, width=Inches(6))

            table = doc.add_table(rows=1, cols=2)
            table.style = 'Table Grid'
            hdr_cells = table.rows[0].cells
            hdr_cells[0].text = cat_metric
            hdr_cells[1].text = 'Count'
            for cat, count in counts.items():
                row_cells = table.add_row().cells
                row_cells[0].text = str(cat)
                row_cells[1].text = str(count)
        else:
            plt.show()
            plt.close()

# --- Step 6: Aggregate Metrics ---
agg_metrics = [
    ('Background Job Name', 'CPU Time'),
    ('Background Job Name', 'Memory Consumption (EM and Heap) in kB'),
    ('User ID', 'CPU Time'),
    ('Executed Program', 'CPU Time')
]

for group_col, metric in agg_metrics:
    if group_col in df.columns and metric in df.columns:
        df[metric] = pd.to_numeric(df[metric].astype(str).str.replace(",", ""), errors='coerce')
        agg_data = df.groupby(group_col)[metric].sum().sort_values(ascending=False).head(top_n)

        if agg_data.empty:
            continue

        plt.figure(figsize=(10, 5))
        bars = agg_data.plot(kind='bar', color='orange')
        plt.title(f"{metric} by {group_col} - All Servers")
        plt.xlabel(group_col)
        plt.ylabel(metric)
        plt.xticks(rotation=45)
        plt.tight_layout()
        plt.grid(True, axis='y')

        for i, v in enumerate(agg_data.values):
            plt.text(i, v, f"{v:,.0f}", ha='center', va='bottom')

        if save_to_word:
            img_path = os.path.join(img_dir, f"AGG_ALL_{group_col}_{metric}.png")
            plt.savefig(img_path)
            plt.close()
            doc.add_heading(f"{metric} by {group_col} - All Servers", level=2)
            doc.add_picture(img_path, width=Inches(6))

            table = doc.add_table(rows=1, cols=2)
            table.style = 'Table Grid'
            hdr_cells = table.rows[0].cells
            hdr_cells[0].text = group_col
            hdr_cells[1].text = metric
            for name, val in agg_data.items():
                row_cells = table.add_row().cells
                row_cells[0].text = str(name)
                row_cells[1].text = f"{val:,.2f}"
        else:
            plt.show()
            plt.close()

# --- Step 7: Per Server Analysis ---
if 'Application Server Instance' in df.columns:
    servers = df['Application Server Instance'].dropna().unique()
    for server in servers:
        server_df = df[df['Application Server Instance'] == server].copy()
        if save_to_word:
            doc.add_heading(f"Server: {server}", level=1)

        for cat_metric in categorical_metrics:
            if cat_metric in server_df.columns:
                counts = server_df[cat_metric].value_counts().head(top_n)
                if counts.empty:
                    continue
                plt.figure(figsize=(10, 5))
                bars = counts.plot(kind='bar', color='green')
                plt.title(f"Top {top_n} {cat_metric} - {server}")
                plt.xlabel(cat_metric)
                plt.ylabel("Count")
                plt.xticks(rotation=45)
                plt.tight_layout()
                plt.grid(True, axis='y')

                for i, v in enumerate(counts.values):
                    plt.text(i, v, str(v), ha='center', va='bottom')

                if save_to_word:
                    img_path = os.path.join(img_dir, f"{server}_count_{cat_metric.replace(' ', '_')}.png")
                    plt.savefig(img_path)
                    plt.close()
                    doc.add_heading(f"{cat_metric} - {server}", level=2)
                    doc.add_picture(img_path, width=Inches(6))

                    table = doc.add_table(rows=1, cols=2)
                    table.style = 'Table Grid'
                    hdr_cells = table.rows[0].cells
                    hdr_cells[0].text = cat_metric
                    hdr_cells[1].text = 'Count'
                    for cat, count in counts.items():
                        row_cells = table.add_row().cells
                        row_cells[0].text = str(cat)
                        row_cells[1].text = str(count)
                else:
                    plt.show()
                    plt.close()

        for group_col, metric in agg_metrics:
            if group_col in server_df.columns and metric in server_df.columns:
                server_df[metric] = pd.to_numeric(server_df[metric].astype(str).str.replace(",", ""), errors='coerce')
                agg_data = server_df.groupby(group_col)[metric].sum().sort_values(ascending=False).head(top_n)

                if agg_data.empty:
                    continue

                plt.figure(figsize=(10, 5))
                bars = agg_data.plot(kind='bar', color='purple')
                plt.title(f"{metric} by {group_col} - {server}")
                plt.xlabel(group_col)
                plt.ylabel(metric)
                plt.xticks(rotation=45)
                plt.tight_layout()
                plt.grid(True, axis='y')

                for i, v in enumerate(agg_data.values):
                    plt.text(i, v, f"{v:,.0f}", ha='center', va='bottom')

                if save_to_word:
                    img_path = os.path.join(img_dir, f"AGG_{server}_{group_col}_{metric}.png")
                    plt.savefig(img_path)
                    plt.close()
                    doc.add_heading(f"{metric} by {group_col} - {server}", level=2)
                    doc.add_picture(img_path, width=Inches(6))

                    table = doc.add_table(rows=1, cols=2)
                    table.style = 'Table Grid'
                    hdr_cells = table.rows[0].cells
                    hdr_cells[0].text = group_col
                    hdr_cells[1].text = metric
                    for name, val in agg_data.items():
                        row_cells = table.add_row().cells
                        row_cells[0].text = str(name)
                        row_cells[1].text = f"{val:,.2f}"
                else:
                    plt.show()
                    plt.close()

# --- Step 8: Save Word Report ---
if save_to_word:
    word_path = os.path.join(os.path.dirname(file_path), "Work_Process_Metrics_Report.docx")
    doc.save(word_path)
    print(f"📄 Word report saved: {word_path}")
