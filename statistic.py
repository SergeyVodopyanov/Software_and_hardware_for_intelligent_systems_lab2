import pandas as pd
from pathlib import Path
import warnings
import matplotlib.pyplot as plt
import matplotlib.dates as mdates
from datetime import datetime
import numpy as np

warnings.filterwarnings('ignore')

INTEL_X86_VALUES = [
    "Intel Broadwell", "Intel Cascade lake", "Intel Core", 
    "Intel EM64T", "Intel Emerald Rapids", "Intel Granite Rapids",
    "Intel Haswell", "Intel IA-32", "Intel Ice Lake", 
    "Intel IvyBridge", "Intel Nehalem", "Intel SandyBridge",
    "Intel Sapphire Rapids", "Intel Skylake", "Intel Westmere",
    "Intel Xeon", "Intel Pentium", "Intel Celeron", "Intel Atom",
    "Intel i3", "Intel i5", "Intel i7", "Intel i9",
    "x86", "x86-64", "x86_64", "IA-32",
]

def get_date_from_name(filename):
    try:
        name = Path(filename).stem
        parts = name.split('_')
        
        if len(parts) >= 2:
            date_str = parts[-1]
            if len(date_str) == 6 and date_str.isdigit():
                year = int(date_str[:4])
                month = int(date_str[4:6])
                if 1 <= month <= 12:
                    return datetime(year, month, 1)
    except:
        pass
    
    return None

def save_excel(results_df, folder_path):
    try:
        save_df = results_df[results_df['date'].notna()].copy()
        
        if len(save_df) == 0:
            return None
        
        save_df = save_df.sort_values('date')
        
        final_df = pd.DataFrame({
            'Дата': save_df['date_str'],
            'Количество': save_df['count']
        })
        
        total_files = len(results_df)
        files_with_data = results_df[results_df['has_data']].shape[0]
        files_with_intel = results_df[results_df['count'] > 0].shape[0]
        total_intel = results_df['count'].sum()
        total_rows = results_df['total_rows'].sum()
        
        stats_data = {
            'Показатель': [
                'Всего файлов',
                'Файлов с данными',
                'Файлов с Intel',
                'Всего Intel',
                'Всего записей',
                'Доля Intel (%)'
            ],
            'Значение': [
                total_files,
                files_with_data,
                files_with_intel,
                total_intel,
                total_rows,
                f"{(total_intel/total_rows*100):.1f}" if total_rows > 0 else "0.0"
            ]
        }
        stats_df = pd.DataFrame(stats_data)
        
        excel_path = Path(folder_path) / 'intel_results.xlsx'
        
        with pd.ExcelWriter(excel_path, engine='openpyxl') as writer:
            final_df.to_excel(writer, sheet_name='Результаты', index=False)
            stats_df.to_excel(writer, sheet_name='Статистика', index=False)
            
            workbook = writer.book
            worksheet = writer.sheets['Результаты']
            worksheet_stats = writer.sheets['Статистика']
            
            worksheet.column_dimensions['A'].width = 15
            worksheet.column_dimensions['B'].width = 20
            
            worksheet_stats.column_dimensions['A'].width = 20
            worksheet_stats.column_dimensions['B'].width = 15
        
        return excel_path
        
    except Exception as e:
        return None

def count_intel(folder_path):
    folder = Path(folder_path)
    
    if not folder.exists():
        return
    
    files_list = []
    for ext in ['.xlsx', '.xls', '.xlsm']:
        files_list.extend(list(folder.glob(f'*{ext}')))
    
    if not files_list:
        return
    
    files_list.sort()
    
    results = []
    
    for file_path in files_list:
        try:
            file_date = get_date_from_name(file_path.name)
            date_str = file_date.strftime("%Y-%m") if file_date else ""
            
            if file_path.suffix.lower() == '.xls':
                engine = 'xlrd'
            else:
                engine = 'openpyxl'
            
            with pd.ExcelFile(file_path, engine=engine) as xls:
                file_total = 0
                found_cols = False
                total_rows = 0
                
                for sheet_name in xls.sheet_names[:2]:
                    try:
                        df_raw = pd.read_excel(xls, sheet_name=sheet_name, header=None)
                        
                        if df_raw.empty:
                            continue
                        
                        headers = ["Processor Technology", "Processor Family"]
                        header_rows = []
                        
                        for row_idx in range(min(5, len(df_raw))):
                            for col_idx in range(len(df_raw.columns)):
                                cell_val = df_raw.iat[row_idx, col_idx]
                                if pd.isna(cell_val):
                                    continue
                                
                                cell_str = str(cell_val).strip()
                                for header in headers:
                                    if header.lower() in cell_str.lower():
                                        header_rows.append(row_idx)
                                        break
                        
                        if not header_rows:
                            continue
                        
                        max_row = max(header_rows)
                        df = pd.read_excel(xls, sheet_name=sheet_name, header=max_row)
                        df.columns = [str(col).strip() for col in df.columns]
                        
                        proc_cols = []
                        for header in headers:
                            for col in df.columns:
                                if header.lower() in str(col).lower():
                                    proc_cols.append(col)
                        
                        if not proc_cols:
                            continue
                        
                        found_cols = True
                        total_rows += len(df)
                        
                        intel_mask = pd.Series(False, index=df.index)
                        
                        for col in proc_cols:
                            if col not in df.columns:
                                continue
                            
                            col_data = df[col].dropna().astype(str).str.strip()
                            col_mask = pd.Series(False, index=df.index)
                            
                            for value in INTEL_X86_VALUES:
                                col_mask = col_mask | col_data.str.contains(value, case=False, na=False)
                            
                            intel_mask = intel_mask | col_mask
                        
                        sheet_count = intel_mask.sum()
                        file_total += sheet_count
                    
                    except:
                        continue
                
                results.append({
                    'filename': file_path.name,
                    'date': file_date,
                    'date_str': date_str,
                    'count': file_total,
                    'has_data': found_cols,
                    'total_rows': total_rows
                })
                
        except:
            results.append({
                'filename': file_path.name,
                    'date': None,
                'date_str': "",
                'count': 0,
                'has_data': False,
                'total_rows': 0
            })
            continue
    
    df_results = pd.DataFrame(results)
    
    files_with_data = df_results[df_results['has_data']].shape[0]
    files_with_intel = df_results[df_results['count'] > 0].shape[0]
    total_intel = df_results['count'].sum()
    total_possible = df_results['total_rows'].sum()
    
    excel_file = save_excel(df_results, folder_path)
    
    create_plots(df_results, folder_path)

def create_plots(df_results, folder_path):
    df_plot = df_results[df_results['date'].notna()].copy()
    
    if len(df_plot) == 0:
        return
    
    df_plot = df_plot.sort_values('date')
    
    plt.figure(figsize=(12, 6))
    
    plt.plot(df_plot['date'], df_plot['count'], 
             marker='o', linestyle='-', linewidth=2, markersize=6,
             color='steelblue')
    
    plt.title('Количество суперкомпьютеров с Intel x86')
    plt.xlabel('Дата')
    plt.ylabel('Количество')
    plt.grid(True, alpha=0.3)
    
    plt.gca().xaxis.set_major_formatter(mdates.DateFormatter('%Y-%m'))
    
    if len(df_plot) <= 24:
        plt.gca().xaxis.set_major_locator(mdates.MonthLocator(interval=1))
    else:
        plt.gca().xaxis.set_major_locator(mdates.MonthLocator(interval=3))
    
    plt.gcf().autofmt_xdate(rotation=45)
    
    for date, count in zip(df_plot['date'], df_plot['count']):
        if count > 0:
            plt.text(date, count, str(count), 
                    fontsize=8, ha='center', va='bottom')
    
    plt.tight_layout()
    
    output_path = Path(folder_path) / 'intel_graph.png'
    plt.savefig(output_path, dpi=150)
    plt.show()
    
    plt.figure(figsize=(12, 6))
    
    colors = ['green' if x > 0 else 'red' for x in df_plot['count']]
    plt.bar(df_plot['date_str'], df_plot['count'], color=colors, alpha=0.7)
    
    plt.title('Количество систем с Intel x86 по месяцам')
    plt.xlabel('Месяц')
    plt.ylabel('Количество')
    plt.xticks(rotation=90)
    
    for i, count in enumerate(df_plot['count']):
        if count > 0:
            plt.text(i, count, str(count), 
                    fontsize=8, ha='center', va='bottom')
    
    plt.tight_layout()
    
    output_path2 = Path(folder_path) / 'intel_bars.png'
    plt.savefig(output_path2, dpi=150)
    plt.show()

if __name__ == "__main__":
    folder_path = r"C:\Users\vodop\OneDrive\Магистратура\Программно-аппаратные средства интеллектуальных систем\Датасеты"
    count_intel(folder_path)