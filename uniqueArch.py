import os
import pandas as pd
from pathlib import Path
import warnings
warnings.filterwarnings('ignore')

def find_col(df):
    target = ["Processor Family", "Processor Technology"]
    
    for col in target:
        if col in df.columns:
            return col
    
    for i in range(3):
        try:
            new_head = df.iloc[i]
            temp_df = df.iloc[i+1:]
            temp_df.columns = new_head
            
            for col in target:
                if col in temp_df.columns:
                    return col
        except:
            continue
    
    return None

def process_folder(folder_path):
    folder = Path(folder_path)
    
    files_found = []
    for ext in ['.xlsx', '.xls']:
        files_found.extend(list(folder.glob(f'*{ext}')))
    
    all_values = set()
    counts = {}
    
    for file in files_found:
        try:
            if file.suffix == '.xls':
                engine = 'xlrd'
            else:
                engine = 'openpyxl'
            
            xls = pd.ExcelFile(file, engine=engine)
            
            for sheet in xls.sheet_names[:2]:
                df = pd.read_excel(xls, sheet_name=sheet, engine=engine)
                
                col_name = find_col(df)
                if col_name and col_name in df.columns:
                    vals = df[col_name].dropna().astype(str).str.strip()
                    
                    for val in vals:
                        if val and val.lower() not in ['nan', 'none']:
                            clean = val.strip()
                            all_values.add(clean)
                            counts[clean] = counts.get(clean, 0) + 1
                    break
                    
        except Exception:
            continue
    
    sorted_vals = sorted(all_values)
    
    intel_vals = []
    amd_vals = []
    other_vals = []
    
    for val in sorted_vals:
        val_low = val.lower()
        if any(x in val_low for x in ['intel', 'xeon', 'core']):
            intel_vals.append(val)
        elif any(x in val_low for x in ['amd', 'ryzen']):
            amd_vals.append(val)
        else:
            other_vals.append(val)
    
    with open("results.txt", "w", encoding="utf-8") as f:
        f.write(f"Всего значений: {len(sorted_vals)}\n")
        f.write("Intel: " + str(len(intel_vals)) + "\n")
        f.write("AMD: " + str(len(amd_vals)) + "\n")
        f.write("Остальные: " + str(len(other_vals)) + "\n\n")
        
        f.write("Список:\n")
        for val in sorted_vals:
            f.write(val + "\n")
    
    df_res = pd.DataFrame({
        'Значение': sorted_vals,
        'Частота': [counts.get(v, 0) for v in sorted_vals]
    })
    df_res.to_csv("results.csv", index=False, encoding='utf-8-sig')
    
    return {
        'values': sorted_vals,
        'intel': intel_vals,
        'amd': amd_vals,
        'other': other_vals
    }

if __name__ == "__main__":
    path = r"C:\Users\vodop\OneDrive\Магистратура\Программно-аппаратные средства интеллектуальных систем\Датасеты"
    
    try:
        res = process_folder(path)
        
        print("Готово")
        print(f"Найдено: {len(res['values'])}")
        
    except Exception as e:
        print("Ошибка")