######################
# 功能: 读取 xlsx 文件并处理班级信息
# 
# 处理逻辑:
# 1. 获取文件中记录的班级人数并提取班级名称
# 2. 将处理结果保存到一个新的 xlsx 文件中
# 3. 使用 openpyxl 库对处理后的文件进行样式处理，将异常单元格涂黄
# 
######################
import pandas as pd
import os
from openpyxl import load_workbook
from openpyxl.styles import PatternFill

def process_excel_with_styles():
    target_file = 'sheet1.xlsx'
    results = []
    
    # 填充颜色定义 (黄色)
    yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
    
    # 1. 获取当前目录下所有的 xlsx 文件
    all_files = [f for f in os.listdir('.') if f.endswith('.xlsx') and f != target_file]
    all_files.sort()

    print(f"开始处理 {len(all_files)} 个文件...")

    for index, filename in enumerate(all_files):
        pure_name = os.path.splitext(filename)[0]
        class_name = ""
        class_size = 0
        
        try:
            df = pd.read_excel(filename, header=None)
            
            # --- 步骤 2: 提取班级人数 ---
            if len(df) > 3 and str(df.iat[3, 0]).strip() == "序号":
                student_column = pd.to_numeric(df.iloc[4:, 0], errors='coerce')
                class_size = student_column.max()
                if pd.isna(class_size): # 防止全是空值的情况
                    class_size = 0
            
            # --- 步骤 3: 提取班级名称 ---
            cell_a1 = str(df.iat[0, 0]).strip()
            if cell_a1 == pure_name:
                class_name = cell_a1
            else:
                class_name = "" # 不匹配则留空，后续触发涂黄逻辑

            results.append({
                "文件序号": index + 1,
                "文件名": pure_name,
                "班级名": class_name,
                "班级人数": class_size
            })

        except Exception as e:
            print(f"读取 {filename} 失败: {e}")
            results.append({"文件序号": index + 1, "文件名": pure_name, "班级名": "", "班级人数": 0})

    # --- 写入数据 ---
    final_df = pd.DataFrame(results)
    final_df.to_excel(target_file, index=False)

    # --- 核心变化：设置单元格颜色 ---
    print("正在检查异常并设置底色...")
    wb = load_workbook(target_file)
    ws = wb.active

    # 从第二行开始遍历（第一行是表头）
    # openpyxl 的行和列索引从 1 开始
    for row in range(2, ws.max_row + 1):
        # 班级名在 C 列（第 3 列）
        class_name_cell = ws.cell(row=row, column=3)
        if not class_name_cell.value: # 如果是空字符串或 None
            class_name_cell.fill = yellow_fill
            
        # 班级人数在 D 列（第 4 列）
        class_size_cell = ws.cell(row=row, column=4)
        # 如果人数为 0 或者读取失败
        if class_size_cell.value == 0 or class_size_cell.value is None:
            class_size_cell.fill = yellow_fill

    wb.save(target_file)
    print(f"处理完成！异常单元格已涂黄，结果保存在 {target_file}")

if __name__ == "__main__":
    process_excel_with_styles()