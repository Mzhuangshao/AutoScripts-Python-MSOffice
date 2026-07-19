######################
# 功能: 合并两个 Excel 文件，解决合并单元格导致的 nan 问题，并将 Sheet1 的数据同步到 Sheet2 的相应位置。
# 
# 处理逻辑:
# 1. 读取 Sheet1，构建查找字典，键为 (年级, 学院, 专业 + 备注)，值为班级人数。
# 2. 读取 Sheet2，解决合并单元格导致的 nan 问题，使用 openpyxl 回填数据。
# 3. 使用 openpyxl 回填数据，将 Sheet1 的数据同步到 Sheet2 的相应位置。
# 4. 将 Sheet1 的数据同步到 Sheet2 的相应位置。
# 
######################
import pandas as pd
from openpyxl import load_workbook
import re

def sync_data_with_merged_cells():
    s1_path = 'sheet1.xlsx'
    s2_path = 'sheet2.xlsx'
    
    # 1. 处理 Sheet1：构建查找字典
    df1 = pd.read_excel(s1_path)
    lookup = {}
    
    # 清洗函数：只保留汉字和数字
    def clean(s):
        return re.sub(r'[^\u4e00-\u9fa5a-zA-Z0-9]', '', str(s)) if pd.notna(s) else ""

    for _, row in df1.iterrows():
        y = "".join(re.findall(r'\d{4}', str(row['年级'])))
        c = clean(row['学院'])
        # 核心：将 专业 + 备注 组合在一起，并去掉所有符号和“班”字
        m = clean(row['专业']) + clean(row['备注'])
        m = m.replace("班", "")
        
        key = (y, c, m)
        lookup[key] = row['班级人数']

    # 2. 读取 Sheet2 并解决合并单元格导致的 nan 问题
    # skiprows=2 跳过表头，手动指定列名方便处理
    df2_raw = pd.read_excel(s2_path, skiprows=2, header=None)
    
    # 假设：0:序号, 1:年份, 2:学院, 4:班级名
    # 对年份和学院进行向下填充，修复合并单元格的空值
    df2_raw[1] = df2_raw[1].ffill()
    df2_raw[2] = df2_raw[2].ffill()

    # 3. 使用 openpyxl 回填数据
    wb = load_workbook(s2_path)
    ws = wb.active
    count = 0

    print("正在修复合并单元格逻辑并匹配...")
    
    # 注意：openpyxl 的 row 从 1 开始，且我们跳过了 2 行表头
    # 对应的 df2_raw 索引 0 其实是 Excel 的第 3 行
    for idx, row_data in df2_raw.iterrows():
        excel_row = idx + 3
        
        year = "".join(re.findall(r'\d{4}', str(row_data[1])))
        college = clean(row_data[2])
        class_name = clean(row_data[4]).replace("班", "")
        # 去掉开头的 "20级" 等字样
        class_name = re.sub(r'^\d+级', '', class_name)

        s2_key = (year, college, class_name)

        if s2_key in lookup:
            ws.cell(row=excel_row, column=7).value = lookup[s2_key]
            count += 1
        else:
            # 尝试二次模糊匹配：如果键里包含 lookup 里的键（处理“会计1”和“会计”的问题）
            for s1_key, val in lookup.items():
                if s1_key[0] == year and s1_key[1] == college:
                    # 如果 Sheet2 的名字包含 Sheet1 的名字，或者反之
                    if s1_key[2] in class_name or class_name in s1_key[2]:
                        ws.cell(row=excel_row, column=7).value = val
                        count += 1
                        break

    wb.save(s2_path)
    print(f"--- 处理完成！成功填入 {count} 个班级的人数 ---")

if __name__ == "__main__":
    sync_data_with_merged_cells()