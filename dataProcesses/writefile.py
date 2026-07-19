######################
# 功能: 严格匹配年份、班号、专业核心词
# 
# 处理逻辑:
# 1. 严格匹配年份、班号、专业核心词
# 2. 根据关键词对文件名进行指纹与置信度计算
# 3. 若置信度值大于等于3，则视为匹配成功，将文件名写入 Excel 中的 A2 单元格
# 4. 如果没有匹配成功，则跳过该条记录
# 5. 最后输出成功更新的文件数和因无班号跳过的记录数
# 
######################
# import pandas as pd
import os
import re
from openpyxl import load_workbook
from openpyxl.styles import Alignment

def structural_match_with_strict_num():
    SOURCE_FILE = 'messagetemp.xlsx'
    if not os.path.exists(SOURCE_FILE): return

    df = pd.read_excel(SOURCE_FILE)
    # 填充合并单元格
    df.iloc[:, [1, 2]] = df.iloc[:, [1, 2]].ffill()

    all_files = [f for f in os.listdir('.') if f.endswith('.xlsx') and f != SOURCE_FILE]

    def parse_info(name):
        """
        将名称解析为：(年份, 纯专业名, 班号)
        """
        if not name or pd.isna(name): return None, "", ""
        s = str(name).strip()
        
        # 1. 提取年份
        year_match = re.search(r'20\d{2}', s)
        year = year_match.group() if year_match else ""
        
        # 2. 提取班号 (匹配数字+班，或者末尾数字)
        class_num_match = re.search(r'(\d+)班', s)
        if not class_num_match:
            class_num_match = re.search(r'(\d+)$', s)
        class_num = class_num_match.group(1) if class_num_match else ""
        
        # 3. 提取纯专业名核心 (用于最后保底的得分计算)
        core = re.sub(r'学院|系|20\d{2}|级|专业|（.*?）|\(.*?\)|' + class_num + r'班|' + class_num + r'$', '', s)
        core = re.sub(r'[^\u4e00-\u9fa5]', '', core)
        
        return year, core, class_num

    print(f"--- 启动【必须包含班号】的严格匹配 ---")
    success_count = 0
    skip_no_num_count = 0

    for idx, row in df.iterrows():
        # A. 提取 Excel 端指纹
        raw_year_val = str(row.iloc[1])
        raw_class_full = str(row.iloc[3])
        ex_year, ex_core, ex_num = parse_info(raw_year_val + raw_class_full)
        
        # --- 新增逻辑：如果没有提取到数字班号，直接跳过 ---
        if not ex_num:
            skip_no_num_count += 1
            # print(f"跳过(无班号): {raw_class_full}") # 如果需要查看跳过了哪些，可以取消注释
            continue

        # B. 提取人员信息
        c_name = str(row.iloc[4]).strip().replace('nan', '')
        c_phone = str(row.iloc[5]).strip().replace('nan', '').replace('.0', '')
        t_name = str(row.iloc[6]).strip().replace('nan', '')
        t_phone = str(row.iloc[7]).strip().replace('nan', '').replace('.0', '')

        if not c_name and not t_name: continue

        best_match_file = None
        max_core_score = 0

        for fname in all_files:
            # 过滤含括号的特殊班级
            if "(" in fname or ")" in fname: continue
            
            f_year, f_core, f_num = parse_info(fname)
            
            # --- 严格匹配条件 ---
            # 1. 年份必须对上
            if ex_year and f_year and ex_year != f_year:
                continue
            
            # 2. 班号必须绝对相等 (且文件名也必须有班号)
            if ex_num != f_num:
                continue
            
            # 3. 计算专业核心词重合度
            score = sum(1 for char in ex_core if char in f_core)
            if score > max_core_score:
                max_core_score = score
                best_match_file = fname

        # 写入 (年份对齐 + 班号相等 + 专业名得分 >= 3)
        if best_match_file and max_core_score >= 3:
            try:
                wb = load_workbook(best_match_file)
                ws = wb.active
                content = f"辅导员：{c_name}  电话：{c_phone}      班主任：{t_name}  电话：{t_phone}"
                ws['A2'] = content
                ws['A2'].alignment = Alignment(wrap_text=True, vertical='center', horizontal='left')
                wb.save(best_match_file)
                success_count += 1
                print(f"成功: [{ex_year}级-{ex_core}-{ex_num}班] -> {best_match_file}")
            except Exception as e:
                print(f"写入失败 {best_match_file}: {e}")

    print(f"\n--- 处理完成 ---")
    print(f"成功更新: {success_count} 个文件")
    print(f"因无班号跳过: {skip_no_num_count} 条记录")

if __name__ == "__main__":
    structural_match_with_strict_num()