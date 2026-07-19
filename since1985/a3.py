######################
# 功能: 读取 Excel 文件，解析班级名称和联络员信息，写入 A3 单元格
# 
# 处理逻辑:
# 1. 读取 Excel 文件，解析班级名称和联络员信息
# 2. 获取目录下的所有待处理班级文件
# 3. 对每个班级文件进行解析：
#   - 合并 A+B 列补全年份信息
#   - 提取并清理联络员信息
#   - 格式化 A3 内容并写入 Excel 文件
# 4. 处理完全不匹配的文件
# 
######################
import pandas as pd
import os
import re
import shutil
from openpyxl import load_workbook
from openpyxl.styles import Alignment

def process_liaison_writing_and_sorting():
    SOURCE_FILE = 'temp.xlsx'
    UNMATCHED_DIR = 'Liaison_Unmatched'
    
    if not os.path.exists(SOURCE_FILE):
        print(f"错误：找不到源文件 {SOURCE_FILE}")
        return

    # 创建隔离文件夹
    if not os.path.exists(UNMATCHED_DIR):
        os.makedirs(UNMATCHED_DIR)

    # 1. 读取数据 (A=年份, B=班级名称, C=L1名, D=L1电, E=L2名, F=L2电)
    try:
        df = pd.read_excel(SOURCE_FILE)
    except Exception as e:
        print(f"读取 Excel 出错: {e}")
        return

    # 2. 获取目录下的所有待处理班级文件
    all_files = [f for f in os.listdir('.') if f.endswith('.xlsx') and f != SOURCE_FILE and not f.startswith('~$')]

    def parse_elements(text):
        """解析函数：提取年份、核心词、类型、班号"""
        if pd.isna(text): return "", "", "", ""
        s = str(text).strip()
        yr_m = re.search(r'20\d{2}', s)
        year = yr_m.group() if yr_m else ""
        type_m = re.search(r'[\(\（](.*?)[\)\）]', s)
        spec_type = type_m.group(1) if type_m else ""
        num_m = re.search(r'(\d+)班', s)
        if not num_m:
            num_m = re.search(r'(\d+)$', s)
        class_num = num_m.group(1) if num_m else ""
        
        core = s
        if year: core = core.split(year)[-1]
        noise = r'级|专业|班|' + class_num + r'|[\(\（].*?[\)\）]|学院|系|技术|与应用'
        core = re.sub(noise, '', core)
        core = re.sub(r'[^\u4e00-\u9fa5]', '', core)
        return year, core, spec_type, class_num

    print(f"\n{'='*130}")
    print(f"{'处理文件名':<40} | {'解析结果':<30} | {'执行状态'}")
    print(f"{'-'*130}")

    success_count = 0
    fuzzy_count = 0
    unmatched_files = set(all_files) # 初始化为全部，匹配成功的从中移除

    for idx, row in df.iterrows():
        # 合并 A+B 列补全年份信息
        combined_name = str(row.iloc[0]) + str(row.iloc[1])
        ex_yr, ex_core, ex_ty, ex_num = parse_elements(combined_name)
        
        exact_match = None
        fuzzy_candidates = []

        for fname in all_files:
            f_yr, f_core, f_ty, f_num = parse_elements(fname)
            
            num_match = (ex_num == f_num) or (ex_num in ["", "1"] and f_num in ["", "1"])
            
            if ex_yr == f_yr and ex_ty == f_ty and num_match:
                if ex_core and (ex_core in f_core or f_core in ex_core):
                    exact_match = fname
                    break
                score = sum(1 for char in ex_core if char in f_core)
                if score >= 1:
                    fuzzy_candidates.append((score, fname))

        # --- 执行逻辑 ---
        keyword_log = f"[{ex_yr}][{ex_ty or '普'}][{ex_core}][{ex_num or '单'}班]"
        
        if exact_match:
            try:
                # 提取并清理联络员信息
                l1_n = str(row.iloc[2]).strip().replace('nan', '')
                l1_p = str(row.iloc[3]).strip().replace('nan', '').replace('.0', '')
                l2_n = str(row.iloc[4]).strip().replace('nan', '')
                l2_p = str(row.iloc[5]).strip().replace('nan', '').replace('.0', '')

                wb = load_workbook(exact_match)
                ws = wb.active
                # 格式化 A3 内容
                info_str = f"联络员1：{l1_n}  电话：{l1_p}      联络员2：{l2_n}  电话：{l2_p}"
                ws['A3'] = info_str
                ws['A3'].alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                wb.save(exact_match)
                
                if exact_match in unmatched_files:
                    unmatched_files.remove(exact_match)
                success_count += 1
                print(f"{exact_match[:38]:<40} | {keyword_log:<30} | ✅ 精确匹配成功")
            except Exception as e:
                print(f"{exact_match[:38]:<40} | {keyword_log:<30} | ⚠️ 写入失败: {e}")

        elif fuzzy_candidates:
            fuzzy_candidates.sort(key=lambda x: x[0], reverse=True)
            top_3 = [c[1] for c in fuzzy_candidates[:3]]
            fuzzy_count += 1
            print(f"{'---':<40} | {keyword_log:<30} | ❓ 模糊建议: {' | '.join(top_3)}")

    # --- 处理完全不匹配的文件 ---
    move_count = 0
    for f_left in unmatched_files:
        try:
            shutil.move(f_left, os.path.join(UNMATCHED_DIR, f_left))
            move_count += 1
        except:
            pass

    print(f"\n{'='*130}")
    print(f"任务汇总：")
    print(f"1. 成功写入 A3 单元格: {success_count} 个文件")
    print(f"2. 存在模糊争议需核对: {fuzzy_count} 条记录")
    print(f"3. 无法匹配并已移至 {UNMATCHED_DIR}: {move_count} 个文件")
    print(f"{'='*130}\n")

if __name__ == "__main__":
    process_liaison_writing_and_sorting()