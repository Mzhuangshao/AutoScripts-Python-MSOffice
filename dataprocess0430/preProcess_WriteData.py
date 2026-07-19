######################
# 功能: 处理 Excel 文件中的数据，提取关键词并进行精确写入或模糊匹配建议
# 
# 处理逻辑:
# 1. 根据给定关键字词【年份】、【类型】、【专业核心词】、【班号】进行精确匹配或模糊匹配
# 2. 如果精确匹配成功，将数据写入 Excel 文件的指定单元格
# 3. 如果精确匹配失败，将数据移动到隔离文件夹中
# 4. 如果模糊匹配成功，输出模糊匹配建议
# 5. 将数据所有匹配失败结果移动到隔离文件夹中
# 
######################
import pandas as pd
import os
import re
import shutil
from openpyxl import load_workbook
from openpyxl.styles import Alignment

def definitive_processing_task():
    SOURCE_FILE = 'messagetemp.xlsx'
    UNMATCHED_DIR = 'Unmatched_Files'
    
    if not os.path.exists(SOURCE_FILE):
        print(f"错误：找不到 {SOURCE_FILE}")
        return

    # 创建隔离文件夹
    if not os.path.exists(UNMATCHED_DIR):
        os.makedirs(UNMATCHED_DIR)

    # 1. 加载源数据并填充合并单元格
    df_src = pd.read_excel(SOURCE_FILE)
    df_src.iloc[:, [1, 2]] = df_src.iloc[:, [1, 2]].ffill()

    # 2. 获取当前目录下所有待处理文件
    all_files = [f for f in os.listdir('.') if f.endswith('.xlsx') and f != SOURCE_FILE and f != '~$'+SOURCE_FILE]

    def parse_elements(fname):
        """解析文件名要素"""
        name_clean = os.path.splitext(fname)[0]
        year_match = re.search(r'20\d{2}', name_clean)
        year = year_match.group() if year_match else ""
        
        # 提取特殊类型 (括号内容)
        tail = name_clean[-12:]
        type_match = re.search(r'[\(\（](.*?)[\)\）]', tail)
        special_type = type_match.group(1) if type_match else ""
        
        # 提取班号
        num_match = re.search(r'(\d+)班', name_clean)
        if not num_match:
            num_match = re.search(r'(\d+)$', name_clean)
        class_num = num_match.group(1) if num_match else ""
        
        # 提取专业核心词
        core = name_clean
        if year: core = core.split(year)[-1]
        noise = r'级|专业|班|' + class_num + r'|[\(\（].*?[\)\）]|学院|系'
        core = re.sub(noise, '', core)
        core = re.sub(r'[^\u4e00-\u9fa5]', '', core)
        return year, core, special_type, class_num

    print(f"\n{'='*130}")
    print(f"{'待处理文件名':<40} | {'提取关键词':<25} | {'处理状态及建议'}")
    print(f"{'-'*130}")

    success_count = 0
    fuzzy_count = 0
    unmatched_count = 0

    for fname in all_files:
        f_yr, f_core, f_ty, f_num = parse_elements(fname)
        keyword_str = f"[{f_yr}][{f_ty or '普'}][{f_core}][{f_num or '单'}班]"
        
        exact_row_data = None
        fuzzy_candidates = []

        # 遍历 Excel 查找匹配
        for idx, row in df_src.iterrows():
            ex_yr_raw = str(row.iloc[1])
            ex_class_full = str(row.iloc[3])
            
            ex_yr_match = re.search(r'20\d{2}', ex_yr_raw)
            ex_yr = ex_yr_match.group() if ex_yr_match else ""
            
            # 基础过滤：年份和类型必须大致对应
            type_check = (not f_ty) or (f_ty in ex_class_full)
            if ex_yr != f_yr or not type_check:
                continue
                
            # 班号比对
            ex_num_match = re.search(r'(\d+)', ex_class_full)
            ex_num = ex_num_match.group(1) if ex_num_match else ""
            num_match = (f_num == ex_num) or (f_num in ["", "1"] and ex_num in ["", "1"])
            
            if num_match:
                # 1. 精确匹配条件：核心专业词完全在 Excel 行中
                if f_core in ex_class_full:
                    exact_row_data = row
                    break
                # 2. 模糊匹配条件：记录得分
                score = sum(1 for char in f_core if char in ex_class_full)
                if score >= 2:
                    fuzzy_candidates.append((score, ex_class_full))

        # --- 结果处理逻辑 ---
        if exact_row_data is not None:
            # 执行精确写入
            try:
                c_name = str(exact_row_data.iloc[4]).strip().replace('nan', '')
                c_phone = str(exact_row_data.iloc[5]).strip().replace('nan', '').replace('.0', '')
                t_name = str(exact_row_data.iloc[6]).strip().replace('nan', '')
                t_phone = str(exact_row_data.iloc[7]).strip().replace('nan', '').replace('.0', '')
                
                wb = load_workbook(fname)
                ws = wb.active
                content = f"辅导员：{c_name}  电话：{c_phone}      班主任：{t_name}  电话：{t_phone}"
                ws['A2'] = content
                ws['A2'].alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
                wb.save(fname)
                
                success_count += 1
                print(f"{fname[:38]:<40} | {keyword_str:<25} | ✅ 匹配成功并写入")
            except Exception as e:
                print(f"{fname[:38]:<40} | {keyword_str:<25} | ⚠️ 写入失败: {e}")

        elif fuzzy_candidates:
            # 模糊匹配：仅输出不写入
            fuzzy_candidates.sort(key=lambda x: x[0], reverse=True)
            top_3 = [c[1] for c in fuzzy_candidates[:3]]
            fuzzy_count += 1
            print(f"{fname[:38]:<40} | {keyword_str:<25} | ❓ 模糊匹配建议: {' | '.join(top_3)}")

        else:
            # 无匹配：移动文件
            unmatched_count += 1
            try:
                shutil.move(fname, os.path.join(UNMATCHED_DIR, fname))
                print(f"{fname[:38]:<40} | {keyword_str:<25} | ❌ 无匹配结果，已移至隔离区")
            except Exception as e:
                print(f"{fname[:38]:<40} | {keyword_str:<25} | ❌ 移动失败: {e}")

    print(f"\n{'='*130}")
    print(f"处理任务结束汇总：")
    print(f"1. 写入成功: {success_count} 个文件")
    print(f"2. 需人工确认 (模糊): {fuzzy_count} 个文件")
    print(f"3. 已隔离 (完全不匹配): {unmatched_count} 个文件 (目录: {UNMATCHED_DIR})")
    print(f"{'='*130}\n")

if __name__ == "__main__":
    definitive_processing_task()