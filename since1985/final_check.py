######################
# 功能: 深度空格筛查
# 
# 处理逻辑:
# 1. 根据正则表达式进行关键字匹配
# 2. 将关键词【辅导员】和【联络员1】进行关键字匹配
# 3. 若冒号后有2个以上空格，视为缺失
# 4. 将缺失的文件移动到相应的文件夹中
# 
######################
import os
import shutil
import re
from openpyxl import load_workbook

def refined_data_audit():
    # 定义目标文件夹
    FOLDER_ALL = 'all_unmatched'
    FOLDER_TEACH = 'teach_unmatched'
    FOLDER_LIAISON = 'liaison_unmatched'
    
    for folder in [FOLDER_ALL, FOLDER_TEACH, FOLDER_LIAISON]:
        if not os.path.exists(folder):
            os.makedirs(folder)

    # 排除脚本依赖的源文件
    exclude_files = ['temp.xlsx', 'messagetemp.xlsx', 'temp_processed.xlsx','temp_ct.xlsx']
    all_files = [f for f in os.listdir('.') if f.endswith('.xlsx') 
                 and not f.startswith('~$') and f not in exclude_files]

    print(f"开始执行【深度空格筛查】，目标文件数: {len(all_files)}\n")

    # 定义正则模式：匹配冒号后接至少2个空格
    # \s 代表空格，{2,} 代表 2 个或更多
    pattern_teach = r"辅导员：\s{2,}"
    pattern_liaison = r"联络员1：\s{2,}"

    counts = {FOLDER_ALL: 0, FOLDER_TEACH: 0, FOLDER_LIAISON: 0}

    for fname in all_files:
        try:
            wb = load_workbook(fname, data_only=True, read_only=True)
            ws = wb.active
            
            a2_val = str(ws['A2'].value) if ws['A2'].value else ""
            a3_val = str(ws['A3'].value) if ws['A3'].value else ""
            wb.close()

            # 判定逻辑：
            # 1. 如果单元格完全为空，视为缺失
            # 2. 如果包含"辅导员："但冒号后有2个以上空格，视为缺失
            is_teach_missing = not a2_val or re.search(pattern_teach, a2_val) or "辅导员：" not in a2_val
            is_liaison_missing = not a3_val or re.search(pattern_liaison, a3_val) or "联络员1：" not in a3_val

            target_folder = None

            if is_teach_missing and is_liaison_missing:
                target_folder = FOLDER_ALL
            elif is_teach_missing:
                target_folder = FOLDER_TEACH
            elif is_liaison_missing:
                target_folder = FOLDER_LIAISON

            if target_folder:
                shutil.move(fname, os.path.join(target_folder, fname))
                counts[target_folder] += 1
                print(f"[缺失] {fname} -> 分类至: {target_folder}")

        except Exception as e:
            print(f"处理 {fname} 时发生错误: {e}")

    print(f"\n筛查汇总报告：")
    print(f"两者皆无: {counts[FOLDER_ALL]} | 仅缺师资: {counts[FOLDER_TEACH]} | 仅缺联络: {counts[FOLDER_LIAISON]}")

if __name__ == "__main__":
    refined_data_audit()