######################
# 功能: 预览匹配逻辑
# 
# 处理逻辑:
# 1. 预先从Excel中筛选出符合条件的记录（模糊匹配核心词）
# 2. 根据核心关键词进行模糊匹配，匹配要求为需要匹配到核心关键词且年份和班号逻辑一致（情况A：班号完全一致；情况B：Excel无班号且文件是1班或无班号（处理唯一班级）））
# 3. 若匹配成功，则将匹配到的文件名写入到指定的文件中
# 
######################
import pandas as pd
import os
import re

# ================= 预览配置区 =================
# 指定专业名称中的核心关键词（例如："畜牧" 或 "影视"）
TARGET_PROFESSION_KEY = "茶艺" 

# 指定特殊类型关键词
TARGET_TYPE_KEY = "学历提升" 
# =============================================

def precision_preview():
    SOURCE_FILE = 'messagetemp.xlsx'
    if not os.path.exists(SOURCE_FILE):
        print(f"找不到源文件: {SOURCE_FILE}")
        return

    # 加载源数据
    df = pd.read_excel(SOURCE_FILE)
    df.iloc[:, [1]] = df.iloc[:, [1]].ffill()

    # 获取当前目录文件库
    all_files = [f for f in os.listdir('.') if f.endswith('.xlsx') and f != SOURCE_FILE]

    def get_file_info(name):
        s = str(name)
        # 提取年份
        year_match = re.search(r'20\d{2}', s)
        year = year_match.group() if year_match else ""
        # 提取班号
        num_match = re.search(r'(\d+)班', s)
        if not num_match:
            num_match = re.search(r'(\d+)$', s)
        num = num_match.group(1) if num_match else ""
        return year, num

    print(f"{'='*60}")
    print(f"模式：匹配预览（不执行写入）")
    print(f"筛选条件：专业包含【{TARGET_PROFESSION_KEY}】 且 类型包含【{TARGET_TYPE_KEY}】")
    print(f"{'='*60}\n")
    print(f"{'Excel班级信息':<35} | {'匹配到的文件名':<40} | {'状态'}")
    print("-" * 100)
    
    match_count = 0
    total_relevant_rows = 0

    for idx, row in df.iterrows():
        ex_year_raw = str(row.iloc[1])
        ex_class_raw = str(row.iloc[3])
        
        # 1. 筛选 Excel 里的目标行（模糊匹配核心词）
        if TARGET_PROFESSION_KEY not in ex_class_raw or TARGET_TYPE_KEY not in ex_class_raw:
            continue
        
        total_relevant_rows += 1
        ex_year, ex_num = get_file_info(ex_year_raw + ex_class_raw)
        
        # 2. 在文件库中寻找匹配
        matched_file = None
        for fname in all_files:
            # 文件名模糊匹配：包含专业关键词 且 包含类型关键词
            if TARGET_PROFESSION_KEY in fname and TARGET_TYPE_KEY in fname:
                f_year, f_num = get_file_info(fname)
                
                # 年份和班号逻辑：
                # 情况A：班号完全一致
                # 情况B：Excel无班号且文件是1班或无班号（处理唯一班级）
                is_num_match = (ex_num == f_num) or (ex_num == "" and f_num == "1")
                
                if ex_year == f_year and is_num_match:
                    matched_file = fname
                    break
        
        if matched_file:
            match_count += 1
            status = "✅ 已找到"
        else:
            matched_file = "--- 未能找到匹配文件 ---"
            status = "❌ 缺失"
            
        print(f"{ex_class_raw:<35} | {matched_file:<40} | {status}")

    print(f"\n{'='*60}")
    print(f"预览总结：")
    print(f"Excel 中符合条件的记录总数: {total_relevant_rows}")
    print(f"成功匹配到的文件总数: {match_count}")
    if total_relevant_rows > 0:
        print(f"匹配率: {match_count / total_relevant_rows * 100:.1f}%")
    print(f"{'='*60}")

if __name__ == "__main__":
    precision_preview()