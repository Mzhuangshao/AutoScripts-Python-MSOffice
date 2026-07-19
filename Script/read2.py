######################
# 功能: 优化版拆解班级名
# 
# 处理逻辑:
# 1. 提取学院 (支持带括号的学院名，如：外语学院(国际交流学院))
# 2. 提取年级 (4位数字 + 级)
# 3. 清理数据：去掉中间多余的 "xxx专业" 字样
# 4. 提取备注（最后一个括号内的内容）
# 
######################
import pandas as pd
import re
import os

def advanced_split_class_names():
    file_path = 'sheet1.xlsx'
    if not os.path.exists(file_path):
        print(f"错误：找不到文件 {file_path}")
        return

    df = pd.read_excel(file_path)

    def parse_complex_name(full_name):
        college, year, major, special = "", "", "", ""
        if pd.isna(full_name) or full_name == "":
            return college, year, major, special

        text = str(full_name).strip()

        # 1. 提取学院 (支持带括号的学院名，如：外语学院(国际交流学院))
        # 逻辑：匹配到最后一个“学院”二字为止
        college_match = re.search(r"^(.*?学院(?:\(.*?学院\))?)", text)
        if college_match:
            college = college_match.group(1)
            text = text[len(college):] # 截断已匹配部分，方便后续匹配

        # 2. 提取年级 (4位数字 + 级)
        year_match = re.search(r"(\d{4}级)", text)
        if year_match:
            year = year_match.group(1)
            text = text.split(year)[-1] # 只保留年级之后的内容

        # 3. 清理数据：去掉中间多余的 "xxx专业" 字样
        # 例如将 "畜牧兽医专业畜牧兽医" 简化为 "畜牧兽医"
        text = re.sub(r"^.*?专业", "", text)

        # 4. 提取备注（最后一个括号内的内容）
        # 逻辑：寻找形如 (内容) 的部分
        special_match = re.search(r"\(([^()]+)\)", text)
        if special_match:
            special = special_match.group(1)
            # 专业名就是去掉括号内容和末尾“班”字的部分
            major = text.replace(f"({special})", "").rstrip('班').strip()
        else:
            # 如果没有括号，剩下的全是专业名
            major = text.rstrip('班').strip()

        return college, year, major, special

    # 应用新逻辑
    split_results = df['班级名'].apply(parse_complex_name)
    df['学院'], df['年级'], df['专业'], df['备注'] = zip(*split_results)

    # 保存
    df.to_excel(file_path, index=False)
    print("优化版拆解完成！已适配复杂命名规则。")

if __name__ == "__main__":
    advanced_split_class_names()