######################
# 功能: 从 Word 文档中提取新闻稿标题、发稿时间和副标题。
# 
# 说明:
# 1. 从 Word 文档中提取标题、发稿时间和副标题。
# 2. 根据段落是否整段加粗来判断是主标题还是副标题。
# 
# 匹配逻辑:
# 1. 如果一个段落整段加粗，且后两行包含“发稿时间：”，则认为是新闻稿主标题。
# 2. 如果一个段落整段加粗，但后两行不包含“发稿时间：”，则认为是新闻稿副标题。
# 
###################

import os
import re
from docx import Document
import pandas as pd
"""
标题加粗+发稿时间
格式为
"""


def is_paragraph_fully_bold(paragraph):
    """
    检查一个段落是否整段完全加粗。
    """
    # 如果段落完全没有文字，直接跳过
    if not paragraph.text.strip():
        return False
        
    # 检查段落中的所有文字块（Runs）
    # 只有当所有包含文本的 run 都显式标记为 bold，才算全加粗
    has_text = False
    for run in paragraph.runs:
        if run.text.strip(): # 只检查有实际内容的文本块
            has_text = True
            if not run.bold:
                return False
                
    return has_text

def extract_news_data(docx_path):
    """
    解析 Word 文档，提取标题、发稿时间和副标题。
    """
    if not os.path.exists(docx_path):
        print(f"错误：未找到文件 {docx_path}")
        return []

    doc = Document(docx_path)
    paragraphs = doc.paragraphs
    total_p = len(paragraphs)
    
    extracted_data = []
    
    # 遍历每一个段落
    for i in range(total_p):
        p = paragraphs[i]
        
        # 步骤 1：判断当前行是否是全加粗行
        if is_paragraph_fully_bold(p):
            current_bold_text = p.text.strip()
            
            # 步骤 2：检查后两行是否有“发稿时间：”
            has_time_flag = False
            found_time_text = ""
            
            # 检查接下来的两行（注意不要超出文档总行数边界）
            for check_idx in range(i + 1, min(i + 3, total_p)):
                next_p_text = paragraphs[check_idx].text.strip()
                if "发稿时间：" in next_p_text:
                    has_time_flag = True
                    found_time_text = next_p_text
                    break # 找到了就停止检查后两行
            
            # 步骤 3：根据检查结果进行分类归档
            if has_time_flag:
                # 情况 A：是新闻稿主标题
                print(f"【发现主标题】: {current_bold_text} | {found_time_text}")
                extracted_data.append({
                    "新闻稿标题": current_bold_text,
                    "发稿时间": found_time_text,
                    "副标题": ""  # 此时副标题为空
                })
            else:
                # 情况 B：是副标题
                print(f"【发现副标题】: {current_bold_text}")
                extracted_data.append({
                    "新闻稿标题": "",  # 此时主标题为空
                    "发稿时间": "",
                    "副标题": current_bold_text
                })
                
    return extracted_data

def save_to_excel(data_list, output_xlsx):
    """
    将提取的数据列表转换为 DataFrame 并保存为 Excel 文件。
    """
    if not data_list:
        print("没有提取到任何有效数据，未生成 Excel 文件。")
        return
        
    # 转换为 Pandas DataFrame 结构
    df = pd.DataFrame(data_list)
    
    # 调整列顺序，使其符合阅读习惯
    df = df[["新闻稿标题", "发稿时间", "副标题"]]
    
    # 写入 Excel
    df.to_excel(output_xlsx, index=False)
    print(f"\n 数据已成功整合并写入 Excel 报表: {output_xlsx}")

# --- 脚本主入口 ---
if __name__ == "__main__":
    # 配置你的输入和输出路径
    WORD_FILE = "20240421-20251231科贸校友动态摘录-2.docx"
    EXCEL_FILE = "科贸校友动态标题提取.xlsx"
    
    # 1. 执行提取
    data = extract_news_data(WORD_FILE)
    
    # 2. 执行保存
    save_to_excel(data, EXCEL_FILE)