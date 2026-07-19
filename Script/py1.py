######################
# 功能: 从 Word 文档中提取标题、发稿时间和副标题，并保存为 Excel 文件。
# 
# 处理逻辑:
# 1. 从 Word 文档中提取标题、发稿时间和副标题。
# 2. 判断每个段落是否是全加粗的，如果是，则认为是标题。
# 3. 将提取的数据保存为 Excel 文件。
# 
######################
# import os
import re
from docx import Document
import pandas as pd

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
            print(f"【发现主标题】: {current_bold_text}")
            extracted_data.append({
                    "新闻稿标题": current_bold_text,
                    "发稿时间": "",
                    "副标题": ""  # 此时副标题为空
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
    WORD_FILE = "20240415-20251231科贸喜讯通报摘录-20260519-2_已删除发布信息.docx"
    EXCEL_FILE = "科贸喜讯通报标题提取.xlsx"
    
    # 1. 执行提取
    data = extract_news_data(WORD_FILE)
    
    # 2. 执行保存
    save_to_excel(data, EXCEL_FILE)