######################
# 功能: 删除 Word 文档中的“发稿时间...供稿部门...”整行
# 
# 说明:
# 1. 读取单一 Word 文档，利用正则表达式查找并物理删除独立的【发稿时间...供稿部门...】整行
# 2. 保留其他段落内容，仅删除匹配的独立行
# 3. 保存处理后的新文档，可选择覆盖原文件或保存到指定路径
# 
######################
import os
import re
from docx import Document

def delete_publish_info_lines(file_path, output_path=None):
    """
    读取单一 Word 文档，利用正则表达式查找并物理删除独立的“发稿时间...供稿部门...”整行。
    
    :param file_path: 输入的 Word 文件路径
    :param output_path: 输出的文件路径（若为 None 则覆盖原文件）
    """
    # 1. 检查并加载 Word 文档
    if not os.path.exists(file_path):
        print(f"错误：找不到指定文件 {file_path}")
        return
        
    doc = Document(file_path)
    
    # 2. 编译全新的正则表达式
    # 匹配示例："发稿时间：2025年12月16日 供稿部门：教务部"
    # re.DOTALL 确保即使中间有意外的换行也能匹配
    target_pattern = re.compile(r'^\s*发稿时间：.*?供稿部门：.*?\s*$', re.DOTALL)
    
    paragraphs_to_remove = []
    
    # 3. 第一步：检索段落，锁定目标
    for paragraph in doc.paragraphs:
        # 去除首尾不可见字符后进行比对
        cleaned_text = paragraph.text.strip()
        
        if target_pattern.match(cleaned_text):
            print(f"【命中目标】准备物理删除该行: {cleaned_text}")
            # 记录需要删除的段落对象
            paragraphs_to_remove.append(paragraph)
            
    # 4. 第二步：执行底层的 XML 物理删除
    if not paragraphs_to_remove:
        print("提示：未在文档中找到匹配该特征的独立行。")
        return

    for paragraph in paragraphs_to_remove:
        p_element = paragraph._element
        p_parent = p_element.getparent()
        if p_parent is not None:
            # 从文档底层结构中彻底移除该段落元素
            p_parent.remove(p_element)
            
    # 5. 保存处理后的新文档
    save_path = output_path if output_path else file_path
    doc.save(save_path)
    print(f"\n物理删除完成！共删除了 {len(paragraphs_to_remove)} 行。新文件已保存至: {save_path}")

# --- 脚本主入口 ---
if __name__ == "__main__":
    # 配置你要处理的实际文件路径
    INPUT_DOC = "20240421-20251231科贸校友动态摘录-2.docx"
    OUTPUT_DOC = "20240421-20251231科贸校友动态摘录-2_已删除发布信息.docx"
    
    # 执行清理函数
    delete_publish_info_lines(INPUT_DOC, OUTPUT_DOC)