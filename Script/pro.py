######################
# 功能: 删除 Word 文档中以“来源：”开头、以“【字体：小 大】”结尾的独立整行段落。
# 
# 说明:
# 1. 使用更宽松的正则表达式，匹配以“来源：”开头、以“【字体：小 大】”结尾的独立整行段落。
# 2. 若匹配到目标段落，则将其从文档中删除。
# 
######################
import os
import re
from docx import Document

def delete_lines_by_relaxed_regex(file_path, output_path=None):
    """
    使用更宽松的正则规则，物理删除以“来源：”开头、以“【字体：小 大】”结尾的独立整行段落。
    
    :param file_path: 输入的 Word 文件路径
    :param output_path: 输出的 Word 文件路径（若为 None 则覆盖原文件）
    """
    # 1. 检查文件是否存在
    if not os.path.exists(file_path):
        print(f"错误：未找到文件 {file_path}")
        return
        
    doc = Document(file_path)
    
    # 2. 编译更宽松的正则表达式
    # re.DOTALL: 让 . 能够匹配包含换行符 \n 在内的任意字符
    # re.MULTILINE: 确保 ^ 和 $ 能匹配每一行的开头和结尾
    relaxed_pattern = re.compile(r'^\s*来源：.*?【字体：小 大】\s*$', re.DOTALL | re.MULTILINE)
    
    paragraphs_to_remove = []
    
    # 3. 第一步：检索所有段落，锁定目标
    for paragraph in doc.paragraphs:
        # 去除首尾空白后进行匹配，增加容错率
        text_to_check = paragraph.text.strip()
        
        if relaxed_pattern.match(text_to_check):
            print(f"【命中目标】准备删除以下段落:\n{paragraph.text}")
            paragraphs_to_remove.append(paragraph)
            
    # 4. 第二步：集中执行物理删除
    if not paragraphs_to_remove:
        print("提示：使用新规则后仍未找到匹配的独立行。请检查文档文字是否完全一致。")
        return

    for paragraph in paragraphs_to_remove:
        p_element = paragraph._element
        p_parent = p_element.getparent()
        if p_parent is not None:
            p_parent.remove(p_element) # 从 XML 树中彻底移除该段落
            
    # 5. 保存文档
    save_path = output_path if output_path else file_path
    doc.save(save_path)
    print(f"\n成功！已成功删除 {len(paragraphs_to_remove)} 处目标段落。新文件已保存至: {save_path}")

# --- 运行测试 ---
if __name__ == "__main__":
    # 配置你的文件路径
    INPUT_FILE = "20240421-20251231科贸校友动态摘录-2_已删除发布信息.docx"
    OUTPUT_FILE = "20240421-20251231科贸校友动态摘录-2_已删除发布信息_松散匹配清理.docx"
    
    delete_lines_by_relaxed_regex(INPUT_FILE, OUTPUT_FILE)