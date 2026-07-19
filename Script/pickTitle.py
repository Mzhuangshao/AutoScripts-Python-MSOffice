######################
# 功能: 精准扫描并升级指定样式标题
# 
# 说明:
# 1. 扫描指定文档（跳过前10页），精准匹配居中、小二号、红色(#FF0000)的独立行标题
# 2. 将其样式修改为“标题 1”，并保持原有的字体、字号、颜色和居中对齐
# 
######################
import os
from docx import Document
from docx.shared import RGBColor, Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH

def upgrade_specific_red_titles(file_path, output_path=None):
    """
    遍历文档（跳过前10页），精准匹配居中、小二号、红色(#FF0000)的独立行标题，
    将其样式修改为“标题 1”，并保持原有的字体、字号、颜色和居中对齐。
    """
    if not os.path.exists(file_path):
        print(f"错误：未找到文件 {file_path}")
        return

    doc = Document(file_path)
    
    page_count = 1  # 页码计数器
    modified_count = 0
    TARGET_SIZE = Pt(16)  # 小二字号对应 18 磅
    TARGET_COLOR = RGBColor(255, 0, 0)  # #FF0000 对应的 RGB 值
    
    print("开始精准扫描目标标题...")
    print("-" * 60)

    for idx, paragraph in enumerate(doc.paragraphs):
        
        # 1. 页码估算：检测硬分页符
        if "w:br" in paragraph._element.xml and 'type="page"' in paragraph._element.xml:
            page_count += 1
            
        # 严格跳过前 10 页
        if page_count <= 1:
            continue
            
        # 过滤空白行
        if not paragraph.text.strip():
            continue

        # 2. 硬件条件一：检查是否“居中对齐”
        # Word中居中对齐的值等于 WD_ALIGN_PARAGRAPH.CENTER (也就是数字 1)
        if paragraph.alignment != WD_ALIGN_PARAGRAPH.CENTER:
            continue

        # 3. 硬件条件二与三：检查文本块的“字号”和“颜色”
        is_red_and_small_two = False
        
        # 临时备份变量（用于样式切换后的原貌还原）
        original_font_name = None
        
        for run in paragraph.runs:
            if run.text.strip():
                # 检查颜色
                is_red = (run.font.color and run.font.color.rgb == TARGET_COLOR)
                
                # 检查字号（小二为18磅）。
                # 容错处理：如果run上没写字号(None)，通常代表继承了段落默认的18磅设置
                is_size_match = (run.font.size == TARGET_SIZE or run.font.size is None)
                
                if is_red and is_size_match:
                    is_red_and_small_two = True
                    original_font_name = run.font.name  # 记录字体名称（如方正兰亭刊宋）
                    break

        # 4. 条件完全契合，执行物理升级
        if is_red_and_small_two:
            print(f"【命中目标】(页码:{page_count}) -> {paragraph.text.strip()}")
            
            # 切换为系统大纲标题样式
            try:
                paragraph.style = doc.styles['Heading 1']
            except KeyError:
                paragraph.style = doc.styles['标题 1']
            
            # 关键：切换样式会重置对齐方式和字体，必须立刻强制还原
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER  # 重新居中
            
            for run in paragraph.runs:
                run.font.color.rgb = TARGET_COLOR          # 重新涂红
                run.font.size = TARGET_SIZE                # 重新变回小二
                if original_font_name:
                    run.font.name = original_font_name     # 重新绑定原字体
                    
            modified_count += 1

    # 5. 存储文档
    if modified_count > 0:
        save_path = output_path if output_path else file_path
        doc.save(save_path)
        print("-" * 60)
        print(f"🎉 处理成功！共定位并升级了 {modified_count} 个标准标题。新文件已保存。")
    else:
        print("-" * 60)
        print("未找到完全符合“居中、红色、小二号”的标题行。")

# --- 脚本启动 ---
if __name__ == "__main__":
    INPUT_DOC = "《科贸校友》第4期-编辑版+目录设计-20260610-2(2).docx"
    OUTPUT_DOC = "报告_已升级大纲标题.docx"
    
    upgrade_specific_red_titles(INPUT_DOC, OUTPUT_DOC)