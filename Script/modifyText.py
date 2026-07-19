######################
# 功能: 通过特定标题触发，对文档正文进行格式化处理
# 
# 处理逻辑:
# 1. 检查文档中第10页（或正文页码为10）的那个红色居中大标题的完整文字
# 2. 如果找到，从下一段开始，对所有非标题内容统一刷格式
# 3. 刷格式逻辑：
#    - 文本段落：首行缩进26磅，两端对齐，字体为微软雅黑，字号为13磅，不加粗
#    - 图片段落：首行缩进0磅，两端对齐，字体为微软雅黑，字号为13磅，居中对齐
# 
######################
import os
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn

def set_run_font_to_msyh(run, size_pt=13):
    """
    强制将一个文本块（Run）的字体设置为微软雅黑，字号设为指定磅值，字形为 Regular。
    """
    run.font.name = '微软雅黑'
    run.font.size = Pt(size_pt)
    run.bold = False      # Regular 标准体，不加粗
    run.italic = False    # 不倾斜
    
    # 底层 XML 强制指定中文字体（East Asia Font）为微软雅黑，防止 Office 软件误判
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.get_or_add_rFonts()
    rFonts.set(qn('w:eastAsia'), '微软雅黑')

def has_image_in_paragraph(paragraph):
    """
    检查段落底层 XML 中是否包含图片组件（drawing 或 pic）
    """
    p_xml = paragraph._element.xml
    if "w:drawing" in p_xml or "w:pic" in p_xml:
        return True
    return False

def format_body_by_trigger_title(file_path, trigger_title_text, output_path=None):
    """
    不计算分页符，直接通过第10页/正文开始处的“特定标题”作为触发开关。
    一旦匹配到该标题，后续的所有非标题内容全部统一刷格式。
    """
    if not os.path.exists(file_path):
        print(f"错误：未找到文件 {file_path}")
        return

    doc = Document(file_path)
    
    # 核心控制开关：默认关闭，直到撞见目标标题才打开
    start_formatting = False
    
    text_p_count = 0
    img_p_count = 0
    
    print(f"正在全网搜寻正文切入点标题：『{trigger_title_text}』...")
    print("-" * 60)

    for paragraph in doc.paragraphs:
        cleaned_text = paragraph.text.strip()
        
        # 1. 触发器检查：如果还没开启格式化，检查当前行是否是我们要找的第10页那个标题
        if not start_formatting:
            if trigger_title_text in cleaned_text:
                start_formatting = True
                print(f"🎯 成功定位！已找到第10页目标起点：『{cleaned_text}』。从下一段开始全面格式化正文。")
                print("-" * 60)
                continue  # 标题本身的格式我们在上一步已经调好了，直接跳过处理下一段
            else:
                continue  # 没找到起点前，前10页的所有内容通通直接放行，绝不触碰

        # 2. 过滤绝对空白行
        if not cleaned_text and not has_image_in_paragraph(paragraph):
            continue

        # 3. 排除后续的其他大标题：如果样式名称包含“标题”或“Heading”，说明是后面的章节标题，跳过
        style_name = paragraph.style.name
        if "Heading" in style_name or "标题" in style_name:
            continue

        # 4. 进入正文流程：分流处理文本与图片
        p_format = paragraph.paragraph_format
        
        if has_image_in_paragraph(paragraph):
            # --- 情况 A：图片段落 ---
            p_format.first_line_indent = Pt(0)  # 清除首行缩进
            p_format.left_indent = Pt(0)        # 清除左缩进
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER # 强制居中
            img_p_count += 1
        else:
            # --- 情况 B：纯文本正文段落 ---
            p_format.first_line_indent = Pt(26) # 首行缩进 2 字符 (13pt字体下约26磅)
            paragraph.alignment = WD_ALIGN_PARAGRAPH.LEFT  # 两端/左对齐
            
            # 刷字体属性
            for run in paragraph.runs:
                if run.text.strip():
                    set_run_font_to_msyh(run, size_pt=13)
            text_p_count += 1

    # 5. 保存文档
    if start_formatting:
        save_path = output_path if output_path else file_path
        doc.save(save_path)
        print("-" * 60)
        print(f"🎉 格式化大获成功！")
        print(f"   已刷正文文本段落：{text_p_count} 个")
        print(f"   已调整图片居中段落：{img_p_count} 个")
        print(f"安全存储至: {save_path}")
    else:
        print("-" * 60)
        print(f"❌ 警告：在文档中完全没有找到包含『{trigger_title_text}』的行，未做任何修改。")

# --- 脚本启动入口 ---
if __name__ == "__main__":
    INPUT_FILE = "报告_已升级大纲标题.docx"
    OUTPUT_FILE = "报告_正文格式完美化.docx"
    
    # 💡 请在此处输入你文档中，第10页（或正文页码为10）的那个红色居中大标题的完整文字
    START_TITLE = "2025年广东省青少年校园足球联赛（大学丙组）总决赛在我校开幕" 
    
    format_body_by_trigger_title(INPUT_FILE, START_TITLE, OUTPUT_FILE)