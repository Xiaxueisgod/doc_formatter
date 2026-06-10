#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Word文档格式修改工具
根据标准模板自动修改Word文档格式

作者: Zeni Kong
版本: 1.1.0
日期: 2026-03-17
"""

from docx import Document
from docx.shared import Pt, Cm
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import copy
import re
import sys
import os


if hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(errors="replace")
if hasattr(sys.stderr, "reconfigure"):
    sys.stderr.reconfigure(errors="replace")


# ==================== 格式配置 ====================
FORMAT_CONFIG = {
    'page': {
        'width': 21.0,  # cm
        'height': 29.7,  # cm
        'margin_top': 2.54,
        'margin_bottom': 2.54,
        'margin_left': 3.17,
        'margin_right': 3.17,
    },
    'chapter_title': {
        'pattern': r'^第\s*\d+\s*章',
        'font': '黑体',
        'size': 16,  # pt (三号)
        'alignment': WD_ALIGN_PARAGRAPH.CENTER,
        'bold': True,
        'page_break': True,
    },
    'section_title': {
        'pattern': r'^第\s*\d+\s*节',
        'font': '楷体_GB2312',
        'size': 14,  # pt (四号)
        'alignment': WD_ALIGN_PARAGRAPH.CENTER,
        'bold': False,
    },
    # 注意：必须先匹配4级正文(X.X.X.X)，再匹配3级条标题(X.X.X)
    'paragraph_title': {
        # 4级正文：X.X.X.X 格式（如1.1.1.1、1.1.1.2、1.1.2.1）
        'pattern': r'^\d+\.\d+\.\d+\.\d+',
        'number_font': 'Times New Roman',
        'text_font': '宋体',
        'size': 10.5,  # pt (五号)
        'alignment': WD_ALIGN_PARAGRAPH.LEFT,
        'bold': False,
    },
    'article_title': {
        # 3级条标题：X.X.X 格式，后面是空格+文字（如"1.1.1 适用范围"）
        # 注意：必须确保后面不是数字（排除4级正文）
        'pattern': r'^\d+\.\d+\.\d+(?:\s+[^\d]|\s*$)',
        'number_font': 'Times New Roman',
        'text_font': '黑体',
        'size': None,
        'alignment': WD_ALIGN_PARAGRAPH.LEFT,
        'bold': None,
    },
    'list_item': {
        'pattern': r'^\(\d+\)',
        'number_font': 'Times New Roman',
        'text_font': '宋体',
        'alignment': WD_ALIGN_PARAGRAPH.LEFT,
    },
}


ALIGNMENT_MAP = {
    'left': WD_ALIGN_PARAGRAPH.LEFT,
    'center': WD_ALIGN_PARAGRAPH.CENTER,
    'right': WD_ALIGN_PARAGRAPH.RIGHT,
    'justify': WD_ALIGN_PARAGRAPH.JUSTIFY,
}


def merge_format_config(config_overrides=None):
    """Return an isolated formatting config for one formatting run."""
    config = copy.deepcopy(FORMAT_CONFIG)
    if not config_overrides:
        return config

    for section_name, section_overrides in config_overrides.items():
        if section_name not in config or not isinstance(section_overrides, dict):
            continue
        for key, value in section_overrides.items():
            if value is None:
                continue
            if key == 'alignment' and isinstance(value, str):
                value = ALIGNMENT_MAP.get(value.lower(), config[section_name].get(key))
            config[section_name][key] = value

    return config


# ==================== 核心函数 ====================

def get_paragraph_type(text):
    """
    判断段落类型
    
    Returns:
        'chapter': 章标题 (第X章/第 X 章/第一章等)
        'section': 节标题 (第X节/第 X 节/第二节等)
        'article': 3级条标题
        'paragraph': 4级款标题 (包括 X.X.X.X 和 (X) 格式)
        'list': 列表项（表格中的项目）
        'text': 普通文本
        'empty': 空行
    """
    text = text.strip()
    if not text:
        return 'empty'
    
    # 章标题：第X章、第 X 章、第一章等
    if re.match(r'^第\s*\d+\s*章', text) or re.match(r'^第[一二三四五六七八九十]+章', text):
        return 'chapter'
    # 节标题：第X节、第 X 节、第二节等
    elif re.match(r'^第\s*\d+\s*节', text) or re.match(r'^第[一二三四五六七八九十]+节', text):
        return 'section'
    # 4级款标题：X.X.X.X 格式 或 (X) 格式
    elif re.match(r'^\d+\.\d+\.\d+\.\d+', text):
        return 'paragraph'
    elif re.match(r'^\(\d+\)', text):
        return 'paragraph'  # (1)、(2) 等也视为4级款标题
    elif re.match(r'^\d+\.\d+\.\d+(?:\s+[^\d]|\s*$)', text):
        return 'article'
    else:
        return 'text'


def clear_paragraph_formatting(para):
    """
    清除段落的所有格式设置
    """
    # 清除段落级格式
    para.alignment = WD_ALIGN_PARAGRAPH.LEFT
    para.paragraph_format.space_before = Pt(0)
    para.paragraph_format.space_after = Pt(0)
    para.paragraph_format.line_spacing = 1.0
    para.paragraph_format.first_line_indent = None
    
    # 移除段前分页符
    pPr = para._p.get_or_add_pPr()
    for child in list(pPr):
        if child.tag.endswith('pageBreakBefore'):
            pPr.remove(child)


def set_chinese_font(run, font_name, font_size=None, bold=None):
    """
    设置中文字体（包含完整的XML字体设置）
    
    Args:
        run: docx的Run对象
        font_name: 字体名称
        font_size: 字号（pt）
        bold: 是否加粗
    """
    run.font.name = font_name
    if font_size:
        run.font.size = Pt(font_size)
    if bold is not None:
        run.font.bold = bold
    
    # XML字体设置（关键）
    r = run._element
    rPr = r.get_or_add_rPr()
    rFonts = rPr.get_or_add_rFonts()
    rFonts.set(qn('w:ascii'), font_name)
    rFonts.set(qn('w:hAnsi'), font_name)
    rFonts.set(qn('w:eastAsia'), font_name)
    rFonts.set(qn('w:cs'), font_name)
    rFonts.set(qn('w:hint'), 'eastAsia')
    
def set_latin_font(run, font_name, font_size=None, bold=None):
    """设置西文字体。"""
    run.font.name = font_name
    if font_size:
        run.font.size = Pt(font_size)
    if bold is not None:
        run.font.bold = bold

    r = run._element
    rPr = r.get_or_add_rPr()
    rFonts = rPr.get_or_add_rFonts()
    rFonts.set(qn('w:ascii'), font_name)
    rFonts.set(qn('w:hAnsi'), font_name)

def set_mixed_font(run, number_font, text_font, font_size=None, bold=None):
    """设置中西文复合字体。"""
    run.font.name = number_font
    if font_size:
        run.font.size = Pt(font_size)
    if bold is not None:
        run.font.bold = bold

    r = run._element
    rPr = r.get_or_add_rPr()
    rFonts = rPr.get_or_add_rFonts()
    rFonts.set(qn('w:ascii'), number_font)
    rFonts.set(qn('w:hAnsi'), number_font)
    rFonts.set(qn('w:eastAsia'), text_font)
    rFonts.set(qn('w:cs'), text_font)
    rFonts.set(qn('w:hint'), 'eastAsia')

def add_page_break(para):
    """添加段前分页符"""
    pPr = para._p.get_or_add_pPr()
    page_break = OxmlElement('w:pageBreakBefore')
    pPr.insert(0, page_break)


def format_chapter_title(para, text, config):
    """格式化章标题"""
    # 先清除原有格式
    clear_paragraph_formatting(para)
    
    para.alignment = config['alignment']
    para.clear()
    run = para.add_run(text)
    set_chinese_font(run, config['font'], config['size'], config['bold'])
    
    # 添加段前分页符
    if config.get('page_break'):
        add_page_break(para)


def format_section_title(para, text, config):
    """格式化节标题"""
    clear_paragraph_formatting(para)
    
    para.alignment = config['alignment']
    para.clear()
    run = para.add_run(text)
    set_chinese_font(run, config['font'], config['size'], config['bold'])


def format_article_title(para, text, config):
    """格式化条标题 (X.X.X) - 3级"""
    clear_paragraph_formatting(para)
    
    para.alignment = config['alignment']
    match = re.match(r'^(\d+\.\d+\.\d+)(\s*)(.+)', text)
    if match:
        para.clear()
        # 编号 - Times New Roman
        run_num = para.add_run(match.group(1))
        set_latin_font(run_num, config['number_font'], config.get('size'), config.get('bold'))
        
        # 空格
        run_space = para.add_run(match.group(2))
        if config.get('size'):
            run_space.font.size = Pt(config['size'])
        
        # 标题文字
        run_text = para.add_run(match.group(3))
        set_chinese_font(run_text, config['text_font'], config.get('size'), config.get('bold'))


def format_paragraph_title(para, text, config):
    """格式化款标题 (X.X.X.X) 或 (X) - 4级正文"""
    clear_paragraph_formatting(para)
    
    para.alignment = config['alignment']
    
    # 匹配 X.X.X.X 格式
    match = re.match(r'^(\d+\.\d+\.\d+\.\d+)(\s*)(.+)', text)
    if match:
        para.clear()
        # 编号 - Times New Roman 五号
        run_num = para.add_run(match.group(1))
        set_latin_font(run_num, config['number_font'], config['size'], config.get('bold'))
        
        # 空格
        run_space = para.add_run(match.group(2))
        run_space.font.size = Pt(config['size'])
        run_space.font.bold = config.get('bold', False)
        
        # 正文 - 复合字体
        run_text = para.add_run(match.group(3))
        set_mixed_font(run_text, config['number_font'], config['text_font'], config['size'], config.get('bold'))
        return
    
    # 匹配 (X) 格式
    match = re.match(r'^(\(\d+\))(\s*)(.+)', text)
    if match:
        para.clear()
        # 编号 - Times New Roman 五号
        run_num = para.add_run(match.group(1))
        set_latin_font(run_num, config['number_font'], config['size'], config.get('bold'))
        
        # 空格
        run_space = para.add_run(match.group(2))
        run_space.font.size = Pt(config['size'])
        run_space.font.bold = config.get('bold', False)
        
        # 正文 - 复合字体
        run_text = para.add_run(match.group(3))
        set_mixed_font(run_text, config['number_font'], config['text_font'], config['size'], config.get('bold'))


def format_list_item(para, text, config):
    """格式化列表项 ((X))"""
    clear_paragraph_formatting(para)
    
    para.alignment = config['alignment']
    match = re.match(r'^(\(\d+\))(\s*)(.+)', text)
    if match:
        para.clear()
        # 编号 - Times New Roman
        run_num = para.add_run(match.group(1))
        run_num.font.name = config['number_font']
        r = run_num._element
        rPr = r.get_or_add_rPr()
        rFonts = rPr.get_or_add_rFonts()
        rFonts.set(qn('w:ascii'), config['number_font'])
        rFonts.set(qn('w:hAnsi'), config['number_font'])
        
        # 空格
        para.add_run(match.group(2))
        
        # 正文
        run_text = para.add_run(match.group(3))
        set_chinese_font(run_text, config['text_font'])


def set_empty_line_format(para):
    """设置空行的格式（与4级正文一致：10.5pt）"""
    # 清除段落中的现有内容
    para._p.clear()
    
    # 添加段落属性
    pPr = para._p.get_or_add_pPr()
    
    # 设置段落间距
    spacing = OxmlElement('w:spacing')
    spacing.set(qn('w:line'), '240')  # 单倍行距
    spacing.set(qn('w:lineRule'), 'auto')
    pPr.append(spacing)
    
    # 添加一个空的run来设置字体大小
    r = OxmlElement('w:r')
    rPr = OxmlElement('w:rPr')
    
    # 设置字体大小
    sz = OxmlElement('w:sz')
    sz.set(qn('w:val'), '21')  # 10.5pt = 21 half-points
    szCs = OxmlElement('w:szCs')
    szCs.set(qn('w:val'), '21')
    
    rPr.append(sz)
    rPr.append(szCs)
    r.append(rPr)
    para._p.append(r)
    
    # 验证设置是否成功
    sz_check = para._p.findall('.//{http://schemas.openxmlformats.org/wordprocessingml/2006/main}sz')
    if sz_check:
        actual_val = sz_check[0].get(qn('w:val'))
        if actual_val != '21':
            print(f"  警告: 空行格式设置失败，sz={actual_val}")


def process_spacing_rules(doc):
    """
    处理段落间距规则：
    1. 删除所有空行
    2. 根据规则添加需要的空行
    3. 统一设置空行格式
    """
    print("处理段落间距规则...")
    
    # 第一步：删除所有空行
    print("  第一步：删除所有空行...")
    empty_paras = []
    for para in doc.paragraphs:
        if not para.text.strip():
            empty_paras.append(para)
    
    # 从后向前删除，避免索引变化
    for para in reversed(empty_paras):
        para._p.getparent().remove(para._p)
    
    print(f"    删除了 {len(empty_paras)} 个空行")
    
    # 第二步：根据规则添加需要的空行
    print("  第二步：根据规则添加空行...")
    
    # 收集所有需要添加空行的位置
    need_empty_after = []
    paragraphs_info = []
    for para in doc.paragraphs:
        text = para.text.strip()
        ptype = get_paragraph_type(text)
        paragraphs_info.append({
            'para': para,
            'text': text,
            'type': ptype
        })
    
    # 遍历段落，找出需要添加空行的位置
    for i in range(len(paragraphs_info)):
        current_type = paragraphs_info[i]['type']
        
        # 跳过空行
        if current_type == 'empty':
            continue
        
        # 查找下一个非空段落
        next_idx = i + 1
        while next_idx < len(paragraphs_info) and paragraphs_info[next_idx]['type'] == 'empty':
            next_idx += 1
        
        if next_idx >= len(paragraphs_info):
            break
        
        next_type = paragraphs_info[next_idx]['type']
        
        # 需要空一行的情况
        need_one_empty = (
            (current_type == 'paragraph' and next_type == 'section') or
            (current_type == 'article' and next_type == 'section') or
            (current_type == 'article' and next_type == 'article') or
            (current_type == 'chapter' and next_type == 'section') or
            (current_type == 'paragraph' and next_type == 'article') or
            (current_type == 'section' and next_type == 'article')
        )
        
        if need_one_empty:
            need_empty_after.append(i)
    
    # 从后向前添加空行，避免索引变化
    print(f"    需要添加 {len(need_empty_after)} 个空行")
    for idx in reversed(need_empty_after):
        target_p = paragraphs_info[idx]['para']._p
        new_p = doc._element.makeelement('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}p')
        target_p.addnext(new_p)
    
    # 第三步：统一设置所有空行的格式
    print("  第三步：统一设置空行格式...")
    for para in doc.paragraphs:
        text = para.text.strip()
        if not text:
            set_empty_line_format(para)
    
    print("  段落间距处理完成")
    return True


def iter_container_paragraphs(container):
    """遍历正文、表格单元格、页眉或页脚中的段落。"""
    yield from container.paragraphs
    for table in container.tables:
        for row in table.rows:
            for cell in row.cells:
                yield from iter_container_paragraphs(cell)


def normalize_paragraph_spacing(doc):
    """将全文段落（含表格、页眉页脚）的段前、段后间距设置为 0。"""
    paragraphs = list(iter_container_paragraphs(doc))
    for section in doc.sections:
        paragraphs.extend(iter_container_paragraphs(section.header))
        paragraphs.extend(iter_container_paragraphs(section.footer))

    seen = set()
    for para in paragraphs:
        element_id = id(para._p)
        if element_id in seen:
            continue
        seen.add(element_id)
        para.paragraph_format.space_before = Pt(0)
        para.paragraph_format.space_after = Pt(0)


# ==================== 主函数 ====================

def format_word_document(input_path, output_path=None, config_overrides=None):
    """
    格式化Word文档
    
    Args:
        input_path: 输入文件路径
        output_path: 输出文件路径（默认为input_path + '_formatted.docx'）
    
    Returns:
        output_path: 输出文件路径
    """
    if not os.path.exists(input_path):
        raise FileNotFoundError(f"输入文件不存在: {input_path}")
    
    if output_path is None:
        base, ext = os.path.splitext(input_path)
        output_path = f"{base}_formatted{ext}"
    
    print(f"正在加载文档: {input_path}")
    doc = Document(input_path)
    
    # 设置页面格式
    print("设置页面格式...")
    config = merge_format_config(config_overrides)
    page_config = config['page']
    page_width = float(page_config['width'])
    page_height = float(page_config['height'])
    if page_config.get('orientation') == 'landscape' and page_width < page_height:
        page_width, page_height = page_height, page_width
    elif page_config.get('orientation') == 'portrait' and page_width > page_height:
        page_width, page_height = page_height, page_width

    for section in doc.sections:
        section.page_width = Cm(page_width)
        section.page_height = Cm(page_height)
        section.top_margin = Cm(float(page_config['margin_top']))
        section.bottom_margin = Cm(float(page_config['margin_bottom']))
        section.left_margin = Cm(float(page_config['margin_left']))
        section.right_margin = Cm(float(page_config['margin_right']))
    
    # 处理每个段落
    print("格式化段落...")
    formatted_count = {
        'chapter': 0,
        'section': 0,
        'article': 0,
        'paragraph': 0,
    }
    
    for i, para in enumerate(doc.paragraphs):
        text = para.text.strip()
        if not text:
            continue
        
        # 根据规则格式化
        # 注意：必须先匹配4级正文(X.X.X.X 或 (X))，再匹配3级条标题(X.X.X)
        # 章标题：第X章、第 X 章、第一章等
        if re.match(r'^第\s*\d+\s*章', text) or re.match(r'^第[一二三四五六七八九十]+章', text):
            format_chapter_title(para, text, config['chapter_title'])
            formatted_count['chapter'] += 1
        
        # 节标题：第X节、第 X 节、第二节等
        elif re.match(r'^第\s*\d+\s*节', text) or re.match(r'^第[一二三四五六七八九十]+节', text):
            format_section_title(para, text, config['section_title'])
            formatted_count['section'] += 1
        
        # 4级款标题：X.X.X.X 格式 或 (X) 格式
        elif re.match(r'^\d+\.\d+\.\d+\.\d+', text) or re.match(r'^\(\d+\)', text):
            format_paragraph_title(para, text, config['paragraph_title'])
            formatted_count['paragraph'] += 1
        
        elif re.match(r'^\d+\.\d+\.\d+(?:\s+[^\d]|\s*$)', text):
            format_article_title(para, text, config['article_title'])
            formatted_count['article'] += 1
    
    # 处理段落间距规则
    process_spacing_rules(doc)
    normalize_paragraph_spacing(doc)
    
    # 保存文档
    print(f"保存文档: {output_path}")
    doc.save(output_path)
    
    # 输出统计
    print("\n" + "="*50)
    print("格式修改完成!")
    print("="*50)
    print(f"章标题: {formatted_count['chapter']} 个")
    print(f"节标题: {formatted_count['section']} 个")
    print(f"条标题: {formatted_count['article']} 个")
    print(f"款标题: {formatted_count['paragraph']} 个")
    print("="*50)
    
    return output_path


# ==================== 命令行入口 ====================

if __name__ == '__main__':
    if len(sys.argv) < 2:
        program_name = os.path.basename(sys.argv[0])
        print(f"用法: {program_name} <输入文件> [输出文件]")
        print(f"示例: {program_name} input.docx")
        print(f"示例: {program_name} input.docx output.docx")
        sys.exit(1)
    
    input_file = sys.argv[1]
    output_file = sys.argv[2] if len(sys.argv) > 2 else None
    
    try:
        result = format_word_document(input_file, output_file)
        print(f"\n输出文件: {result}")
    except Exception as e:
        print(f"错误: {e}")
        import traceback
        traceback.print_exc()
        sys.exit(1)
