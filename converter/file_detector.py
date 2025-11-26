import os
import shutil
from pathlib import Path
from .office2pdf import ppt_to_pdf, word_to_pdf, cleanup


def get_file_type(file_path):
    """
    检测文件类型

    Returns:
        str: 'pdf', 'ppt', 'doc' or 'unknown'
    """
    ext = Path(file_path).suffix.lower()

    # PDF文件
    if ext == '.pdf':
        return 'pdf'

    # PowerPoint文件
    elif ext in ['.ppt', '.pptx']:
        return 'ppt'

    # Word文件
    elif ext in ['.doc', '.docx']:
        return 'doc'

    # 不支持的文件类型
    else:
        return 'unknown'


import hashlib


def get_file_hash(file_path, hash_length=6):
    """获取文件的hash值"""
    hasher = hashlib.md5()
    # 使用文件路径生成hash（包含完整路径确保唯一性）
    hasher.update(str(Path(file_path).absolute()).encode('utf-8'))
    return hasher.hexdigest()[:hash_length]


def copy_pdf_to_converted(pdf_path, pdf_output_dir):
    """
    将PDF文件复制到converted/pdf目录

    Args:
        pdf_path: 原PDF文件路径
        pdf_output_dir: PDF输出目录

    Returns:
        str: 复制后的PDF文件路径，失败返回None
    """
    pdf_output_dir = Path(pdf_output_dir)
    pdf_output_dir.mkdir(parents=True, exist_ok=True)

    try:
        # 生成hash值
        file_hash = get_file_hash(pdf_path)
        original_name = Path(pdf_path).stem

        # 生成目标文件路径：hash_原文件名.pdf
        pdf_filename = f"{file_hash}_{original_name}.pdf"
        dest_path = pdf_output_dir / pdf_filename

        # 如果文件已存在，直接返回路径
        if dest_path.exists():
            return str(dest_path)

        # 复制文件
        shutil.copy2(pdf_path, dest_path)
        return str(dest_path)

    except Exception as e:
        print(f"复制PDF失败: {pdf_path} | 错误: {e}")
        return None


def convert_office_to_pdf(office_path, pdf_output_dir):
    """
    将Office文件转换为PDF

    Args:
        office_path: Office文件路径
        pdf_output_dir: PDF输出目录

    Returns:
        str: 生成的PDF文件路径，失败返回None
    """
    pdf_output_dir = Path(pdf_output_dir)
    pdf_output_dir.mkdir(parents=True, exist_ok=True)

    try:
        # 生成hash值和原文件名
        file_hash = get_file_hash(office_path)
        original_name = Path(office_path).stem

        # 生成输出PDF文件名：hash_原文件名.pdf
        pdf_filename = f"{file_hash}_{original_name}.pdf"
        pdf_path = pdf_output_dir / pdf_filename

        # 如果文件已存在，直接返回路径
        if pdf_path.exists():
            return str(pdf_path)

        pdf_path = str(pdf_path)

        # 根据文件类型调用相应的转换函数
        file_type = get_file_type(office_path)

        if file_type == 'ppt':
            ppt_to_pdf(office_path, pdf_path)
        elif file_type == 'doc':
            word_to_pdf(office_path, pdf_path)
        else:
            return None

        # 检查转换是否成功
        if os.path.exists(pdf_path):
            return pdf_path
        else:
            return None

    except Exception as e:
        print(f"转换Office文件失败: {office_path} | 错误: {e}")
        return None