import os
import sys
from pathlib import Path
import fitz  # PyMuPDF
from .file_detector import get_file_hash


def pdf_to_images(pdf_path, output_base_dir, dpi=200, fmt='jpeg'):
    """
    将PDF转换为图片（使用PyMuPDF）

    Args:
        pdf_path: PDF文件路径
        output_base_dir: 图片输出基础目录
        dpi: 分辨率（使用zoom参数控制）
        fmt: 图片格式 (jpeg)

    Returns:
        List[str]: 生成的图片文件路径列表
    """
    pdf_path = Path(pdf_path)
    output_base_dir = Path(output_base_dir)
    output_base_dir.mkdir(parents=True, exist_ok=True)

    # 获取PDF文件名（不含扩展名）
    # 形如 "1b21ea_2. Numbers and conversion"
    pdf_name = pdf_path.stem
    
    # 提取或生成6位hash作为文件夹名前缀
    if '_' in pdf_name:
        file_hash_prefix = pdf_name.split('_')[0]
        if len(file_hash_prefix) == 6:
            # 已经有6位hash，直接使用
            folder_hash = file_hash_prefix
            # 移除hash前缀，保留后面的部分
            name_without_hash = '_'.join(pdf_name.split('_')[1:])
        else:
            # 没有hash，生成6位hash
            folder_hash = get_file_hash(pdf_path, hash_length=6)
            name_without_hash = pdf_name
    else:
        # 没有hash，生成6位hash
        folder_hash = get_file_hash(pdf_path, hash_length=6)
        name_without_hash = pdf_name

    # 创建子文件夹：{6位hash}_{原文件名}/
    folder_name = f"{folder_hash}_{name_without_hash}"
    output_dir = output_base_dir / folder_name
    output_dir.mkdir(parents=True, exist_ok=True)

    image_paths = []

    try:
        print(f"开始转换PDF: {pdf_name} -> 图片")

        # 打开PDF文档
        doc = fitz.open(str(pdf_path))

        # 计算zoom参数（2.0相当于200 DPI）
        zoom = dpi / 100

        # 转换每一页
        for page_num in range(len(doc)):
            # 获取页面
            page = doc[page_num]

            # 创建渲染矩阵
            mat = fitz.Matrix(zoom, zoom)

            # 渲染页面为像素图
            pix = page.get_pixmap(matrix=mat)

            # 生成图片文件名：{6位hash}_Page{i:03d}.jpg
            image_filename = f"{folder_hash}_Page{page_num + 1:03d}.{fmt}"
            image_path = output_dir / image_filename

            # 保存图片
            if fmt.lower() == 'jpeg':
                # JPEG不需要alpha通道
                pix.save(str(image_path), "jpeg")
            elif fmt.lower() == 'png':
                pix.save(str(image_path), "png")

            image_paths.append(str(image_path))
            print(f"  生成图片: {image_filename}")

        # 关闭文档
        doc.close()

        print(f"PDF转换成功: {len(image_paths)} 张图片")
        return image_paths

    except Exception as e:
        print(f"PDF转图片失败: {pdf_path} | 错误: {e}", file=sys.stderr)
        return []


def is_pdf_file(file_path):
    """检查文件是否为PDF"""
    return Path(file_path).suffix.lower() == '.pdf'