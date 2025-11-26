"""
Converter模块 - 用于文档转换

该模块提供将各种文档格式（PDF、Word、PowerPoint等）转换为图片的功能。
"""

from .file_detector import get_file_type, copy_pdf_to_converted, convert_office_to_pdf, cleanup
from .pdf2image import pdf_to_images

__all__ = [
    'get_file_type',
    'copy_pdf_to_converted',
    'convert_office_to_pdf',
    'pdf_to_images',
    'cleanup'
]

__version__ = '1.0.0'