import os
import win32com.client
from win32com.client import CDispatch
from pathlib import Path

PPT_APP_INSTANCE: CDispatch = None
WORD_APP_INSTANCE: CDispatch = None

def ppt_to_pdf(input_path, output_path):
    global PPT_APP_INSTANCE

    # 确保使用绝对路径
    input_path = os.path.abspath(input_path)
    output_path = os.path.abspath(output_path)

    # 确保输出目录存在
    os.makedirs(os.path.dirname(output_path), exist_ok=True)

    ppt_app = None
    try:
        # 创建或复用PowerPoint应用实例
        if PPT_APP_INSTANCE is None:
            ppt_app = win32com.client.Dispatch("PowerPoint.Application")
        else:
            ppt_app = PPT_APP_INSTANCE

        # 打开演示文稿，使用完整路径和ReadOnly参数
        deck = ppt_app.Presentations.Open(os.path.normpath(input_path), WithWindow=False)

        # 保存为PDF
        deck.SaveAs(os.path.normpath(output_path), 32)  # 32表示PDF格式
        deck.Close()

        return output_path

    except Exception as e:
        print(f"转换失败: {input_path} | 错误: {e}")
        return None
    finally:
        # 不在finally中Quit，复用实例
        if ppt_app and PPT_APP_INSTANCE is None:
            PPT_APP_INSTANCE = ppt_app


def word_to_pdf(input_path, output_path):
    global WORD_APP_INSTANCE

    # 确保使用绝对路径
    input_path = os.path.abspath(input_path)
    output_path = os.path.abspath(output_path)

    # 确保输出目录存在
    os.makedirs(os.path.dirname(output_path), exist_ok=True)

    word_app = None
    try:
        # 创建或复用Word应用实例
        if WORD_APP_INSTANCE is None:
            word_app = win32com.client.Dispatch("Word.Application")
        else:
            word_app = WORD_APP_INSTANCE

        # 打开文档，使用完整路径
        doc = word_app.Documents.Open(os.path.normpath(input_path))

        # 保存为PDF
        doc.SaveAs2(os.path.normpath(output_path), FileFormat=17)  # 17表示PDF格式
        doc.Close()

        return output_path

    except Exception as e:
        print(f"转换失败: {input_path} | 错误: {e}")
        return None
    finally:
        # 不在finally中Quit，复用实例
        if word_app and WORD_APP_INSTANCE is None:
            WORD_APP_INSTANCE = word_app


def cleanup():
    """清理Office应用实例"""
    global PPT_APP_INSTANCE, WORD_APP_INSTANCE

    if PPT_APP_INSTANCE:
        try:
            PPT_APP_INSTANCE.Quit()
        except:
            pass
        PPT_APP_INSTANCE = None

    if WORD_APP_INSTANCE:
        try:
            WORD_APP_INSTANCE.Quit()
        except:
            pass
        WORD_APP_INSTANCE = None