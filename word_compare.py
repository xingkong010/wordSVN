"""
WordVCS - Word 原生差异对比模块
调用 Microsoft Word COM 接口 CompareDocuments，实现全格式精准对比。
"""

import os
import pythoncom
import win32com.client
import config


def _ensure_word_quit(word_app):
    """确保 Word 进程被正确关闭"""
    try:
        word_app.Quit()
    except Exception:
        pass


def compare_documents(base_path, current_path, output_path=None):
    """
    调用 Word COM CompareDocuments 进行全格式对比。

    Args:
        base_path: 基线文件路径
        current_path: 当前文件路径
        output_path: 差异结果输出路径（可选，默认 diff_temp/diff_result.docx）

    Returns:
        str: 差异结果文件的绝对路径，失败返回空字符串
    """
    if not output_path:
        output_path = config.DIFF_OUTPUT_FILE

    # 确保输出目录存在
    os.makedirs(os.path.dirname(output_path), exist_ok=True)

    word_app = None
    try:
        pythoncom.CoInitialize()
        word_app = win32com.client.Dispatch("Word.Application")
        word_app.Visible = False
        word_app.DisplayAlerts = False

        # 打开两个文档
        doc_base = word_app.Documents.Open(base_path)
        doc_curr = word_app.Documents.Open(current_path)

        # 调用 Word 官方对比方法
        # CompareDocuments 返回一个 Document 对象（修订模式）
        doc_result = word_app.CompareDocuments(doc_base, doc_curr)

        # 保存差异结果
        abs_output = os.path.abspath(output_path)
        doc_result.SaveAs(abs_output)

        # 关闭文档
        doc_result.Close(SaveChanges=0)
        doc_curr.Close(SaveChanges=0)
        doc_base.Close(SaveChanges=0)

        _ensure_word_quit(word_app)
        pythoncom.CoUninitialize()

        return abs_output

    except Exception as e:
        print(f"[WordCompare] 对比失败: {e}")
        if word_app:
            try:
                _ensure_word_quit(word_app)
            except Exception:
                pass
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass
        return ""


def open_diff_in_word(file_path):
    """
    用 Word 打开差异结果文件供用户查看。

    Args:
        file_path: 要打开的文件路径

    Returns:
        bool: 是否成功打开
    """
    word_app = None
    try:
        pythoncom.CoInitialize()
        word_app = win32com.client.Dispatch("Word.Application")
        word_app.Visible = True
        word_app.DisplayAlerts = True

        abs_path = os.path.abspath(file_path)
        word_app.Documents.Open(abs_path)

        # 不关闭 Word，让用户查看
        return True

    except Exception as e:
        print(f"[WordCompare] 打开文档失败: {e}")
        if word_app:
            try:
                _ensure_word_quit(word_app)
            except Exception:
                pass
        return False
