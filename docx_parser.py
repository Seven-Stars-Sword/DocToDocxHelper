# doc_to_docx_converter.py
import datetime
import os
import sys
from pathlib import Path
from typing import Literal
import win32com.client as win32

def docx_parse(doc_file, output_path, file_format: Literal[16,17], comtype: Literal['Word', 'KWPS'] = 'Word'):
    """
    转换单个文档，尝试docx/pdf格式

    Args:
        doc_file: 要转换的源文件
        output_path: 输出目录路径
        file_format: 16表示docx格式, 17表示pdf
        comtype: 'Word','KWPS'

    Returns:
        bool: 转换是否成功
    """
    word = None
    doc = None
    try:
        # 'KWPS.Application' for WPS
        # 'Word.Application' for Office
        word = win32.gencache.EnsureDispatch(f'{comtype}.Application')
        word.Visible = False

        # 构造docx输出文件路径
        docx_filename = doc_file.stem + (".pdf" if file_format == 17 else ".docx")
        docx_path = output_path / docx_filename

        # 检查文件是否已存在
        if docx_path.exists():
            print(f"已存在同名文件: {docx_filename}")
            return True

        # 打开.doc文件并保存为docx/pdf格式
        doc = word.Documents.Open(str(doc_file))
        doc.SaveAs2(str(docx_path), FileFormat=file_format)  # 16表示docx格式, 17表示pdf

        print(f"已转换: {doc_file.name} -> {docx_filename}")
        return True

    except Exception as e:
        print(f"转换为{"DOC" if file_format == 16 else "PDF"}失败 '{doc_file.name}': {str(e)}")
        return False
    finally:
        if doc:
            doc.Close()
        if word:
            word.Quit()


def single_file_parse(input_file, output_folder=None, comtype: Literal['Word', 'KWPS'] = 'Word'):
    """
    转换单个文件

    Args:
        input_file (str): 输入的.doc 文件路径
        output_folder (str, optional): 输出文件夹路径，默认为输入文件同目录
        comtype (Literal['Word','KWPS'], optional): 使用的 COM 组件类型，默认为'Word'
    """
    try:
        input_path = Path(input_file)

        if not input_path.exists():
            print(f"错误：输入文件 '{input_file}' 不存在")
            return

        if input_path.suffix.lower() != '.doc':
            print(f"错误：输入文件 '{input_file}' 不是.doc 文件")
            return

        # 设置输出文件夹
        if output_folder:
            output_path = Path(output_folder)
        else:
            output_path = input_path.parent.joinpath("temp")

        if not output_path.exists():
            output_path.mkdir(parents=True, exist_ok=True)

        print(f"开始转换文件：{input_file}")

        # 尝试转换为 docx，失败则转换为 pdf
        if docx_parse(input_path, output_path, 16):
            print(f"文件转换成功：{input_file}")
            os.startfile(output_path)
        elif docx_parse(input_path, output_path, 17):
            print(f"文件转换成功：{input_file}")
            os.startfile(output_path)
        else:
            print(f"文件转换失败：{input_file}")
    except Exception as e:
        print(f"错误：转换单文件时发生异常 - {str(e)}")


def batch_doc_parse(input_folder, output_folder=None, comtype: Literal['Word', 'KWPS'] = 'Word'):
    """
    将指定文件夹中的所有.doc 文件转换为.docx 格式

    Args:
        input_folder (str): 包含.doc 文件的输入文件夹路径
        output_folder (str, optional): 输出.docx 文件的文件夹路径，默认为输入文件夹
        comtype (Literal['Word','KWPS'], optional): 使用的 COM 组件类型，默认为'Word'
    """
    try:
        # 确保输入文件夹存在
        input_path = Path(input_folder)
        if not input_path.exists():
            print(f"错误：输入文件夹 '{input_folder}' 不存在")
            return

        # 设置输出文件夹
        output_path = ""
        if output_folder:
            output_path = Path(output_folder)
        else:
            output_path = input_path.joinpath("temp")
        if not output_path.exists():
            output_path.mkdir(parents=True, exist_ok=True)

        # 查找所有.doc 文件
        doc_files = list(input_path.glob("*.doc"))

        if not doc_files:
            print(f"在 '{input_folder}' 中未找到.doc 文件，无需转换文件！！！")
            return

        print(f"找到 {len(doc_files)} 个.doc 文件，开始转换...")

        # 统计转换成功的文件数量
        converted_count = 0

        # 单次循环处理所有文件
        for doc_file in doc_files:
            try:
                if docx_parse(doc_file, output_path, 16, comtype):
                    converted_count += 1
                elif docx_parse(doc_file, output_path, 17, comtype):
                    converted_count += 1
            except Exception as e:
                print(f"处理文件失败 '{doc_file.name}': {str(e)}")
        
        print(f"\n转换完成！成功转换 {converted_count}/{len(doc_files)} 个文件")

        # 打开输出文件夹
        os.startfile(output_path)
    except Exception as e:
        print(f"错误：批量转换文档时发生异常 - {str(e)}")

def start_docx_parser(input_path, output_folder=None, comtype: Literal['Word', 'KWPS'] = 'Word'):
    try:
        # 判断输入是文件还是文件夹
        if Path(input_path).is_file():
            single_file_parse(input_path, output_folder, comtype)
        else:
            batch_doc_parse(input_path, output_folder, comtype)
    except Exception as e:
        print(f"错误：启动文档转换器时发生异常 - {str(e)}")

def main():
    """
    主函数，处理命令行参数
    """
    if len(sys.argv) < 2:
        print("用法:")
        print("  文件转换：python docx_parser.py <输入文件> [输出文件夹] [Word/KWPS]")
        print("  文件夹转换：python docx_parser.py <输入文件夹> [输出文件夹] [Word/KWPS]")
        print("示例：python docx_parser.py ./document.doc")
        print("示例：python docx_parser.py ./docs")
        print("示例：python docx_parser.py ./docs ./output KWPS")
        return

    input_path = sys.argv[1]
    output_folder = sys.argv[2] if len(sys.argv) > 2 else None
    comtype: Literal['Word', 'KWPS'] = sys.argv[3] if len(sys.argv) > 3 else 'Word'
    start_docx_parser(input_path, output_folder, comtype)


if __name__ == "__main__":
    main()
