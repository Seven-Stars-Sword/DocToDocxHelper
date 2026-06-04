from docx_parser import start_docx_parser

def main():
    try:
        print("Welcome to doc2docx helper!")
        input_folder = input("请输入待处理文件/文件夹：")
        output_folder = input("请输入输出文件夹：")
        comtype = input("请输入使用的办公软件（Word/KWPS），默认 Word：") or "Word"
        start_docx_parser(input_folder, output_folder, comtype)
        input("按任意键退出...")
    except Exception as e:
        print(f"错误：程序运行过程中发生异常 - {str(e)}")
        input("按任意键退出...")

if __name__ == "__main__":
    main()
