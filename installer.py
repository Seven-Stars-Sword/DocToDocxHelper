import os

if __name__ == "__main__":
    os.system("pyinstaller --onedir --hidden-import=win32com.client --name DocxParser main.py")
