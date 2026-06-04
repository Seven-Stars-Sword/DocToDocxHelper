# Doc2DocxHelper

一个基于 Python 的文档格式转换工具，支持将 `.doc` 格式的 Word 文档批量转换为 `.docx` 或 `.pdf` 格式。

## 功能特性

- ✅ 支持单个文件转换
- ✅ 支持批量文件夹转换
- ✅ 自动尝试 docx 格式，失败则转为 pdf
- ✅ 支持 Microsoft Word 和 WPS Office
- ✅ 交互式命令行界面
- ✅ 可直接运行打包后的可执行文件

## 环境要求

- **操作系统**: Windows
- **Python**: >= 3.13
- **办公软件**: Microsoft Word 或 WPS Office（必须安装其中一个）

## 依赖项

```toml
- pyinstaller >= 6.16.0    # 打包工具
- python-docx >= 1.2.0     # Word 文档处理
- pywin32 >= 311           # Windows COM 组件调用
```

## 安装说明

### 方式一：使用 uv（推荐）

1. **克隆项目后，运行初始化脚本**：
   ```bash
   python init.py
   ```
   
   该脚本会自动：
   - 检查并安装 uv 工具
   - 创建虚拟环境
   - 安装项目依赖

### 方式二：手动安装

1. **创建虚拟环境**：
   ```bash
   uv venv
   ```

2. **激活虚拟环境**：
   ```bash
   # Windows PowerShell
   .\.venv\Scripts\Activate.ps1
   
   # Windows CMD
   .venv\Scripts\activate.bat
   ```

3. **安装依赖**：
   ```bash
   uv pip install -r pyproject.toml
   ```

## 使用方法

### 方式一：直接运行主程序（交互式）

```bash
python main.py
```

按照提示输入：
- 待处理的文件或文件夹路径
- 输出文件夹路径（可选）
- 使用的办公软件（Word/KWPS，默认 Word）

### 方式二：命令行参数

#### 转换单个文件
```bash
python docx_parser.py <输入文件> [输出文件夹] [Word/KWPS]
```

示例：
```bash
# 转换单个 doc 文件
python docx_parser.py ./document.doc

# 指定输出文件夹
python docx_parser.py ./document.doc ./output

# 使用 WPS Office
python docx_parser.py ./document.doc ./output KWPS
```

#### 批量转换文件夹
```bash
python docx_parser.py <输入文件夹> [输出文件夹] [Word/KWPS]
```

示例：
```bash
# 转换整个文件夹
python docx_parser.py ./docs

# 指定输出文件夹
python docx_parser.py ./docs ./output

# 使用 WPS Office
python docx_parser.py ./docs ./output KWPS
```

### 方式三：运行打包后的可执行文件

1. **打包项目**（可选）：
   ```bash
   python installer.py
   ```
   
   或使用 PyInstaller 命令：
   ```bash
   pyinstaller --onedir --hidden-import=win32com.client --name DocxParser main.py
   ```

2. **运行可执行文件**：
   ```bash
   ./dist/DocxParser/DocxParser.exe
   ```

## 项目结构

```
Doc2DocxHelper/
├── main.py              # 主程序入口（交互式）
├── docx_parser.py       # 核心转换逻辑
├── init.py              # 项目初始化脚本
├── installer.py         # 打包脚本
├── pyproject.toml       # 项目配置文件
├── uv.lock              # 依赖锁定文件
└── DocxParser.spec      # PyInstaller 打包配置
```

## 核心功能说明

### 1. 单文件转换 (`single_file_parse`)
- 检查文件是否存在
- 验证文件格式
- 尝试转换为 docx，失败则转 pdf
- 转换成功后自动打开输出目录

### 2. 批量转换 (`batch_doc_parse`)
- 扫描文件夹中所有 .doc 文件
- 逐个转换并统计成功数量
- 转换完成后打开输出目录

### 3. 智能转换策略
- 优先转换为 docx 格式（FileFormat=16）
- 如果 docx 转换失败，自动尝试 pdf 格式（FileFormat=17）
- 跳过已存在的同名文件

## 常见问题

### Q: 提示找不到 Word 或 WPS？
A: 请确保已安装 Microsoft Office 或 WPS Office，并且已正确注册 COM 组件。

### Q: 转换失败怎么办？
A: 
1. 检查源文件是否损坏
2. 尝试使用不同的办公软件（Word/KWPS）
3. 查看错误信息，确认是否有权限问题

### Q: 如何切换使用的办公软件？
A: 在命令行参数的第三个位置指定 `Word` 或 `KWPS`，例如：
```bash
python docx_parser.py ./docs ./output KWPS
```

### Q: 虚拟环境无法激活？
A: 
- PowerShell 用户可能需要修改执行策略：`Set-ExecutionPolicy -ExecutionPolicy RemoteSigned -Scope CurrentUser`
- 或者使用 CMD 而不是 PowerShell

## 开发说明

### 添加新的文件格式支持
修改 `docx_parser.py` 中的 `docx_parse` 函数，调整 `FileFormat` 参数：
- 16 = docx
- 17 = pdf
- 其他格式参考 Word SaveAs 常量

### 修改打包配置
编辑 `DocxParser.spec` 文件，可以自定义：
- 打包名称
- 包含的模块
- 排除的文件

## 版本历史

- **v0.1.0** - 初始版本
  - 支持 doc 到 docx/pdf 转换
  - 支持单文件和批量转换
  - 支持 Word 和 WPS Office

## 许可证

本项目仅供学习和内部使用。

## 技术支持

如遇到问题，请检查：
1. Python 版本是否为 3.13+
2. 是否已安装所需的办公软件
3. 虚拟环境是否正确激活
4. 错误日志信息
