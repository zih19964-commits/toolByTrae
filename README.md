# 万能格式转换工具

一个基于 Python + Tkinter 的本地格式转换工具，提供图形界面，支持图片、文档和 PDF 的常见转换流程。项目适合在 Windows 桌面环境下直接运行，也可以作为个人文件转换工具继续扩展。

## 功能特性

- 图片转换：支持常见图片转 PDF、JPG、PNG。
- 文档转换：支持 DOCX、HTML、Markdown、TXT、RTF、ODT、EPUB 与 PDF、DOCX、HTML、Markdown、TXT、EPUB、RTF、ODT 等格式互转。
- PDF 转换：支持 PDF 转 DOCX 或 TXT，可使用 LibreOffice、pdf2docx、PyMuPDF 等方式。
- 批量处理：可一次选择多个文件进行转换。
- 输出模式：支持直接输出到目标文件夹，也支持转换后再选择保存位置。
- Markdown/TXT 转 DOCX 模板：内置 `reference.docx` 参考模板，可控制中英文字体和页脚页码。
- 本地配置：自动保存常用路径、输出模式、LibreOffice 路径等设置。

## 环境要求

- Windows 10/11
- Python 3.10 或更高版本
- 可选依赖：
  - Pandoc：用于文档格式转换，尤其是 Markdown、DOCX、HTML、RTF、ODT、EPUB 等格式。
  - LibreOffice：用于部分文档/PDF 转换流程。

Python 依赖见 `requirements.txt`：

```txt
Pillow>=10.0.0
pypandoc>=1.11
pdf2docx>=0.5.6
PyMuPDF>=1.23.0
```

## 安装

克隆仓库后，在项目目录中创建虚拟环境并安装依赖：

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -r requirements.txt
```

如果需要完整文档转换能力，请另外安装 Pandoc 和 LibreOffice：

- Pandoc：https://pandoc.org/installing.html
- LibreOffice：https://www.libreoffice.org/download/download-libreoffice/

## 运行

```powershell
python integrated_converter.py
```

启动后在界面中选择转换类型、输入文件、输出目录和目标格式，然后点击开始转换。

## 使用说明

### 图片转换

选择图片转换模式后，可以导入图片文件，并转换为 PDF、JPG 或 PNG。

### 文档转换

文档转换依赖 Pandoc。选择文档文件后，在目标格式中选择 PDF、DOCX、HTML、Markdown、TXT、EPUB、RTF 或 ODT。

当 Markdown、Markdown 扩展名文件或 TXT 转换为 DOCX 时，程序会使用 `reference.docx` 作为 Pandoc 的 `--reference-doc` 模板。默认模板使用：

- 西文字体：Times New Roman
- 中文字体：SimSun
- 页脚：动态页码

如果 `reference.docx` 不存在，程序会自动生成一个默认模板。也可以在设置中指定自定义 DOCX 模板路径。

### PDF 转换

PDF 转换支持输出 DOCX 或 TXT。可用方式取决于本机环境：

- LibreOffice：适合可由 LibreOffice 处理的 PDF/文档转换。
- pdf2docx：用于 PDF 转 DOCX。
- PyMuPDF：用于 PDF 文本提取。

如果界面提示缺少依赖，请安装对应工具或 Python 包后重试。

## 项目结构

```text
.
├── integrated_converter.py   # 主程序入口和界面/转换逻辑
├── requirements.txt          # Python 依赖
├── test_new_features.py      # 功能验证脚本
├── reference.docx            # Pandoc DOCX 参考模板
├── config.json               # 本地运行配置
└── converter.log             # 转换日志
```

其中 `config.json`、`converter.log`、`reference.docx` 等文件偏向本地运行状态或模板文件，可根据仓库发布需要决定是否提交。

## 测试

可以运行现有验证脚本：

```powershell
python test_new_features.py
```

该脚本会检查模块导入、配置版本、文件名生成、临时目录清理、图片转换、设置窗口、输出窗口以及 `reference.docx` 模板结构等内容。

## 常见问题

### 运行时提示找不到 Pandoc

请先安装 Pandoc，并确认 `pandoc` 命令可以在终端中正常执行。部分情况下也可以通过 `pypandoc` 下载或配置 Pandoc。

### PDF 转 DOCX 失败

请确认已经安装 `pdf2docx`，或安装 LibreOffice 后在设置中指定 `soffice.exe` 路径。

### Markdown 转 DOCX 字体不符合预期

检查设置中的 `reference.docx` 路径。程序默认使用项目目录下的 `reference.docx`，也可以手动生成默认模板或指定自定义模板。

## 许可证

当前仓库未声明许可证。如需开源发布，请在远程仓库中补充合适的 LICENSE 文件。
