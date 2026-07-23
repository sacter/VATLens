# VATLens — PDF 增值税申报表信息提取工具

从 PDF 格式的增值税及附加税费申报表中自动提取关键数据，生成结构化的 Excel 报表。

## 功能

- **主表数据提取**：销售额、销项税额、进项税额、简易计税、附加税费等字段（本月数 / 本年累计）
- **附列资料（一）提取**：一般计税 + 简易计税模块，按税目列式输出（专用发票 / 其他发票 / 未开具发票 × 销售额 / 销项税额）
- **附列资料（二）提取**：认证相符专票税额、旅客运输服务扣税凭证税额
- **多税期合并**：按税款所属时间排序，同税期数据自动合并
- **GUI 界面**：文件选择、页码范围指定、进度显示、一键打开 Excel
- **美化 Excel 输出**：合并表头、税目配色区分、数值千分位格式

## 支持的 PDF 格式

兼容多种年份的增值税申报表变体：

| 表单版本 | 主表标题 | 附加税费 | 日期格式 | 附列资料标题 |
|---------|----------|---------|---------|------------|
| 2025 新版 | 增值税**及附加税费**申报表 | ✅ 含 | 中文 `2025年11月1日` | 附列资料（一）/（二） |
| 2024 过渡版 | 增值税**及附加税费**申报表 | ✅ 含 | ISO `2024-07-01` | 附列资料（一）/（二） |
| 2021 旧版 | 增值税纳税申报表 | ❌ 不含 | ISO `2021-06-01` | 附列资料（一）/（**表二**） |

## 环境要求

- Python 3.9+
- Windows / macOS / Linux

## 安装依赖

```bash
# 创建虚拟环境（推荐）
python -m venv venv

# 激活虚拟环境
# Windows:
venv\Scripts\activate
# macOS / Linux:
source venv/bin/activate

# 安装依赖
pip install -r requirements.txt
```

或直接安装：

```bash
pip install pdfplumber openpyxl
```

## 本地运行

```bash
python main.py
```

### 使用步骤

1. 点击 **添加文件** 选择 PDF 申报表文件（支持多选）
2. （可选）指定 **页码范围**，如 `1-3` 只处理前三页，留空则处理全部
3. 选择 **输出 Excel 文件** 路径，留空则自动保存到第一个 PDF 所在目录
4. 点击 **开始提取**，等待处理完成
5. 点击 **打开 Excel** 查看结果

### 命令行调试

```bash
# 查看 PDF 原始文本内容
python debug_pdf.py

# 调试附列资料（一）表格解析
python debug_schedule1.py
```

## 项目结构

```
VATLens/
├── main.py             # GUI 主程序（Tkinter）
├── extractor.py        # PDF 解析与数据提取核心模块
├── excel_writer.py     # Excel 输出模块（openpyxl）
├── build.bat           # Windows 一键打包脚本
├── requirements.txt    # Python 依赖
├── debug_pdf.py        # PDF 文本内容调试脚本
├── debug_schedule1.py  # 附列资料（一）表格调试脚本
└── README.md
```

## 打包为可执行文件

### Windows（一键打包）

双击运行 `build.bat`，或命令行执行：

```cmd
build.bat
```

生成的 `VATLens.exe` 位于 `dist/` 目录，可直接分发给未安装 Python 的用户使用。

### macOS / Linux

```bash
# 安装 PyInstaller
pip install pyinstaller

# 打包（单文件 GUI 应用）
pyinstaller --onefile --windowed --name=VATLens --noconfirm main.py

# 输出文件: dist/VATLens（macOS）/ dist/VATLens（Linux）
```

> **注意**：macOS 打包需添加 `--windowed` 参数以隐藏终端窗口；若需调试打包问题，去掉 `--windowed` 从终端启动查看日志。

### 打包常用选项

| 参数 | 说明 |
|------|------|
| `--onefile` | 打包为单个可执行文件 |
| `--windowed` | 不显示终端窗口（GUI 应用） |
| `--name=NAME` | 指定输出文件名 |
| `--icon=icon.ico` | 添加应用图标（Windows `.ico` / macOS `.icns`） |
| `--add-data` | 打包额外数据文件 |
| `--noconfirm` | 覆盖已有输出目录不询问 |

## 依赖说明

| 包 | 用途 |
|----|------|
| [pdfplumber](https://github.com/jsvine/pdfplumber) | PDF 文本和表格提取 |
| [openpyxl](https://openpyxl.readthedocs.io/) | Excel 文件读写及样式 |
| [pyinstaller](https://pyinstaller.org/) | 打包为独立可执行文件（仅打包时需要） |
