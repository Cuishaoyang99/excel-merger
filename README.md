# Excel 合并工具 (excel-merger)

基于 Tkinter 的多 Excel 文件合并小工具：按行追加、列对齐、可选跳过表头，支持快速写出。

**网页介绍：** https://cuishaoyang.com/excel-merger  
**本仓库：** https://github.com/Cuishaoyang99/excel-merger

## 功能

- 合并多个 `.xlsx` / `.xls`
- 行追加、列对齐、跳过表头等选项
- 图形界面，一键选择文件与输出路径

## 技术栈

- Python 3.8+
- Tkinter
- pandas / openpyxl / xlsxwriter / xlrd
- PyInstaller（可选打包）

## 快速开始

```bash
pip install -r requirements.txt
python excel_merge_tool_v242.py
```

打包可参考 `build_exe.bat` / `一键打包.bat`。

## 免责声明

开源学习用途，合并前请自行备份重要表格。
