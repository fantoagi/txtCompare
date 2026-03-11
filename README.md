# txtCompare

批量对比两个目录下同名 txt 文件的可视化工具。支持归一化对比（忽略换行、标点）、字符级差异高亮、差异导出到 Excel。

## 功能特点

- **目录级批量对比**：选择两个目录，自动比对所有同名 `.txt` 文件
- **归一化对比**：忽略换行、中英文标点，解决换行不一致导致无法直观看出差异
- **字符级 diff**：颗粒度细，精确高亮差异位置

- **GUI 界面**：
  - 左右分块布局，目录选择、文件列表、内容对比均左右对照
  - 文件列表同名对齐，有差异高亮（黄色）
  - 双击文件查看内容对比

- **批量导出**：将有差异文件的差异片段导出到 Excel，含文件路径、差异类型、差异所在短语

## 运行方式

```bash
# 安装依赖
pip install -r requirements.txt

# 运行
python txt_compare.py

# 命令行传入目录（可选）
python txt_compare.py 目录A 目录B
```

## 打包为 Windows 可执行文件

```bash
# 双击运行 build.bat，或手动执行：
python -m pip install pyinstaller openpyxl
python -m PyInstaller --noconfirm --onefile --windowed --name txt_compare --hidden-import openpyxl txt_compare.py
```

生成的 exe 位于 `dist/txt_compare.exe`，无需安装 Python 即可运行。

## 依赖

- Python 3.8+
- openpyxl（用于 Excel 导出）

## License

MIT
