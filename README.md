# 📊 Excel 合并工具
一款无需安装 Microsoft Office 的 Excel 文件合并工具，支持多种格式（XLSX/XLS/ODS/CSV/XML），提供简洁易用的图形界面。
## ✨ 功能特性
- 📁 **多格式支持**：合并 XLSX、XLS、ODS、CSV、XML 文件
- 🚀 **灵活合并**：
  - 保留各文件的工作表结构
  - 合并所有数据到单个工作表
  - 支持指定范围（如 `Sheet1!A1:D100`）
- 💻 **无需 Office**：完全独立运行，不依赖 Microsoft Excel
- 🎨 **现代界面**：清爽简洁的图形界面，操作简单直观
## 📥 安装使用
### 方法一：下载打包好的 exe
从 [Releases](https://github.com/yourusername/excel-merger/releases) 下载最新版本
### 方法二：自行打包
```bash
# 安装依赖
pip install -r requirements.txt
# 打包为 exe
scripts/build_light.bat
```
### 方法三：直接运行 Python
```bash
# 安装依赖
pip install openpyxl xlrd xlwt odfpy
# 运行 GUI
python excel_merger/gui.py
# 或使用命令行
python excel_merger/cli.py file1.xlsx file2.xlsx -o merged.xlsx
```
## 🖼️ 界面预览
![界面预览](screenshots/main.png)
## 📝 使用说明
1. **添加文件**：点击"➕ 添加文件"按钮，选择要合并的 Excel 文件
2. **配置选项**：
   - 选择输出格式（XLSX/XLS/ODS/CSV/XML）
   - 选择合并模式（保留工作表 / 合并为单表）
   - 可选：设置范围（如 `A1:D100` 或 `Sheet1!A1:D100`）
3. **开始合并**：点击"🚀 开始合并"按钮
## ⚠️ 已知限制
- **超快模式**：当前版本暂未启用性能优化，计划在未来版本实现
- **样式保留**：当前版本合并时会保留基础数据，但复杂样式（如条件格式、图表）可能无法完全保留
## 🛠️ 技术栈
- **Python 3.12+**
- **Tkinter**：图形界面
- **openpyxl**：XLSX 文件处理
- **xlrd/xlwt**：XLS 文件处理
- **odfpy**：ODS 文件处理
## 📦 依赖列表
见 `requirements.txt`
## 🤝 贡献
欢迎提交 Issue 和 Pull Request！
## 📄 许可证
MIT License