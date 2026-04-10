# Excel Merge To Sheets

把一个文件夹里的多个 Excel 文件合并到一个结果文件中。

## 功能

- 每个 Excel 文件默认取第一个工作表
- 合并到同一个 `.xlsx` 文件
- 每个输出 `sheet` 名使用对应 Excel 文件名
- 自动处理非法字符和重名
- 显示处理进度
- 跳过出错文件并继续处理剩余文件
- 合并完成后自动生成日志和失败清单

## 支持格式

- `.xlsx`
- `.xlsm`
- `.xltx`
- `.xltm`

说明：`.xls` 老格式不在 `openpyxl` 支持范围内，如需处理，建议先另存为 `.xlsx`。

## 直接运行脚本

先安装依赖：

```powershell
pip install -r requirements.txt
```

再运行：

```powershell
python excel_merge_to_sheets.py
```

## 打包成 exe

方式一：双击 `build_exe.bat`

方式二：命令行执行：

```powershell
python -m pip install -r requirements.txt
python -m PyInstaller --noconfirm --onefile --windowed --name ExcelMergeToSheets excel_merge_to_sheets.py
```

打包完成后，生成文件在：

```text
dist\ExcelMergeToSheets.exe
```

## 使用方法

1. 运行脚本或 exe
2. 选择存放多个 Excel 文件的文件夹
3. 选择输出文件保存位置
4. 程序显示处理进度
5. 合并完成后查看结果文件和日志文件

## 输出说明

- 合并结果文件：你选择保存的 `.xlsx`
- 日志文件：和结果文件同目录，文件名形如 `合并结果_log.txt`

日志会包含：

- 总文件数
- 成功数量
- 失败数量
- 成功文件清单
- 失败文件清单及错误原因

## 注意

- 默认只取每个 Excel 的第一个工作表
- 36 个文件完全可以处理，通常没有问题
- 当前实现会尽量保留单元格值、公式、字体、颜色、边框、对齐方式、数字格式、批注、合并单元格、行高、列宽、冻结窗格、筛选和部分页面设置
- 图片、图表、条件格式、数据透视表等复杂对象暂不复制
