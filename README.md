# 账单提取工具

这是一个使用 Python 编写的桌面工具，用于从 CSV 或 Excel 账单文件中按条件提取数据，并导出为 Excel。

P.S. 本工程由codex辅助生成

## 功能说明

- 支持选择账单文件：`.csv`、`.xlsx`、`.xls`
- 默认将第一行读取为表头
- 支持添加多个筛选条件，可来自相同列或不同列
- 每个筛选条件都可设置为“包含”或“排除”
- 选择列名后，可预览该列所有可用项目，并可直接填入匹配内容
- 支持选择多个需要导出的列
- 支持保存和加载配置文件，便于复用筛选与导出设置
- 将提取结果导出为 Excel 文件到 `output` 目录

## 使用方法

```powershell
pip install -r requirements.txt
python app.py
```

## 操作流程

1. 打开程序后，点击“浏览”选择账单文件。
2. 程序读取文件后，会自动加载第一行表头到下拉框。
3. 在筛选条件区域中选择列名后，程序会预览该列所有可用项目（去重显示）。
4. 可双击预览项目，或选中后点击“填入匹配内容”，快速带入匹配值。
5. 选择匹配方式（“包含”或“排除”），然后点击“添加条件”。
6. 可重复添加多个条件；也可删除单个条件或清空全部条件。
7. 在导出列区域中多选需要导出的列，默认会全选。
8. 如有需要，可修改导出的 Excel 文件名。
9. 点击顶部的“保存配置”可将当前筛选条件、导出列和导出文件名保存到 `config` 目录中的 JSON 配置文件。
10. 点击顶部的“加载配置”可恢复之前保存的配置。
11. 点击“提取并导出”，结果会保存到 `output` 文件夹。

## 规则说明

- 当前每个筛选条件的匹配方式为精确匹配。
- 同一列中的“包含”条件按“或”处理。
- 不同列之间的“包含”条件按“且”处理，也就是取交集。
- 所有“排除”条件按“或”处理，只要命中任意一个排除条件就会被剔除。
- 如果只设置“排除”条件，程序会先保留全部数据，再排除命中的行。
- 配置文件默认保存在 `config` 文件夹下，格式为 JSON。
- 如果导出文件名未以 `.xlsx` 结尾，程序会自动补全该扩展名。

## Windows 打包

这个项目已经准备好了 Windows 便携式打包文件：

- [bill_extraction_app.spec](f:/General_reference_collective_system_ENGrequire/P/AIagent_autowork/autokeepingaccounts/bill_extraction_app.spec)
- [build_windows.bat](f:/General_reference_collective_system_ENGrequire/P/AIagent_autowork/autokeepingaccounts/build_windows.bat)

打包前需要先安装 `PyInstaller`：

```powershell
conda install pyinstaller
```

或：

```powershell
pip install pyinstaller
```

然后在项目目录执行：

```powershell
build_windows.bat
```

打包完成后，可执行文件位于：

```text
dist\bill_extraction_app\bill_extraction_app.exe
```

## 便携式运行说明

- 打包后的程序会默认使用可执行文件所在目录下的 `config` 和 `output` 文件夹。
- 这意味着你可以直接复制整个 `dist\bill_extraction_app` 文件夹到任意 Windows 电脑上运行。
- 只要同目录下保留生成的文件夹结构，它就是即插即用的。
