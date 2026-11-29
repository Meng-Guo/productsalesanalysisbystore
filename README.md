# 商品销售报告生成器

Python / Tkinter 桌面工具，将商品图片表、门店销售表及 ALL 商品数据转换为 Excel 和 PDF 报告。

## 功能

- 全国、区域、门店报告导出，以及门店多选。
- 按组别、季节、导入 SKC 清单筛选。
- 按 SKC 或款号+颜色汇总，支持仅展示多季节款色。
- 商品图片、尺码、库存、销售、历史累计销量及商品标签。
- 可选上一销售周期对比、季节区间汇总和字段隐藏。

## 安装与启动

已在 macOS + Python 3.13 环境验证。Python 需要包含 Tkinter。

在本目录打开终端：

```bash
python3 -m venv .venv
source .venv/bin/activate
python -m pip install -r requirements.txt
python product_sales_reporter.py
```

Windows 可使用 `.venv\Scripts\activate` 激活环境，然后运行同样的安装和启动命令。
Windows/Linux 未做完整 GUI 验证。

`启动销售报告.command` 保留原有 Mac 双击启动方式，固定使用
`/Library/Frameworks/Python.framework/Versions/3.13/bin/python3`。
该解释器需单独安装 requirements.txt 中的依赖；它不会使用上述虚拟环境。
启动异常记录在 `gui-startup.log`。

## 输入数据

在 GUI 选择本地文件和输出文件夹；数据文件不包含在此代码包内。

| 输入 | 格式与用途 |
| --- | --- |
| SKC 图片文件 | `.xlsx`，产品编号及嵌入的商品图片 |
| 主周期门店销售文件 | `.xls`，第一张工作表第 7 行为表头，第 8 行起为数据 |
| ALL 商品文件 | `.xls`，折扣、价格、组别、季节及历史累计销量等 |
| 上周期销售文件 | 可选 `.xls`，用于周期对比 |
| SKC 筛选文件 | 可选 Excel，A 列为产品编号 |
| 标签文件 | 可选 Excel，A 列为 SKC，B 列为标签内容 |

当前列映射使用 2026-09-23 调整后的模板：

- ALL：D 折扣、E 价格、I 实际出货组别、K 季号、M 库存、Q 历史累计销量。
- 门店销售：F 折扣、G 价格、O 库存、P 本周期销量。
- 图片匹配及款色键：完整 SKC 的第 2–9 位 + 第 11–13 位。
- 销售周期从文件名中的 `0901-0923` 等日期片段提取。

旧版价格/折扣列顺序不同的文件应先调整为当前模板。
使用微软雅黑时需在运行电脑上安装该字体；程序会尝试查找字体，未找到时使用内置中文字体回退。代码包不分发字体。

## 测试

```bash
python -m unittest discover -s tests -p 'test_product_sales_reporter.py'
```

Mac 专用启动器测试要求上述 Python 3.13 路径存在：

```bash
python -m unittest discover -s tests -p 'test_gui_launcher.py'
```

## 上传 GitHub

将本文件夹作为仓库根目录上传。包含主程序、requirements.txt、启动器、tests 和 `.gitignore`。
无需上传父目录。销售数据、商品图片、生成报告、日志、缓存及虚拟环境已在 `.gitignore` 中排除。
网页手动上传时也应自行检查文件，避免包含业务数据。

本包保留现有报表业务逻辑，未重新生成已有报告。
原设计参考：https://getdesign.md/apple/design-md
