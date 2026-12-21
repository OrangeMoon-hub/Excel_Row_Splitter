# Excel Row Splitter · 按行数拆分

[![Windows 自动化测试](https://github.com/OrangeMoon-hub/Excel_Row_Splitter/actions/workflows/tests.yml/badge.svg?branch=main)](https://github.com/OrangeMoon-hub/Excel_Row_Splitter/actions/workflows/tests.yml) · [MIT 许可](LICENSE) · Windows 桌面工具 · v1.0.2

**[⬇ 下载 Windows 64 位 EXE（v1.0.2，约 13 MB）](https://github.com/OrangeMoon-hub/Excel_Row_Splitter/releases/download/v1.0.2/Excel-Row-Splitter-v1.0.2.exe)** · [版本说明与 SHA-256 校验值](https://github.com/OrangeMoon-hub/Excel_Row_Splitter/releases/tag/v1.0.2)

Windows 11 x64 用户下载后双击即可，无需安装 Python、开发工具或 Excel。程序未签名，Windows 可能提示发布者未知。企业设备请遵守本单位的软件使用规定。

**批量导入系统一次只收 5,000 条，手里却有 10,003 条订单？** 选好文件，填每份条数，选 Excel 或 CSV。工具按原顺序分批，每份都带上表头，看文件名就知道这一批从第几条到第几条。

[三步上手](#三步上手) · [选择输出格式](#选择输出格式) · [使用边界](#使用边界) · [运行与打包](#运行与打包)

## 拆完是什么样

把 `门店订单.xlsx` 按每份 5,000 条转成 CSV，得到以下三个文件。

| 按此顺序导入 | 文件名 | 明细条数 | 单号示例 |
| --- | --- | ---: | --- |
| 第 1 批 | `门店订单_01_1-5000.csv` | 5,000 | 000001 至 005000 |
| 第 2 批 | `门店订单_02_5001-10000.csv` | 5,000 | 005001 至 010000 |
| 第 3 批 | `门店订单_03_10001-10003.csv` | 3 | 010001 至 010003 |

文件名由 **原文件名、份号、明细起止序号** 组成。份号至少两位，超过 99 份自动补到三位或更多，按名称排序即可。明细序号从 1 算起，与原表行号、业务单号无关。

## 三步上手

1. **选文件。** 打开工具，选择 `.xlsx` 或逗号分隔的 `.csv`。Excel 有多张可见工作表时，选其中一张。也可以把文件拖到打包好的 EXE 上。
2. **填三个数。** 普通表格可以直接用默认值。预览会显示字段、明细总数、份数、最后一份条数和首份文件名。
3. **选择「全部保存为」，点「开始拆分」。** 默认沿用输入格式。完成后点「打开结果文件夹」。结果在原文件旁的 `原文件名_按行拆分` 目录，再次运行会另建带 `_2`、`_3` 的目录。

| 设置 | 默认值 | 如何填写 |
| --- | ---: | --- |
| 表头行 | 1 | 「单号、门店、金额」等列名所在行 |
| 明细起始行 | 2 | 第一条实际数据所在行，必须在表头之后 |
| 每份明细条数 | 5000 | 每个文件最多放几条明细，最后一份装余数 |

**表格顶部有说明怎么办？** 例如第 1–2 行是标题，第 3 行是列名，第 4 行是示例，第 5 行才是订单。表头填 3、起始行填 5，每份都会重复前 4 行，且不占明细名额。若导入系统要求首行就是列名，请先在副本中去掉多余的标题和示例。

## 为什么适合批导

- **不用手动复制粘贴。** 明细按原顺序分批，整行为空或只有空格时跳过。零值、布尔值、公式行都计入。CSV 字段中的逗号、引号和换行按 CSV 规则处理。
- **先看数量，再写文件。** 例如 8 条明细、每份 3 条，预览会显示 3 份，最后一份 2 条。中间有空行也会得到 `01_1-3`、`02_4-6`、`03_7-8`。
- **写完会重新打开核对。** Excel 检查非空单元格的位置、内容和类型，CSV 逐行核对字段。程序还会比对源文件摘要，发现预览后内容改变会要求重新选择。
- **整批通过才交付。** 先在临时目录处理，全部核对通过才生成结果目录。正常取消或处理失败时会清理临时结果。源文件保持不变。
- **本地处理。** 拆分无需联网或安装 Excel。程序不负责将结果上传到业务系统。

## 选择输出格式

| 输入 → 输出 | 保存内容 | 适合场景 |
| --- | --- | --- |
| Excel → Excel | 保留全部列，尽量保留数据类型、样式、批注、隐藏列、冻结窗格与可迁移的公式 | 拆完还要继续编辑 |
| Excel → CSV | 保存值，公式取原文件上次保存的计算结果，不带样式、图表或批注 | 系统只接收 CSV |
| CSV → Excel | 字段按文本写入，保留文本编号和长数字串 | 用 Excel 检查批次 |
| CSV → CSV | 保留字段内容，统一输出为逗号分隔的 UTF-8 文件，带 BOM | 按导入上限分批 |

**有公式时**，转 CSV 前请先在 Excel 中重算并保存。工具不会计算公式，也无法判断已有结果是否过期。缺少可读取的计算结果时会提示单元格并停止。输出 Excel 时会尝试迁移公式引用，打开结果后由 Excel 重算。

**有前导零时**，文本 `000123` 可以保留。如果原值是数字 `123`，仅靠显示格式补足六位，CSV 中得到的是 `123`。用 Excel 查看 CSV 时请将编号列按文本导入，避免自动转成数字。

## 使用边界

- **一次处理一张可见工作表。** 按条数分批，不按门店、部门或文件大小分组。同一客户的多条记录可能分到不同文件。
- **隐藏不等于排除。** 隐藏行仍计数，隐藏列的数据也会输出。非空的页尾合计、备注和示例都可能被计入。分发前请确认输出范围及敏感字段。
- **面向常规明细表。** 不支持 `.xls`、`.xlsm` 和加密文件。受保护的工作表、明细区纵向合并、图片、按钮、外部工作簿链接或数据透视表等可能触发停止。
- **复杂报表先试一份。** 测试覆盖普通表格范围与柱状图引用调整，无法保证所有图表、对象或公式含义保持不变。Excel 输出遇到无法安全迁移的跨份、跨表引用会停止。
- **批导前确认目标系统要求。** CSV 输入尝试 UTF-8 和 GB18030，输出固定 UTF-8 带 BOM。工具只核对拆分结果，不校验目标系统的字段规则、编码要求和导入是否成功。
- **大文件先小批试用。** Excel 转 Excel 每份会重新载入工作簿，份数多时耗时会增加。转换 CSV 也需要内存和临时磁盘空间。

## 运行与打包

使用上方 EXE 的用户可以跳过本节。开发环境使用 Windows、Python 3.13（含 Tkinter）和 openpyxl 3.1.5。在项目根目录运行以下 PowerShell 命令。

```powershell
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
.\.venv\Scripts\python.exe main.py
```

<details>
<summary>生成两份合成样本，运行测试，或打包单文件 EXE</summary>

```powershell
New-Item -ItemType Directory -Force -Path .\样本
.\.venv\Scripts\python.exe make_examples.py .\样本
.\.venv\Scripts\python.exe -B -m unittest -v test_batches

.\.venv\Scripts\python.exe -m pip install pyinstaller==6.16.0
.\.venv\Scripts\python.exe -m PyInstaller --onefile --windowed --name 按行数拆分 --exclude-module numpy --exclude-module pandas --exclude-module matplotlib --exclude-module PIL main.py
```

打包后双击 `dist\按行数拆分.exe`。单文件程序可脱离 Python 环境运行。样本由脚本在本地生成，请在空目录中生成，避免覆盖同名样本。

| 样本 | 表头 / 起始 / 每份 | 应得到 |
| --- | --- | --- |
| 默认设置，10,003 条 | 1 / 2 / 5000 | 5,000、5,000、3 条 |
| 表头在第 3 行，含示例、空行和公式 | 3 / 5 / 5 | 5、5、2 条，每份保留前 4 行 |

</details>

### 验证与代码来源

[v1.0.2 的 21 项自动化测试](test_batches.py)覆盖分卷命名、错位表头、数据类型、公式、图表引用、格式互转、异常和取消等场景。[GitHub Actions](https://github.com/OrangeMoon-hub/Excel_Row_Splitter/actions/workflows/tests.yml) 在 Windows 上运行文件级测试，不包含桌面 Excel 的视觉验收。

[桌面界面](main.py)和[分批与核对逻辑](row_batches.py)独立维护。[工作表处理模块](excel_combiner/)派生自 [Excel Combiner](https://github.com/OrangeMoon-hub/Excel_combiner)，已随仓库附带，无需另外下载。模块使用了 openpyxl 的内部接口，升级依赖后请重新测试。

[MIT License](LICENSE) · Copyright © 2025 OrangeMoon
