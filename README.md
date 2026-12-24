# 按行数拆分 · Excel Row Splitter

把 Excel 或 CSV 大表按条数拆成多个文件，方便分批导入系统。

**系统一次只收 5,000 条，手里有 10,003 条订单？** 工具会按原顺序拆成 **5,000、5,000、3 条**。每份都带表头，按文件名顺序导入即可。

**先预览再拆，拆好一份就能用。** 每份写完都会读回核对。中途出错或取消，已完成的文件保留，剩下的可以接着拆。

**[下载 Windows 64 位 EXE · v1.0.6](https://github.com/OrangeMoon-hub/Excel_Row_Splitter/releases/download/v1.0.6/Excel-Row-Splitter-v1.0.6.exe)** · [版本说明与校验值](https://github.com/OrangeMoon-hub/Excel_Row_Splitter/releases/tag/v1.0.6)

Windows 11 x64 双击运行，无需安装 Python 或 Excel。程序未签名，Windows 可能提示发布者未知。

## 三步拆好一张表

1. **选文件。** 打开 `.xlsx` 或逗号分隔的 `.csv`。Excel 有多张可见工作表时，选其中一张。
2. **看预览，填条数。** 默认第 1 行是表头，第 2 行开始拆，每份 5,000 条。改行号时，对照上下两行确认字段和数据是否匹配。宽表可以左右滚动。
3. **选格式，开始拆分。** 在「全部保存为」里选格式。等统计完成，核对总条数和份数，点「开始拆分」。点「打开结果文件夹」就能取用已完成的文件。

**如果第 3 行是列名、第 4 行是示例、第 5 行才是订单**，把「表头行」填 **3**，「明细起始行」填 **5**，对照预览确认。

| 原表预览 | A | B | C |
| --- | --- | --- | --- |
| 表头 · 第 3 行 | 单号 | 门店 | 金额 |
| 起始 · 第 5 行 | 000001 | 广州 | 358 |

每份都会保留前 4 行，包括示例，这些行不占明细条数。若导入系统只接受一行列名，请先在原表副本中去掉标题和示例。

## 选哪种格式

| 你的用途 | 选择 | 保存内容 |
| --- | --- | --- |
| 拆完还要编辑 | Excel `.xlsx` | 尽量保留类型、样式和可迁移的公式。CSV 转 Excel 时按文本写入 |
| 系统要求逗号分隔 | CSV `.csv` | UTF-8，带 BOM |
| 系统要求 Unicode 文本 | Unicode 文本 `.txt` | UTF-16 LE，带 BOM，制表符分列 |

CSV 和 TXT 只保存值。**含公式时先用 Excel 重算并保存**，工具读取上次保存的结果。编号 `000123` 请在原表中存为文本，仅靠显示格式补的零会丢失。

## 怎么取用和接力

将 `订单.xlsx` 导出为 TXT，原文件旁会生成 `订单_按行拆分` 文件夹。

| 文件名 | 明细条数 |
| --- | ---: |
| `订单_01_1-5000.txt` | 5,000 |
| `订单_02_5001-10000.txt` | 5,000 |
| `订单_03_10001-10003.txt` | 3 |

**如果第 3 份中断，前两份可以先取走。** 按提示解决问题并保存原表，点弹窗里的「拆分接力」。程序会重读原表，填好接力行和原结果文件夹。确认后点「开始拆分」，只补剩下的 3 条。同名文件不会被覆盖。

**接力填原表行号。** 上例从第 5 行开始，中间没有空行，第 10,001 条明细就在原表第 10,005 行。「明细起始行」仍填 5。

若已关闭程序，重新选择原表和原设置，勾选「拆分接力」，填入提示的行号，选择原结果文件夹。接力不会核对历史文件，请勿增删或重排已导出的行。

## 程序在核对什么

- **读取时**优先预览前 100 行，后台统计时可改行号。空白明细行会跳过，隐藏行列和非空的表尾合计仍会输出。
- **每份写完后**重新打开，按拆分计划核对。Excel 检查非空单元格的位置、值和类型，CSV 和 TXT 逐行逐字段比较。短暂占用会自动重试。核对通过后，文件才会出现在结果文件夹。
- **交付前**检查原文件是否变化，发现变化就停止后续交付。程序在本地处理，不改原件，不主动上传。共享盘或同步目录可能同步临时副本和结果。

首次导入建议先试一份。核对无法判断原表金额、公式逻辑或导入规则是否正确。

<details>
<summary>预览与文件限制</summary>

预览按原列字母对齐，两行都为空的列在预览中省略，长内容会截短。查看较远的行可能要稍等。预览不改变输出范围。

适合常规明细表，不支持 `.xls`、`.xlsm` 和加密文件。复杂图表无法保证完整保留，无法安全迁移的跨表公式可能导致拆分停止。

</details>

<details>
<summary>源码、自动化测试与打包</summary>

Windows、Python 3.13（含 Tkinter）。在仓库目录运行以下命令。

```powershell
python -m pip install -r requirements.txt
python -B -m unittest -v test_batches
python main.py
python -m pip install pyinstaller==6.16.0
python -m PyInstaller --onefile --windowed --name 按行数拆分 --exclude-module numpy --exclude-module pandas --exclude-module matplotlib --exclude-module PIL main.py
```

[工作表处理模块](excel_combiner/)源自 [Excel Combiner](https://github.com/OrangeMoon-hub/Excel_combiner)，已随仓库提供。Windows 自动化测试覆盖文件处理，桌面操作和 Excel 显示效果需另行验证。

</details>

[![Windows 自动化测试](https://github.com/OrangeMoon-hub/Excel_Row_Splitter/actions/workflows/tests.yml/badge.svg?branch=main)](https://github.com/OrangeMoon-hub/Excel_Row_Splitter/actions/workflows/tests.yml) · [MIT 许可](LICENSE)
