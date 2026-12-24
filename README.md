# 按行数拆分 · Excel Row Splitter

把一张 Excel 或 CSV 表按条数拆成多个文件，方便分批导入系统。**每份都带表头，按原顺序编号。中途出错，已经完成的文件可以直接用。**

**[下载 Windows 64 位 EXE · v1.0.5](https://github.com/OrangeMoon-hub/Excel_Row_Splitter/releases/download/v1.0.5/Excel-Row-Splitter-v1.0.5.exe)**　[版本说明与文件校验值](https://github.com/OrangeMoon-hub/Excel_Row_Splitter/releases/tag/v1.0.5)

Windows 11 x64 下载后双击运行，无需安装 Python 或 Excel。程序未签名，Windows 可能提示发布者未知。

## v1.0.6 新特性（本地验收，公开下载仍为 v1.0.5）

- **先看再拆**。选好表就能预览字段和起始行的部分原值。表头改成 3，起始行自动跟到 4。如果看到示例，改为 5 就能核对第一条明细。第 1 至 4 行仍会出现在每份文件里。
- **边统计边设置**。后台显示已读到的原表行号和用时。可以换表、修改设置或取消读取。完整检查通过后再点「开始拆分」。
- **调行号不用重新统计**。前 100 行优先预览，更远的行可能需要等待。起始行为空时会提示跳过，最终以统计完成后显示的实际首条为准。接力会重新读取修复后的原表。

预览只显示部分列，长内容会截短，公式可能显示为公式文本。预览不改变输出，也不会跳过写出后的核对。

## v1.0.5 新特性

- **支持 Unicode 文本**。批导系统只收 `.txt` 时，选一次就能把所有分卷存成这个格式。
- **拆好一份，用一份**。每份核对通过后就能取走。中断或取消，已完成的文件仍然保留。
- **接力回到原文件夹**。在中断弹窗点「拆分接力」，自动填好下一行和原结果文件夹，只补剩下的部分。
- **短暂占用自动重试**。核对或交付时文件暂时被占用，程序会先重试，最多等待约 10 秒。

## 怎么拆

1. **选文件**。支持 `.xlsx` 和逗号分隔的 `.csv`。有多张工作表时，选要拆的那一张。
2. **填条数**。默认第 1 行是表头，从第 2 行开始，每份 5,000 条。若第 3 行是列名，第 5 行才是明细，就填 3 和 5。每份都会保留前 4 行。
3. **选格式，点「开始拆分」**。点「打开结果文件夹」即可取用已完成的文件。普通拆分会在原文件旁新建文件夹，重复拆分会另建 `_2`、`_3` 等目录。

例如，10,003 条订单按每份 5,000 条导出为 Unicode 文本，按文件名顺序导入即可。

| 文件 | 明细条数 |
| --- | ---: |
| `订单_01_1-5000.txt` | 5,000 |
| `订单_02_5001-10000.txt` | 5,000 |
| `订单_03_10001-10003.txt` | 3 |

## 中断了，怎么接着拆

**先按提示解决问题并保存原表，再点弹窗里的「拆分接力」。** 程序会重读原表，自动填好接力行和原结果文件夹。确认后点「开始拆分」，只补剩下的部分。遇到同名文件会停下提示，不覆盖。

上例若第 3 份中断，前两份可以先取走。假设第 1 行是表头、中间没有空行，第 10,001 条明细就在**原表第 10,002 行**。按弹窗提示接力即可，无需修改「明细起始行」。

- **已经关闭程序？** 重新选原表，保持工作表、行号设置、每份条数和格式不变。勾选「拆分接力」，填提示的原表行号（含该行），选择原结果文件夹。
- **避免重复导入。** 接力不会核对历史文件。请勿增删或重排已导出的行。若顺序有变，请先核对上一份末条和下一份首条。

## 选哪种格式

| 输出 | 适用场景 |
| --- | --- |
| Excel（.xlsx） | 还要编辑。尽量保留原有类型、样式和可迁移的公式。CSV 转 Excel 时按文本写入。 |
| CSV（.csv） | 系统要求逗号分隔、UTF-8 编码，带 BOM。 |
| Unicode 文本（.txt） | 系统要求制表符分列、UTF-16 LE 编码，带 BOM。 |

CSV 和 TXT 只存值。**有公式时先用 Excel 重算并保存**，缺少计算结果会提示具体单元格。编号 `000123` 请在原表中存成文本，仅靠显示格式补的零会丢失。

## 文件安全吗

- 原文件保持不变。每份写完后会重新读取，Excel 核对非空单元格的位置、值和类型，文本逐行逐字段核对。交付前再检查原文件是否变化。遇到短暂占用会自动重试。
- 只取结果文件夹里的正式文件。工具在本地处理，不主动上传数据。共享盘或同步目录可能同步临时副本和结果。
- 空白行会跳过，**隐藏行、隐藏列和非空的表尾合计也会输出**。核对无法判断业务数据或公式结果是否正确，首次批导建议先试一份。
- 适合常规明细表，不支持 `.xls`、`.xlsm` 或加密文件。复杂图表无法保证完整保留，遇到无法安全迁移的跨表公式等情况可能停止。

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
