# LSA 报告筛选工具 v1.3.1

## 下载

- [Windows x64 程序（ZIP，约21 MB）](downloads/LSA-Screening-Windows-x64.zip?raw=true)：完整解压后运行 `LSA-Screening.exe`。
- [Excel LTSC 2021 兼容报告](downloads/LSA-screened-Excel2021.xlsx?raw=true)
- [Microsoft 365 / Excel 2024 原生合并筛选报告（XLSX，约19 MB）](downloads/LSA-screened.xlsx?raw=true)
- [源码打包（ZIP）](downloads/LSA-Screening-source.zip?raw=true)

文件较大时，GitHub 可能不显示预览，可点击文件页面的 **Download raw file** 下载。

Windows 10/11 x64 免安装版：完整解压 `LSA-Screening-Windows-x64.zip`，双击 `LSA-Screening.exe`。无需安装 Python 或 Excel。请勿只移动 exe，需保留同目录 `processor.py` 和 `runtime`。

1. 启动时选择图片模式。Excel LTSC 专业增强版 2021 选「是」，支持原生单元格图片的 Microsoft 365 或 Excel 2024 选「否」。然后在文件选择框中按住 Ctrl 选择三份 `.xlsx`。
2. 指定输出文件，等待完成提示。报告较大时需等待数十秒。
3. 查看合并报告的“筛选明细”和“规则说明”。仅生成一个合并工作簿和同名 `.log.txt` 统计或错误日志。

原始输入报告不会被改写。合并报告保留 Kinetic Snapshot、Kinetic Tables、Report Point Analyte、Report Point Immobilization 的对应数据及表头格式；每个分子的曲线来自所选原报告的 Fits 列，按表头识别位置；图片所在列宽和行高固定、图片等比居中（原模板为 R 列）。原始整板 Kinetic Array 总览不代表混合来源的结果，合并报告以说明替代总览。

## 曲线查看与兼容性

**Excel 2021** 不能识别原生单元格图片。看到 `#UNKNOWN!` 或 `#VALUE!` 时，请用三份输入重新生成兼容报告，或直接下载上方 Excel 2021 示例。无需安装 Excel 或 Python 即可生成。

兼容模式使用普通嵌入式浮动图片，等比放在 Fits 格内，设置为随单元格移动和调整大小。旧版 Excel 排序或隐藏行时可能错位，建议在“结果汇总”中排序筛选，再按 Bay、Position、Ligand Name 回到未重排的 Kinetic Snapshot 查看曲线。请勿用 Excel 2021 另存覆盖原生报告。

**Microsoft 365 / Excel 2024 原生模式** 使用工作簿内的单元格图片。请用 Kinetic Snapshot 表头菜单整表排序和筛选。

- 在 Excel 中复核示例时，可按 Ligand Name 降序排序，再按结论筛选“无结合”，应显示 38 行。隐藏并恢复一行，检查 Fits 等比显示、无重叠，取消筛选后应恢复 384 行。
- v1.3 不生成任何排版副本。若样品在多份报告中的最高浓度重复，将提示重新选择不同浓度范围的报告。

## 筛选规则

- 以 Bay + Position + Ligand Name 匹配分子/检测位置，避免同名不同位置混淆。
- 从每份报告 Report Point Analyte 的 G 列读取每个分子的最高浓度（M），不使用文件名推断。
- 结合拟合候选要求该浓度对应 I 列 Response ≥10 RU。若同一最高浓度有重复注射，全部必须达标。
- **无结合保留规则**：各报告最高浓度 Response 均 <10 RU 时标记“无结合”，按最高浓度1000 nM报告保留原数据、原拟合参数及曲线，不因KD或残差条件删除。缺失Response不判定无结合。1000 nM报告根据真实浓度识别，不根据文件名。
- **全部保留规则**：没有任何一份拟合结果通过筛选的样品，也按最高浓度1000 nM报告保留原数据、参数及曲线，标记“拟合未通过（1000nM保留）”。无结合继续单独标记。无合格结果时缺少唯一1000 nM报告会明确报错，不静默丢弃样品。
- 合并报告在 Kinetic Snapshot 的末尾两列、Kinetic Tables 的 N/O列及“结果汇总”中标注结论与来源；保留的未通过拟合参数不代表合格拟合。
- **样品完整性**：三份输入必须具有相同的样品标识集合；导出前核对最终样品数和集合完全一致、每个样品保留一次。“数量核对”页记录三份输入、最终结果及各类结果的数量。不一致时停止并提示。
- 在 Kinetic Snapshot 前30行检索 `KD (M)` 表头，不固定M列，兼容空格、换行、大小写及全角括号；不会误选 `kd (s-1)` 或 `KD (M) Error`。同时按表头识别Rmax、Res sd、Fits和样品标识。三份报告列顺序不同时按表头对齐导出数据。
- 合格拟合要求最高浓度 ≥ 10 × KD，且 Res sd < 0.1 × Rmax。KD以M为单位（裸表头`KD`按M解释）。
- KD、Rmax 必须为正数，Res sd 不可为负；缺失、N/A、无穷等参数不能作为合格拟合，但不妨碍按1000 nM结果保留样品。
- 多份通过时选最高浓度最低的一份。因此，仅1000 nM的Response达标时，只能选1000 nM报告，并仍需通过KD和残差条件。
- 同一检测位置在同一报告有多个拟合、多个合格报告最高浓度相同、或对应表数据/曲线缺失时，停止并报告错误，避免任意挑选。
- 原模板包含7位ARGB编码，读取时补齐至8位，不修改源文件。

## 开发与测试

Python 3.12：

```bash
python -m pip install -r requirements.txt
python -m unittest -v
python processor.py 输出.xlsx 输入1.xlsx 输入2.xlsx 输入3.xlsx
python processor.py 兼容.xlsx 输入1.xlsx 输入2.xlsx 输入3.xlsx --excel2021
```

`processor.py` 为筛选/导出核心；`launcher.c` 为原生 Windows 文件选择和处理状态界面。Windows发行包内置 CPython 3.12.10（python.org 官方 NuGet python 包）、openpyxl 3.1.5、Pillow 11.3.0、et_xmlfile 2.0.0；运行不联网。

本次用 Zig 0.13.0 交叉编译启动器。将 requirements.txt 中的依赖安装到 Windows 运行时的 Lib/site-packages，然后按下方结构打包。

```bash
zig cc -target x86_64-windows-gnu -municode -Wl,--subsystem,windows -O2 -s launcher.c -o LSA-Screening.exe -lcomdlg32 -luser32
```

发行目录结构：

```
LSA-Screening/
  LSA-Screening.exe
  processor.py
  使用说明.md
  runtime/  # Windows x64 CPython，依赖置于 Lib/site-packages
```

## v1.3.1 兼容模式

新增 Excel 2021 导出测试，共 19 项。兼容示例沿用下方的三份输入。Windows LTSC 2021 实机显示尚未验证。

## v1.3 验证记录

Linux 上 18 项单元测试通过。示例使用仓库 v1.2 历史归档 `downloads/LSA-formatted-reports.zip` 中的三份副本，恢复为 111.xlsx、333.xlsx、1000.xlsx 后重新生成。未取得首次导出的原始文件。

三份输入和合并结果各有 384 个样品，324 个拟合合格、38 个无结合、22 个拟合未通过并按 1000 nM 保留。三份来源依次为 247、59、78。独立使用 Aspose.Cells 对照 v1.2 合并报告，在排序、筛选和隐藏行后核对全部样品标识、结论、来源及图片 SHA-256。该验证工具不随程序分发。

已检查 Windows x64 GUI 可执行文件及依赖。Windows 启动和 Microsoft Excel 实际渲染尚未实机验证。
