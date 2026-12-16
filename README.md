# LSA 报告筛选工具 v1.3.2

## 300 秒平行版 v1.3.3-300s

- [下载 Windows x64 平行版程序](downloads/LSA-300s-Windows-x64.zip?raw=true)
- [下载版本对比表（不含曲线）](downloads/LSA-comparison.xlsx?raw=true)
- [下载平行版完整报告](downloads/LSA-300s.xlsx?raw=true)
- [下载平行版源码](downloads/LSA-300s-source.zip?raw=true)

完整解压至独立目录，运行 `LSA-300s.exe`，按住 Ctrl 选择三份输入报告。默认输出 `LSA筛选报告-300s.xlsx`。原版下载和程序保持不变。两版均采用 Excel 2021 兼容图片，建议在“版本对比”或“结果汇总”中排序。

只有平行版将 C ≥ 10 × KD 替换为 **(ka × C + kd) × 300 ≥ 1**，不设上限。C 取每份报告中该样品的最高浓度（M）。按 Kinetic Snapshot 表头读取结合速率 ka（M⁻¹s⁻¹）和解离速率 kd（s⁻¹），时间固定为 300 秒，所得数值无量纲。缺失、非有限或负速率按未通过处理。KD (M) 用于展示和复算原规则。Response、残差、低浓度优先和 1000 nM 回退规则沿用原版。

“版本对比”按 Bay、Position、Ligand Name 一一对应。差异按最终结论和选中来源两项划分。最后两列交叉检查原来源在新规则下、新来源在原规则下能否通过。所有候选的计算值和判定原因见“筛选明细”。

同一批历史副本的 384 个样品中，原版 324 个合格，平行版 346 个合格。原版的 22 个拟合未通过样品全部转为合格，38 个无结合样品未变。仅结论变化 2 个，仅来源变化 60 个，两者都变 20 个，两者不变 302 个。

开发时在下文 Python 命令末尾加 `--300s`，编译启动器时加 `-DLSA_300S` 并将输出名改为 `LSA-300s.exe`。24 项测试通过，Windows 界面尚未实机验证。

## 原版下载

- [Windows x64 程序（ZIP，约21 MB）](downloads/LSA-Screening-Windows-x64.zip?raw=true)：完整解压后运行 `LSA-Screening.exe`。
- [合并筛选报告（Excel 2021 兼容格式）](downloads/LSA-screened.xlsx?raw=true)

- [源码打包（ZIP）](downloads/LSA-Screening-source.zip?raw=true)

文件较大时，GitHub 可能不显示预览，可点击文件页面的 **Download raw file** 下载。

Windows 10/11 x64 免安装版：完整解压 `LSA-Screening-Windows-x64.zip`，双击 `LSA-Screening.exe`。无需安装 Python 或 Excel。请勿只移动 exe，需保留同目录 `processor.py` 和 `runtime`。

1. 阅读提示后点击确定，按住 Ctrl 选择三份不同浓度范围的报告。程序自动使用 Excel 2021 兼容格式。
2. 指定输出文件，等待完成提示。报告较大时需等待数十秒。
3. 查看合并报告的“筛选明细”和“规则说明”。仅生成一个合并工作簿和同名 `.log.txt` 统计或错误日志。

原始输入报告不会被改写。合并报告保留 Kinetic Snapshot、Kinetic Tables、Report Point Analyte、Report Point Immobilization 的对应数据及表头格式；每个分子的曲线来自所选原报告的 Fits 列，按表头识别位置；图片所在列宽和行高固定、图片等比居中（原模板为 R 列）。原始整板 Kinetic Array 总览不代表混合来源的结果，合并报告以说明替代总览。

## 曲线查看与兼容性

报告使用普通嵌入式浮动图片，按原比例放在 Fits 格内，随单元格移动和调整大小。Excel 排序或隐藏行时可能出现错位，建议在“结果汇总”中排序筛选，再按 Bay、Position、Ligand Name 回到未重排的 Kinetic Snapshot 查看曲线。

如果旧报告显示 `#UNKNOWN!`，请用三份输入重新生成报告。程序不会生成排版副本。

## 原版筛选规则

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

## v1.3.2 验证记录

Linux 上 19 项测试通过。使用仓库 v1.2 历史归档中的三份排版副本重新生成示例。384 个样品全部保留，324 个拟合合格、38 个无结合、22 个拟合未通过并按 1000 nM 保留。三份来源依次为 247、59、78。Windows 启动和 Excel LTSC 2021 实际显示尚未实机验证。
