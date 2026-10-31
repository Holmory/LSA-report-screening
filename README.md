# LSA 报告筛选工具 v1.2

## 下载

- [Windows x64 程序（ZIP，约21 MB）](downloads/LSA-Screening-Windows-x64.zip?raw=true)：完整解压后运行 `LSA-Screening.exe`。
- [合并筛选报告（XLSX，约19 MB）](downloads/LSA-screened.xlsx?raw=true)
- [三份排版报告（ZIP，约74 MB）](downloads/LSA-formatted-reports.zip?raw=true)
- [源码打包（ZIP）](downloads/LSA-Screening-source.zip?raw=true)

文件较大时，GitHub 可能不显示预览，可点击文件页面的 **Download raw file** 下载。

Windows 10/11 x64 免安装版：完整解压 `LSA-Screening-Windows-x64.zip`，双击 `LSA-Screening.exe`。无需安装 Python 或 Excel。请勿只移动 exe，需保留同目录 `processor.py` 和 `runtime`。

1. 阅读规则提示，然后在文件选择框中按住 Ctrl 选择三份 `.xlsx`。
2. 指定输出文件，等待完成提示。报告较大时需等待数十秒。
3. 查看合并报告的“筛选明细”和“规则说明”。同目录会生成 `<报告名>_排版副本` 文件夹，包含三份输入报告的排版副本，以及 `.log.txt` 统计或错误日志。

原始输入报告不会被改写。合并报告保留 Kinetic Snapshot、Kinetic Tables、Report Point Analyte、Report Point Immobilization 的对应数据及表头格式；每个分子的曲线来自所选原报告的 Fits 列，按表头识别位置；图片所在列宽和行高固定、图片等比居中（原模板为 R 列）。原始整板 Kinetic Array 总览不代表混合来源的结果，合并报告以说明替代总览；三份排版副本保留原始总览图。

## 筛选规则

- 以 Bay + Position + Ligand Name 匹配分子/检测位置，避免同名不同位置混淆。
- 从每份报告 Report Point Analyte 的 G 列读取每个分子的最高浓度（M），不使用文件名推断。
- 结合拟合候选要求该浓度对应 I 列 Response ≥10 RU。若同一最高浓度有重复注射，全部必须达标。
- **无结合保留规则（v1.2）**：各报告最高浓度 Response 均 <10 RU 时标记“无结合”，按最高浓度1000 nM报告保留原数据、原拟合参数及曲线，不因KD或残差条件删除。缺失Response不判定无结合。1000 nM报告根据真实浓度识别，不根据文件名。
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

启动器使用 MinGW-w64 编译：

```bash
x86_64-w64-mingw32-gcc -municode -mwindows -static -O2 launcher.c -o LSA-Screening.exe -lcomdlg32 -luser32
```

发行目录结构：

```
LSA-Screening/
  LSA-Screening.exe
  processor.py
  使用说明.md
  runtime/  # Windows x64 CPython，依赖置于 Lib/site-packages
```

验证：三份用户报告在Linux上完成筛选及导出，三份原报告各384个检测位置，最终报告也为384个，全部保留：324个拟合合格、38个无结合、22个拟合未通过按1000 nM保留（来源：111:247，333:59，1000:78）。15项测试通过，覆盖KD换列、换行、表头下移、混合列顺序对齐、无合格结果保留及样品集合/数量核对。已生成Windows x64 PE程序并检查导入依赖，但尚未在真实Windows中实测界面和运行时。
