# SNC Diff

**SNC Diff** 是 **SNC 星际导控**（Space Navigation and Control）的 Windows 桌面办公文档对比工具，用来清楚展示两份文档**哪里一样、哪里不一样**。界面默认中文，支持 Word、Excel、PowerPoint 与 PDF 的常见格式，并可自动识别本机的 **Microsoft Office** 与 **WPS Office**。

## 主要功能

- 启动时自动检测 Microsoft Office（Word / Excel / PowerPoint）和 WPS Office（文字 / 表格 / 演示），状态栏显示检测结果。
- 若两套办公软件都已安装，可在「自动 / WPS Office / Microsoft Office」之间切换解析引擎；也可随时点击「重新检测办公软件」。
- 通过 Windows COM 自动化，在后台、不可见模式下转换旧版或专有格式，并在结束后释放 COM 对象，避免残留进程。
- 未安装办公软件或 COM 失败时，自动回退到内置解析器，继续对比 `.docx`、`.xlsx`、`.pptx`、`.csv`、`.pdf` 等现代格式。
- 支持同类跨格式对比，例如 `.doc` 对 `.docx`、`.wps` 对 `.docx`、`.xls` 对 `.xlsx`，以及 Word 与 PDF 的文本级对比。
- 汇总面板显示相似度、相同、修改、新增、删除数量。
- 可筛选「全部 / 仅看差异 / 仅看相同」，并用「上一处差异 / 下一处差异」快速定位。
- Word 与 PDF：按段落/页面并排对比，修改处提供行内高亮。
- Excel：按工作表、单元格对比，显示坐标、两侧取值和状态。
- PowerPoint：按幻灯片对比标题、正文、表格文字和演讲备注。
- 可导出独立 HTML 报告和 Excel（`.xlsx`）报告。
- 对 Word 文档可调用「用 WPS/Office 原生对比打开」，生成带修订痕迹的对比文件。
- 可将原文件、对比文件或生成结果直接用检测到的 WPS / Office 打开。

## 支持的格式

| 类型 | 扩展名 |
| --- | --- |
| Word | `.docx` `.doc` `.docm` `.dotx` `.dot` `.rtf` `.wps` `.odt` |
| Excel | `.xlsx` `.xls` `.xlsm` `.xlsb` `.csv` `.et` `.ods` |
| PowerPoint | `.pptx` `.ppt` `.pptm` `.dps` `.odp` |
| PDF | `.pdf` |

旧版二进制格式（如 `.doc`、`.xls`、`.ppt`、`.wps`、`.et`、`.dps`）在检测到 WPS 或 Microsoft Office 时，会先转换为现代格式再对比，准确度更高。

## 环境要求

- Windows 10 / 11（推荐；COM 检测与格式转换依赖 Windows）
- Python 3.10 或更高版本（从源码运行或自行打包时需要）
- 可选：Microsoft Office 和/或 WPS Office

在未安装办公软件的电脑上，仍可用内置解析器对比现代格式文件。

## 从源码运行

在项目根目录执行：

```bat
python -m pip install -r requirements.txt
python -m pip install -e .
python -m snc_diff
```

也可以直接打开两份文件：

```bat
python -m snc_diff 原文件.docx 对比文件.docx
```

也可以使用命令行模式（适合批量导出报告）：

```bat
set PYTHONPATH=src
python -m snc_diff --cli 原文件.docx 对比文件.docx --html 报告.html --xlsx 报告.xlsx
```

使用步骤：

1. 选择或拖放「原文件 / 基准文件」和「对比文件 / 目标文件」。
2. 如有需要，切换解析引擎，或点击「重新检测办公软件」。
3. 点击「开始对比」。
4. 在汇总面板查看相似度与差异统计，用筛选和「上一处差异 / 下一处差异」浏览。
5. 需要存档时，导出 HTML 或 Excel 报告。

## 运行测试

```bat
python -m pip install -r requirements.txt
python -m pytest
```

测试会动态生成 `.docx`、`.xlsx`、`.pptx`、`.csv`、`.pdf` 等样例，覆盖解析、对比、报告导出，以及 Office / WPS 检测与 COM 回退逻辑。

## 打包独立程序 SNC-Diff.exe

在 **Windows** 上双击或执行：

```bat
build_windows.bat
```

脚本会安装依赖、运行测试，并用 PyInstaller 生成：

```text
dist\SNC-Diff.exe
```

也可以手动打包：

```bat
python -m pip install -r requirements.txt
python -m PyInstaller --noconfirm --clean snc_diff.spec
```

仓库中的 `.github/workflows/build-windows.yml` 会在 Windows 环境下自动测试并产出 `SNC-Diff.exe`。

打包后的程序无需再安装 Python。若目标电脑装有 WPS 或 Microsoft Office，程序会自动调用它们处理旧格式；否则使用内置解析器。

## 项目结构

```text
src/snc_diff/
  office_detector.py   检测 Microsoft Office 与 WPS Office
  com_bridge.py        COM 转换、原生对比、打开文件与进程清理
  parsers/             各格式解析与回退
  diff_engine/         Word/PDF、Excel、PPT 对比
  report_exporter.py   HTML / Excel 报告
  compare_service.py   端到端对比服务
  gui/                 中文桌面界面
tests/                 自动化测试
build_windows.bat      Windows 打包脚本
snc_diff.spec          PyInstaller 配置
```

## 说明

- 本软件是 Windows 桌面程序，不是网页应用。
- COM 转换会启动独立的办公软件实例，完成后关闭该实例；请勿在转换过程中强制结束相关进程。
- 扫描件或纯图片 PDF 可能提取不到文本，此时对比结果会提示内容为空。
- `.wps` / `.et` / `.dps` 若实际为 OOXML 压缩包，即使没有安装办公软件也可以直接解析。
