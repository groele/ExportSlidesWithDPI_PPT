<div align="center">

# ExportSlidesWithDPI_PPT

**面向论文图件与学术展示的 PowerPoint 真矢量 & 高 DPI 幻灯片导出插件（v8.3.3）**
*PowerPoint VSTO add-in for true-vector cropped PDF/SVG/EMF/EPS, selection-only figure export, 8-bit grayscale & exact-DPI images, and physical dimension preflight.*

![Type](https://img.shields.io/badge/type-PowerPoint%20Add--in-blue?style=flat-square)
![Domain](https://img.shields.io/badge/domain-scientific%20figures%20%2F%20vector%20export-green?style=flat-square)
![Language](https://img.shields.io/badge/language-C%23-blueviolet?style=flat-square)
![Architecture](https://img.shields.io/badge/architecture-Office%20Interop%20%2B%20PdfSharp%20%2B%20PdfToSvg-purple?style=flat-square)
![License](https://img.shields.io/badge/license-MIT-yellow?style=flat-square)

Part of **ResearchFlow Lab** — a local-first research productivity ecosystem for literature, manuscripts, data, and scientific visualization.

</div>

---

## 01. Overview

**ExportSlidesWithDPI_PPT** is a restrained, native-PowerPoint VSTO add-in engineered specifically for **academic paper figures**, sub-panel layouts, graphical abstracts, and conference slides.

**ExportSlidesWithDPI_PPT（v8.3.3）** 采用克制、原生的 PowerPoint 4 组 Fluent 功能区与统一高分自绘图标体系，内置零外部依赖的 **PDF / SVG / EMF 真矢量导出引擎**（SVG 采用 `LocalFonts` 纯净本地字体映射，无缝兼容 Adobe Illustrator 与 Word）、无剪贴板污染的 **仅选中图形导出**、面向电镜/黑白线图的 **8-bit 黑白灰度无损压缩**、**导出预览**、**模板化文件命名与覆盖策略**、支持单页与全文批量跳转的 **物理尺寸与字号预检（尺寸检查）**、**逐页导出报告**，以及精确 DPI 文件头写入。点击「立即导出」时若未设目录，会自动使用文稿旁 `ExportedFigures`（少打扰，无需弹窗选夹）；「另存导出」仍可显式指定文件名与路径。

---

### v8.3.3 · A4.2 功能区与导出优化

左侧三个大按钮依次为「选择目录」「立即导出」「另存导出」。右侧小按钮按「打开目录」「导出预览」「定位最近」排列。「另存导出」用于单个文件，可保存单页或合并后的多页 PDF。要拆分成多个文件，请用「立即导出」。

「范围与格式」两列之间增加分隔线。点击带标尺图标的每边留白换算值，可打开「尺寸检查」。「导出预设」改用大按钮，「导出报告」移至命名规则和使用帮助之间。

优化了灰度裁剪和重叠页码处理。超大画布的预览长边上限为 3072 像素，正式导出仍按所选 DPI 计算。遇到磁盘空间不足、内存不足或 PowerPoint 断连时，停止后续批量重试。

### v8.3.2 · A4.1 舒展版

保留四组原生功能区。「范围」「格式」「精度」采用统一的字段宽度，范围下拉列表可重复打开「指定页码」。短文稿只提供有效页码示例，缩略图区域根据文稿页数调整初始高度。预览改用「上一张」「下一张」，文件信息紧接当前格式的参数。

### v8.3.1 · A4 选页与预览

v8.3.0 标签保留用于追溯。正式安装请使用 v8.3.3。从 v8.3.1 起，插件在创建控件时设置宽度，修复了 PowerPoint 启动时可能出现的“控件初始化失败，组件为只读”。在 Visual Studio 中按 F5 后，可在调试输出中查找 `ExportSlidesWithDPI Ribbon ready: 8.3.3.0`。如出现两个同名选项卡，请核对已安装版与调试版是否同时启用。

「范围」可选当前页、全部幻灯片、指定页码或仅选中图形。打开「指定页码」后，输入 <code>1,3-5</code> 会勾选第 1、3、4、5 页。支持全角数字和中文标点、Shift 连选、反选、已选筛选、跳页定位和逐项移除。填写不完整或越界时会保留高亮并暂停确认。隐藏页带标记，参与全选和反选。

「导出预览」按所选页翻页，可用左右方向键，支持返回选页。例子中的第二张显示第 3 页，合并 PDF 预计写入一个文件。预览尺寸为估算值，实际名称与文件数量受冲突策略影响。预设保留范围和命名。超出 8192 像素限制时会先询问是否调整预设精度。

原有 SVG 本地字体输出无需外部程序。文字转轮廓需要 Poppler 的 pdftocairo，转为路径后无法直接编辑文字。EPS 可指定 Ghostscript、Inkscape 或 Poppler。请只使用可信来源安装的工具。首次升级请用测试副本核对 Office 功能区、隐藏页及预览边界，原生布局会随 Office 版本和缩放比例变化。

### v8.2.2 更新与签名说明

- 保留原生四组布局。修正透明 PNG 的整页坐标与留白，保留浅灰线条，减少重复扫描和整张位图复制。
- PDF 写入前校验页数，跳过和自动改名策略覆盖渲染期间出现的同名文件。尺寸预检按文字段、旋转和 89 mm 单栏等效线宽计算。
- **旧发布证书的私钥曾进入公开 Git 历史。** 请停止信任旧指纹 <code>807FB8BA4853AA58558D3A1EFB332B6AB4EE1D6E</code>。新版本用本机不可导出的自签名密钥签署，证书指纹为 <code>981A1930DC4F24509A26765DDD73151A05E911CF</code>。安装前请在 [Releases](https://github.com/groele/ExportSlidesWithDPI_PPT/releases) 核对下载文件 SHA-256。安装器不会导入信任根或撤销旧信任。
- 本次通过隔离构建和自动测试。PowerPoint 与 WPS 的实际加载、隐藏页和复杂图形仍需宿主验证。开发者构建需在本机提供自己的代码签名证书，并将项目中的 ManifestCertificateThumbprint 改为其指纹，切勿提交私钥。

## 02. Ribbon Layout (v8.3.3 · A4.2)

| Ribbon Module | Controls & Workflow | 模块定位与说明 |
|---|---|---|
| **目录与导出** | `选择目录` · `立即导出` · `另存导出` · `打开目录` · `导出预览` · `定位最近` | 三大高频主操作 2+2 对称大图标一键直达，右侧三行统一按钮风格；首次导出自动落到 `ExportedFigures`，支持写前预览与一键定位 |
| **范围与格式** | 范围 · 格式 · 精度或矢量选项 · 文件数 | TIF 压缩、JPG 质量、PNG 透明背景与灰度互斥、PDF 合并或拆分、SVG 字体、EMF 边界、EPS 引擎 |
| **裁剪与尺寸** | 尺寸检查 · 裁剪 · 留白及单位 · 每边换算 | 支持 px、mm、in、pt，选区锁定裁剪，保留原画布和 EMF 不追加留白 |
| **偏好与帮助** | 导出预设 · 命名规则 · 导出报告 · 使用帮助 | 时间戳在命名规则中设置。报告显示实际写入文件数与位图文件头信息 |

---

## 03. Key Capabilities (v8.3.3)

| Capability | What it does | 中文说明 |
|---|---|---|
| **True-Vector `PDF` / `SVG` / `EMF` / `EPS`** | Built-in pure C# `PDF`, `SVG` (`PdfToSvg.NET` with `LocalFonts` — zero `data:font/woff` bloat, clean editable fonts in Illustrator & Word), native `EMF`, and multi-backend `EPS` | **开箱即用真矢量**：内置纯 C# 直出 `PDF`、`SVG`（`LocalFonts` 保留 `Arial` 等纯净可编辑系统字体，杜绝 WOFF Base64 膨胀与 AI 乱码）、原生 `EMF`；`EPS` 自动发现 `tools/`、Ghostscript、TeX Live、Poppler 或 Inkscape |
| **Selection-Only (`仅选中图形`)** | Exports only selected shapes/sub-panels as true vector or high-DPI bitmap via `SlideSelectionScope` without touching the Windows Clipboard or dirtying `Saved` state | **局部选中图形直出**：框选子图即可直出真矢量或高 DPI 位图，不污染系统剪贴板、不新建临时幻灯片、不破坏文档保存状态 |
| **8-Bit Grayscale (`黑白灰度`)** | True `Format8bppIndexed` ITU-R BT.601 grayscale output for LZW `TIFF` and `PNG` | **8 位黑白灰度**：针对 SEM 电镜图与黑白线条图生成真 8-bit 索引灰度 LZW `TIFF` / `PNG`，大幅缩减投稿体积并完整保留精确 DPI |
| **Dimension Check (`尺寸检查`)** | On-demand physical `mm` bounding size (with margin) + minimum font (`pt`) & line weight (`pt`) check for single/double-column figures | **物理尺寸与字号预检**：按需测算当前选区或整页导出后的物理毫米宽高、最小字号与线宽，直观对照期刊单栏/双栏规范 |
| **True-Vector Crop (`px`)** | Rewrites PDF `/CropBox` & `/MediaBox` and SVG `viewBox` with margins converted from pixels at 96 px/in (supports non-contiguous & hidden slides) | **原生矢量白边裁切**：支持 `px` 留白（矢量按 96 px/英寸换算）、非连续页与隐藏页保矢量导出；写入前核对实际页数，缺页时不覆盖目标文件 |
| **Exact DPI + Smooth UX** | Writes exact DPI headers (ceiling-patched PNG `pHYs` >= 300 DPI + LZW `TIFF`). When no folder is set, export writes to `ExportedFigures` beside the deck and persists all settings (UNC-safe) | **精确 DPI 与顺滑体验**：杜绝 96 DPI 与 299 DPI 截断误报；未设路径时自动写入文稿旁 `ExportedFigures`；全量配置自动持久化并兼容局域网 UNC 路径 |

---

## 04. Architecture

```text
ExportSlidesWithDPI
├── Models/
│   └── ExportOptions.cs           # 统一导出配置（格式/DPI/仅选中图形/黑白灰度/px留白/PDF拆分/透明底/命名模板）
├── Services/
│   ├── PageRangeParser.cs         # 页码范围解析与连续区间合并
│   ├── BoundingBoxDetector.cs     # LockBits 逐行扫描与归一化内容边界检测
│   ├── FileNameTemplateService.cs # 命名模板占位符解析（Figure/Scheme/Graphical_Abstract等）、补零与覆盖策略
│   ├── ExportReportService.cs     # 逐页导出状态报告（记录真矢量、PDF 栅格降级原因、跳过与失败）
│   ├── SlideSelectionScope.cs     # 无剪贴板污染选区隔离导出 + 单页/全文批量物理尺寸(mm)与字号线宽预检
│   ├── ImageExportService.cs      # 高 DPI 位图 + 8-bit 索引灰度 + PNG pHYs 精确写入 + TIFF LZW + 导出预览渲染
│   ├── VectorPdfService.cs        # 原生矢量 PDF + PdfSharp 矢量裁边 + 隐藏页保矢量 + 降级逐页记录
│   ├── VectorTranscodeService.cs  # 内置纯 C# PdfToSvg.NET (LocalFonts) + 原生 EMF + 多后端 EPS
│   ├── OutputFileService.cs       # UNC 路径兼容磁盘校验 + 原子 Staging/Commit 写入
│   └── SettingsService.cs         # Properties.Settings 全量配置持久化
├── UI/
│   ├── PagePicker.cs              # 指定页码与按需加载的缩略图
│   ├── ExportPreviewDialog.cs     # 多页预览与调整页码
│   ├── OfficeDialogs.cs           # Fluent 风格弹窗（命名规则/单页与全文尺寸检查/逐页导出报告/说明/关于）
│   └── FluentIconRenderer.cs      # 纯 GDI+ 32bpp ARGB Fluent 图标渲染
├── ProgressForm.cs                # 导出进度弹窗（关闭即取消）
├── Ribbon1.cs / Ribbon1.Range.cs / Ribbon1.Designer.cs
└── ../ExportSlidesWithDPI.Tests/  # 52 项确定性单元与验证测试（含模板命名、同批防覆盖、逐页报告、灰度 JPEG、精确 DPI 与纯净 SVG 校验）
```

---

## 05. Scope & Page-Range Examples

| Setting / Input | Meaning |
|---|---|
| `导出对象` = `仅选中图形` | Export only the currently selected shapes on the active slide (vector or high-DPI image) |
| `0` | Export the currently active slide |
| `1,3-5` | Export slide 1 and slides 3 to 5 (true vector preserved even for non-contiguous or hidden slides) |
| `all` | Export all slides in the presentation |

---

## 06. License

MIT License.  
Developed by **Sekking / groele**.
