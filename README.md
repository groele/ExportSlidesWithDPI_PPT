<div align="center">

# ExportSlidesWithDPI_PPT

**面向论文图件与学术展示的 PowerPoint 真矢量 & 高 DPI 幻灯片导出插件（v8.0.1）**  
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

**ExportSlidesWithDPI_PPT（v8.0.1）** 采用克制、原生的 PowerPoint Fluent 功能区，内置零外部依赖的 **PDF / SVG / EMF 真矢量导出引擎**（SVG 采用 `LocalFonts` 纯净本地字体映射，无缝兼容 Adobe Illustrator 与 Word）、无剪贴板污染的 **仅选中图形导出**、面向电镜/黑白线图的 **8-bit 黑白灰度无损压缩**、**导出预览**、**模板化文件命名与覆盖策略**、支持单页与全文批量跳转的 **物理尺寸与字号预检（尺寸检查）**、**逐页导出报告**，以及精确 DPI 文件头写入。点击「导出」时若未设目录，会自动使用文稿旁 `ExportedFigures`（少打扰，无需弹窗选夹）；「保存位置 / 另存为」仍可显式指定路径。

---

## 02. Ribbon Layout (v8.0.1 · Fluent)

| Ribbon Module | Controls & Workflow | 模块定位与说明 |
|---|---|---|
| **目录与导出** | `选择文件夹` · `导出` · `打开目录` · `导出预览` · `定位最近导出`（下拉：`复制文件路径` / `复制文件` / `查看导出报告`） | 目录与一键导出同组；首次导出自动落到 `ExportedFigures`，支持写前预览、一键定位、复制与查报告 |
| **指定路径** | `另存为` | 独立成组：指定文件名/路径后立即导出 |
| **输出参数** | `导出格式` · `位图精度`（框内 `DPI`）· `页码范围` | 支持 `0` / `all` / `1-3,5`；矢量格式自动置灰 DPI |
| **范围与裁剪** | `导出对象` · `白边裁剪` · `四周留白` | 局部选区直出；留白数值按「留白单位」解释，支持 `px` / `mm` / `in` / `pt`，矢量按 `96 px/英寸` 换算 |
| **辅助工具** | `尺寸检查` · `转为灰度` · `使用透明背景` · `PDF 按页拆分` | 支持全文批量检查与问题页跳转，导出开关直接平铺、一目了然 |
| **偏好与帮助** | `命名规则` · `文件名追加时间戳` · `留白单位` · `帮助`（`使用说明` / `关于插件`） | 低频偏好设置与说明文档独立成组，减少主操作区干扰 |

---

## 03. Key Capabilities (v8.0.1)

| Capability | What it does | 中文说明 |
|---|---|---|
| **True-Vector `PDF` / `SVG` / `EMF` / `EPS`** | Built-in pure C# `PDF`, `SVG` (`PdfToSvg.NET` with `LocalFonts` — zero `data:font/woff` bloat, clean editable fonts in Illustrator & Word), native `EMF`, and multi-backend `EPS` | **开箱即用真矢量**：内置纯 C# 直出 `PDF`、`SVG`（`LocalFonts` 保留 `Arial` 等纯净可编辑系统字体，杜绝 WOFF Base64 膨胀与 AI 乱码）、原生 `EMF`；`EPS` 自动发现 `tools/`、Ghostscript、TeX Live、Poppler 或 Inkscape |
| **Selection-Only (`仅选中图形`)** | Exports only selected shapes/sub-panels as true vector or high-DPI bitmap via `SlideSelectionScope` without touching the Windows Clipboard or dirtying `Saved` state | **局部选中图形直出**：框选子图即可直出真矢量或高 DPI 位图，不污染系统剪贴板、不新建临时幻灯片、不破坏文档保存状态 |
| **8-Bit Grayscale (`黑白灰度`)** | True `Format8bppIndexed` ITU-R BT.601 grayscale output for LZW `TIFF` and `PNG` | **8 位黑白灰度**：针对 SEM 电镜图与黑白线条图生成真 8-bit 索引灰度 LZW `TIFF` / `PNG`，大幅缩减投稿体积并完整保留精确 DPI |
| **Dimension Check (`尺寸检查`)** | On-demand physical `mm` bounding size (with margin) + minimum font (`pt`) & line weight (`pt`) check for single/double-column figures | **物理尺寸与字号预检**：按需测算当前选区或整页导出后的物理毫米宽高、最小字号与线宽，直观对照期刊单栏/双栏规范 |
| **True-Vector Crop (`px`)** | Rewrites PDF `/CropBox` & `/MediaBox` and SVG `viewBox` with margins converted from pixels at 96 px/in (supports non-contiguous & hidden slides) | **原生矢量白边裁切**：支持 `px` 留白（矢量按 96 px/英寸换算）、非连续页与隐藏页保矢量导出；若遇极端栅格降级主动弹窗告知 |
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
│   ├── OfficeDialogs.cs           # Fluent 风格弹窗（导出预览/命名规则/单页与全文尺寸检查/逐页导出报告/说明/关于）
│   └── FluentIconRenderer.cs      # 纯 GDI+ 32bpp ARGB Fluent 图标渲染
├── ProgressForm.cs                # 导出进度弹窗（关闭即取消）
├── Ribbon1.cs / Ribbon1.Designer.cs
└── ../ExportSlidesWithDPI.Tests/  # 29 项确定性单元与验证测试（含模板命名、同批防覆盖、逐页报告、灰度 JPEG、精确 DPI 与纯净 SVG 校验）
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
