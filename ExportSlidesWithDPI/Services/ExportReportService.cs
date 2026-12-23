using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;

namespace ExportSlidesWithDPIDoing.Services
{
    public enum ExportPageStatus
    {
        SuccessVector = 0,
        SuccessVectorUncropped = 1,
        SuccessBitmap = 2,
        Skipped = 3,
        Failed = 4
    }

    public sealed class ExportPageRecord
    {
        public int SlideNumber { get; set; }
        public string OutputPath { get; set; }
        public string Format { get; set; }
        public ExportPageStatus Status { get; set; }
        public string ModeDescription { get; set; }
        public string Detail { get; set; }
    }

    public sealed class ExportReport
    {
        public DateTime CreatedAt { get; set; }
        public string OutputFolder { get; set; }
        public string Format { get; set; }
        public List<ExportPageRecord> Records { get; private set; }
        public string ReportFilePath { get; private set; }

        public ExportReport()
        {
            CreatedAt = DateTime.Now;
            Records = new List<ExportPageRecord>();
        }

        public int WrittenFileCount
        {
            get
            {
                return Records.Where(r => r.Status != ExportPageStatus.Skipped && r.Status != ExportPageStatus.Failed &&
                    !string.IsNullOrWhiteSpace(r.OutputPath)).Select(r => r.OutputPath).Distinct(StringComparer.OrdinalIgnoreCase).Count();
            }
        }

        public bool HasUncroppedVector
        {
            get { return Records.Any(r => r.Status == ExportPageStatus.SuccessVectorUncropped); }
        }

        public bool HasFailures
        {
            get { return Records.Any(r => r.Status == ExportPageStatus.Failed); }
        }

        public bool HasSkipped
        {
            get { return Records.Any(r => r.Status == ExportPageStatus.Skipped); }
        }

        public string FormatTextReport()
        {
            var sb = new StringBuilder();
            sb.AppendLine("=== ExportSlidesWithDPI 导出报告 ===");
            sb.AppendLine("导出时间: " + CreatedAt.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture));
            sb.AppendLine("实际写入文件数: " + WrittenFileCount);
            sb.AppendLine("目标格式: " + (Format ?? string.Empty).ToUpperInvariant());
            sb.AppendLine("输出目录: " + (OutputFolder ?? string.Empty));
            sb.AppendLine(string.Format(
                CultureInfo.InvariantCulture,
                "总页数: {0} | 真矢量: {1} | 未裁切矢量: {2} | 位图: {3} | 跳过: {4} | 失败: {5}",
                Records.Count,
                Records.Count(r => r.Status == ExportPageStatus.SuccessVector),
                Records.Count(r => r.Status == ExportPageStatus.SuccessVectorUncropped),
                Records.Count(r => r.Status == ExportPageStatus.SuccessBitmap),
                Records.Count(r => r.Status == ExportPageStatus.Skipped),
                Records.Count(r => r.Status == ExportPageStatus.Failed)));
            sb.AppendLine();

            foreach (ExportPageRecord r in Records)
            {
                string fileName = string.IsNullOrEmpty(r.OutputPath) ? "-" : Path.GetFileName(r.OutputPath);
                string line = string.Format(
                    CultureInfo.InvariantCulture,
                    "[第 {0} 页] {1} | 文件: {2}",
                    r.SlideNumber,
                    r.ModeDescription ?? r.Status.ToString(),
                    fileName);
                if (!string.IsNullOrWhiteSpace(r.Detail))
                    line += " | 说明: " + r.Detail;
                sb.AppendLine(line);
            }

            return sb.ToString();
        }

        public string SaveToFolder(string folderPath)
        {
            if (string.IsNullOrWhiteSpace(folderPath))
                return null;

            Directory.CreateDirectory(folderPath);
            string fileName = "ExportReport_" + CreatedAt.ToString("yyyyMMdd_HHmmss", CultureInfo.InvariantCulture) + ".txt";
            string fullPath = Path.Combine(folderPath, fileName);
            File.WriteAllText(fullPath, FormatTextReport(), new UTF8Encoding(true));
            ReportFilePath = fullPath;
            return fullPath;
        }
    }
}
