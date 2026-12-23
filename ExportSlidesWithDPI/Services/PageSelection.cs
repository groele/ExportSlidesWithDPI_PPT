using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;
using ExportSlidesWithDPIDoing.Models;

namespace ExportSlidesWithDPIDoing.Services
{
    // A draft never mutates the saved export range. Only the dialog's OK result is committed.
    public sealed class PageSelection
    {
        private readonly int total;
        private readonly int[] original;
        private int[] lastValid;
        private int anchor;
        public int[] Pages { get; private set; }
        public bool CanApply { get; private set; }
        public string Feedback { get; private set; }
        public string Text { get { return Compact(Pages); } }

        public PageSelection(int total, IEnumerable<int> initial)
        {
            if (total < 1) throw new ArgumentOutOfRangeException("total");
            this.total = total;
            original = initial.Where(i => i > 0 && i <= total).Distinct().OrderBy(i => i).ToArray();
            Restore();
        }

        public static string Compact(IList<int> pages)
        {
            return string.Join(",", PageRangeParser.ToContiguousRanges(pages).Select(r =>
                r.Item1 == r.Item2 ? r.Item1.ToString() : r.Item1 + "-" + r.Item2));
        }

        public static string Describe(IList<int> pages)
        {
            if (pages.Count == 0) return "未选择页面";
            var text = pages.Count > 12 ? Compact(pages).Replace(",", "、").Replace("-", "–") : string.Join("、", pages);
            return text.Length > 40 ? "已选 " + pages.Count + " 页" : "第 " + text + " 页";
        }

        public static int FileCount(ExportOptions options, int count)
        {
            return count < 1 ? 0 : options.ExportSelectionOnly || (options.Format == "pdf" && !options.PdfSplitPerSlide) ? 1 : count;
        }

        public void Edit(string raw)
        {
            anchor = 0;
            string input = Regex.Replace((raw ?? "").Trim(), "[０-９]", m => ((char)(m.Value[0] - '０' + '0')).ToString());
            input = Regex.Replace(Regex.Replace(input, "[，、;；]", ","), "[–—－至~～]", "-");
            input = Regex.Replace(input, @"\s*([,-])\s*", "$1");
            if (input.Length == 0) { Clear(); return; }
            var tokens = input.Split(',');
            var selected = new SortedSet<int>();
            bool duplicate = false;
            for (int i = 0; i < tokens.Length; i++)
            {
                string token = tokens[i];
                if (i == tokens.Length - 1 && (token == "" || Regex.IsMatch(token, @"^[0-9]+-$")))
                {
                    Invalid(token == "" ? "请继续输入下一页。" : "请继续输入结束页。");
                    if (selected.Count >= lastValid.Length) Pages = selected.ToArray();
                    return;
                }
                var pair = token.Split('-');
                int from, to;
                if (pair.Length > 2 || !int.TryParse(pair[0], out from) || !int.TryParse(pair[pair.Length - 1], out to)
                    || !Regex.IsMatch(token, @"^[0-9]+(-[0-9]+)?$"))
                {
                    Invalid(token == "" ? "两个逗号之间缺少页码。" : "无法识别「" + token + "」，试试 1,3-5。");
                    return;
                }
                if (from < 1 || to < 1 || from > total || to > total)
                {
                    Invalid("「" + token + "」超出范围，请填写 1 至 " + total + " 之间的页码。");
                    return;
                }
                if (from > to) { Invalid("起始页不能大于结束页，请改成 " + to + "-" + from + "。"); return; }
                for (int page = from; page <= to; page++) duplicate |= !selected.Add(page);
            }
            Set(selected);
            if (duplicate) Feedback = "已合并重复页。" + Feedback;
        }

        private void Invalid(string message)
        {
            Pages = lastValid;
            CanApply = false;
            Feedback = message + (Pages.Length > 0 ? " 暂保留高亮页。" : "");
        }

        private void Set(IEnumerable<int> pages)
        {
            Pages = lastValid = pages.ToArray();
            CanApply = Pages.Length > 0;
            Feedback = CanApply ? (Pages.Length <= 10 ? "将导出" + Describe(Pages) + "。" :
                "已选 " + Pages.Length + " 页，按文稿顺序导出。") : "点击缩略图选页，或在上方填写页码。";
        }

        public void Toggle(int page, bool shift)
        {
            if (page < 1 || page > total) return;
            var set = new SortedSet<int>(Pages);
            if (shift && anchor > 0)
                for (int i = Math.Min(page, anchor); i <= Math.Max(page, anchor); i++) set.Add(i);
            else if (!set.Add(page)) set.Remove(page);
            anchor = page;
            Set(set);
        }
        public void Remove(int page) { anchor = 0; Set(Pages.Where(i => i != page)); }
        public void Restore() { anchor = 0; Set(original); }
        public void All() { anchor = 0; Set(Enumerable.Range(1, total)); }
        public void Clear() { anchor = 0; Set(new int[0]); }
        public void Invert() { anchor = 0; Set(Enumerable.Range(1, total).Except(Pages)); }
    }
}
