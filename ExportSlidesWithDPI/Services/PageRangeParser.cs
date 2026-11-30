using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;

namespace ExportSlidesWithDPIDoing.Services
{
    public static class PageRangeParser
    {
        private static readonly Regex RangePattern = new Regex(@"^(\d+(-\d+)?)(,\s*\d+(-\d+)?)*$", RegexOptions.Compiled);

        public static bool Validate(string input)
        {
            if (string.IsNullOrWhiteSpace(input))
                return false;

            string trimmed = input.Trim().ToLowerInvariant();
            if (trimmed == "all" || trimmed == "0")
                return true;

            return RangePattern.IsMatch(trimmed);
        }

        public static List<int> Parse(string input, int maxPages, Func<int> getCurrentSlideIndex)
        {
            List<string> omitted;
            return Parse(input, maxPages, getCurrentSlideIndex, out omitted);
        }

        public static List<int> Parse(
            string input,
            int maxPages,
            Func<int> getCurrentSlideIndex,
            out List<string> omittedTokens)
        {
            omittedTokens = new List<string>();
            var pages = new HashSet<int>();
            if (maxPages <= 0 || string.IsNullOrWhiteSpace(input))
                return new List<int>();

            string trimmed = input.Trim().ToLowerInvariant();

            if (trimmed == "all")
            {
                for (int i = 1; i <= maxPages; i++)
                    pages.Add(i);
                return pages.OrderBy(p => p).ToList();
            }

            if (trimmed == "0")
            {
                int current = TryCurrentSlide(getCurrentSlideIndex, maxPages);
                if (current >= 1)
                    return new List<int> { current };
                omittedTokens.Add("0");
                return new List<int>();
            }

            if (!RangePattern.IsMatch(trimmed))
                return new List<int>();

            foreach (string part in trimmed.Split(','))
            {
                string range = part.Trim();
                if (string.IsNullOrEmpty(range))
                    continue;

                if (range.Contains("-"))
                {
                    string[] bounds = range.Split('-');
                    if (bounds.Length != 2)
                    {
                        omittedTokens.Add(range);
                        continue;
                    }

                    int start;
                    int end;
                    if (!int.TryParse(bounds[0], out start) || !int.TryParse(bounds[1], out end))
                    {
                        omittedTokens.Add(range);
                        continue;
                    }

                    if (start > end)
                    {
                        int tmp = start;
                        start = end;
                        end = tmp;
                    }

                    bool outside = start < 1 || end > maxPages || start > maxPages || end < 1;
                    int clampedStart = Math.Max(1, start);
                    int clampedEnd = Math.Min(maxPages, end);
                    if (clampedStart > clampedEnd)
                    {
                        omittedTokens.Add(range);
                        continue;
                    }

                    for (int i = clampedStart; i <= clampedEnd; i++)
                        pages.Add(i);
                    if (outside)
                        omittedTokens.Add(range + "（超出部分）");
                }
                else
                {
                    int page;
                    if (!int.TryParse(range, out page))
                    {
                        omittedTokens.Add(range);
                        continue;
                    }

                    if (page == 0)
                    {
                        int current = TryCurrentSlide(getCurrentSlideIndex, maxPages);
                        if (current >= 1)
                            pages.Add(current);
                        else
                            omittedTokens.Add("0");
                    }
                    else if (page >= 1 && page <= maxPages)
                    {
                        pages.Add(page);
                    }
                    else
                    {
                        omittedTokens.Add(range);
                    }
                }
            }

            return pages.OrderBy(p => p).ToList();
        }

        private static int TryCurrentSlide(Func<int> getCurrentSlideIndex, int maxPages)
        {
            if (getCurrentSlideIndex == null || maxPages <= 0)
                return 0;

            try
            {
                int current = getCurrentSlideIndex();
                if (current >= 1 && current <= maxPages)
                    return current;
            }
            catch
            {
                // Ignore COM view access failure when no active slide view exists.
            }

            return 0;
        }

        public static List<Tuple<int, int>> ToContiguousRanges(IList<int> pages)
        {
            var result = new List<Tuple<int, int>>();
            if (pages == null || pages.Count == 0)
                return result;

            int start = pages[0];
            int end = start;
            for (int i = 1; i < pages.Count; i++)
            {
                if (pages[i] == end + 1)
                {
                    end = pages[i];
                    continue;
                }
                result.Add(Tuple.Create(start, end));
                start = end = pages[i];
            }
            result.Add(Tuple.Create(start, end));
            return result;
        }
    }
}
