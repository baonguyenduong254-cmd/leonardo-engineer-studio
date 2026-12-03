using System;
using System.Collections.Generic;
using System.Text;
using System.Text.RegularExpressions;
using System.Web.Script.Serialization;

namespace LeonardoEngineerStudio
{
    public class LayoutIssue
    {
        public string UniqueItemId { get; set; }
        public string SourcePreview { get; set; }
        public string TranslatedPreview { get; set; }
        public double SourceVisualWidth { get; set; }
        public double TranslatedVisualWidth { get; set; }
        public double ExpansionRatio { get; set; }
        public double SuggestedWidthFactor { get; set; }
        public int MaxTargetChars { get; set; }
        public string Severity { get; set; }
        public bool AutoAdjusted { get; set; }
    }

    public class LayoutAuditReport
    {
        public int TotalChecked { get; set; }
        public int OkCount { get; set; }
        public int TightCount { get; set; }
        public int OverflowCount { get; set; }
        public int AutoAdjustedCount { get; set; }
        public List<LayoutIssue> Issues { get; set; }
        public Dictionary<string, double> RecommendedWidthFactorByUniqueId { get; set; }

        public LayoutAuditReport()
        {
            TotalChecked = 0;
            OkCount = 0;
            TightCount = 0;
            OverflowCount = 0;
            AutoAdjustedCount = 0;
            Issues = new List<LayoutIssue>();
            RecommendedWidthFactorByUniqueId = new Dictionary<string, double>(StringComparer.OrdinalIgnoreCase);
        }
    }

    public static class LayoutBeautifier
    {
        private static readonly Regex FormatToken = new Regex(@"\[\[FMT_\d+\]\]");
        private static readonly Regex LineBreak = new Regex(@"\[\[BR\]\]|\\[Pp]|\r\n?|\n");
        private const string NarrowCharacters = "il1I.:;-'";

        public static double EstimateVisualWidth(string text)
        {
            if (string.IsNullOrEmpty(text))
                return 0.0;

            double maxWidth = 0.0;
            string cleaned = FormatToken.Replace(text, string.Empty);
            string[] lines = LineBreak.Split(cleaned);
            for (int l = 0; l < lines.Length; l++)
            {
                string line = lines[l];
                double width = 0.0;
                for (int i = 0; i < line.Length; i++)
                {
                    char c = line[i];
                    if (c >= 0x2E80)
                        width += 1.65;
                    else if (NarrowCharacters.IndexOf(c) >= 0)
                        width += 0.52;
                    else if (c == ' ')
                        width += 0.45;
                    else if (char.IsUpper(c))
                        width += 1.08;
                    else
                        width += 0.92;
                }

                maxWidth = Math.Max(maxWidth, width);
            }

            return maxWidth;
        }

        public static LayoutAuditReport AnalyzeTranslations(
            List<UniqueTranslationItem> items, List<ExtractedOccurrence> occurrences)
        {
            LayoutAuditReport report = new LayoutAuditReport();
            if (items == null)
                return report;

            for (int i = 0; i < items.Count; i++)
            {
                UniqueTranslationItem item = items[i];
                if (item == null || (item.Status != "translated" &&
                    item.Status != "cached" && item.Status != "edited"))
                    continue;

                string sourceText = item.SourceProtected ?? item.SourceDisplay ?? string.Empty;
                string translatedText = item.TranslatedProtected ?? string.Empty;
                double sourceWidth = EstimateVisualWidth(sourceText);
                double translatedWidth = EstimateVisualWidth(translatedText);
                double ratio = translatedWidth / Math.Max(3.5, sourceWidth);

                LayoutIssue issue = new LayoutIssue();
                issue.UniqueItemId = item.Id;
                issue.SourcePreview = TextProtector.ToDisplayPreview(sourceText);
                issue.TranslatedPreview = TextProtector.ToDisplayPreview(translatedText);
                issue.SourceVisualWidth = Math.Round(sourceWidth, 2);
                issue.TranslatedVisualWidth = Math.Round(translatedWidth, 2);
                issue.ExpansionRatio = Math.Round(ratio, 2);

                if (ratio <= 1.08)
                {
                    issue.Severity = "ok";
                    issue.SuggestedWidthFactor = 1.0;
                    report.OkCount++;
                }
                else if (ratio <= 1.38)
                {
                    issue.Severity = "tight";
                    issue.SuggestedWidthFactor = Math.Max(0.65, Math.Round(0.96 / ratio, 2));
                    issue.AutoAdjusted = true;
                    report.TightCount++;
                }
                else
                {
                    issue.Severity = "overflow";
                    issue.SuggestedWidthFactor = 0.62;
                    issue.MaxTargetChars = Math.Max(8, (int)Math.Floor(sourceWidth * 1.18 / 0.90));
                    issue.AutoAdjusted = true;
                    report.OverflowCount++;
                }

                if (issue.AutoAdjusted)
                    report.AutoAdjustedCount++;
                if (issue.SuggestedWidthFactor < 0.99 && !string.IsNullOrEmpty(issue.UniqueItemId))
                    report.RecommendedWidthFactorByUniqueId[issue.UniqueItemId] = issue.SuggestedWidthFactor;

                report.Issues.Add(issue);
                report.TotalChecked++;
            }

            report.Issues.Sort(delegate(LayoutIssue left, LayoutIssue right)
            {
                return right.ExpansionRatio.CompareTo(left.ExpansionRatio);
            });

            return report;
        }

        public static string BuildAiShortenPrompt(
            List<LayoutIssue> issues, Dictionary<string, UniqueTranslationItem> uniqueById,
            string targetLang)
        {
            if (issues == null || uniqueById == null)
                return string.Empty;

            List<Dictionary<string, object>> entries = new List<Dictionary<string, object>>();
            for (int i = 0; i < issues.Count; i++)
            {
                LayoutIssue issue = issues[i];
                UniqueTranslationItem item;
                if (issue == null || issue.Severity != "overflow" || string.IsNullOrEmpty(issue.UniqueItemId) ||
                    !uniqueById.TryGetValue(issue.UniqueItemId, out item) || item == null)
                    continue;

                Dictionary<string, object> row = new Dictionary<string, object>();
                row["id"] = issue.UniqueItemId;
                row["source"] = item.SourceProtected ?? string.Empty;
                row["translation"] = item.TranslatedProtected ?? string.Empty;
                row["max_chars"] = issue.MaxTargetChars;
                entries.Add(row);

                if (entries.Count == 40)
                    break;
            }

            if (entries.Count == 0)
                return string.Empty;

            JavaScriptSerializer serializer = new JavaScriptSerializer();
            serializer.MaxJsonLength = int.MaxValue;
            StringBuilder prompt = new StringBuilder();
            prompt.Append("Condense ONLY the supplied overflowing engineering translations in ").Append(targetLang);
            prompt.AppendLine(" so each translation fits cleanly inside CAD drawing boxes (at or below max_chars characters).");
            prompt.AppendLine("Preserve exact engineering meaning, preserve all [[KEEP_xx]], [[FMT_xx]], and [[BR]] tokens verbatim, and keep every id unchanged.");
            prompt.AppendLine("Return ONLY ONE fenced ```json code block:");
            prompt.AppendLine("```json");
            prompt.AppendLine("[{\"id\":\"...\",\"translation\":\"...\"}]");
            prompt.AppendLine("```");
            prompt.AppendLine();
            prompt.AppendLine("Input JSON:");
            prompt.Append(serializer.Serialize(entries));
            return prompt.ToString();
        }
    }
}
