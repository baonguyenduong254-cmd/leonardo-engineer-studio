using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;

namespace LeonardoEngineerStudio
{
    public static class TextProtector
    {
        private static readonly Regex MtextFontOrInlinePropRegex = new Regex(
            @"\\(?:[fF][^;]*;|[HWACQTS][^;]*;|p[^;]*;)|\\[\\{}]|\\[LlOoKk~]|%%[cCdDpP]|<>|[{}]",
            RegexOptions.Compiled);

        private static readonly Regex MtextLineBreakRegex = new Regex(
            @"\\[Pp]",
            RegexOptions.Compiled);

        private static readonly Regex TechCodeRegex = new Regex(
            @"(?:[ØΦφ]\s*\d+(?:\.\d+)?(?:\s*[@xX×]\s*\d+(?:\.\d+)?)*)|(?:\b(?:C\d{2,3}(?:/\d{2,3})?|M\d+(?:\.\d+)?|DN\d+|PN\d+|HRB\d+[EF]?|HPB\d+|Q\d{3}[A-E]?|SS\d{3}|A\d{2,3})\b)|(?:[±]\s*\d+(?:\.\d+)?)|(?:(?<![A-Za-z0-9])[+-]\d+\.\d{2,})",
            RegexOptions.Compiled);

        private static readonly Regex TokenCleanupRegex = new Regex(
            @"\[\[(?:FMT|KEEP)_\d+\]\]|\[\[BR\]\]",
            RegexOptions.Compiled);

        private static readonly Regex TokenFindRegex = new Regex(
            @"\[\[(?:FMT|KEEP)_\d+\]\]|\[\[BR\]\]",
            RegexOptions.Compiled);

        public static string Protect(
            string rawText,
            bool protectTechRegex,
            List<string> doNotTranslateTerms,
            out Dictionary<string, string> tokenMap)
        {
            Dictionary<string, string> map = new Dictionary<string, string>(StringComparer.Ordinal);
            tokenMap = map;
            if (string.IsNullOrEmpty(rawText)) return "";

            string working = rawText;

            // 1. Line breaks in MTEXT (\P or \p) -> [[BR]]
            if (MtextLineBreakRegex.IsMatch(working))
            {
                map["[[BR]]"] = "\\P";
                working = MtextLineBreakRegex.Replace(working, "[[BR]]");
            }

            int fmtCounter = 1;
            int keepCounter = 1;

            // 2. MTEXT formatting codes & AutoCAD symbols (%%c, <>, {\f...; etc.)
            working = MtextFontOrInlinePropRegex.Replace(working, delegate(Match m)
            {
                string key = string.Format("[[FMT_{0:D2}]]", fmtCounter++);
                map[key] = m.Value;
                return key;
            });

            // 3. Custom Do-Not-Translate terms (longest first to avoid partial overlap)
            if (doNotTranslateTerms != null && doNotTranslateTerms.Count > 0)
            {
                List<string> sorted = new List<string>();
                for (int i = 0; i < doNotTranslateTerms.Count; i++)
                {
                    string term = (doNotTranslateTerms[i] ?? "").Trim();
                    if (term.Length > 0) sorted.Add(term);
                }
                sorted.Sort(delegate(string a, string b)
                {
                    return b.Length.CompareTo(a.Length);
                });

                for (int i = 0; i < sorted.Count; i++)
                {
                    string term = sorted[i];
                    bool asciiWord = Regex.IsMatch(term, @"^[A-Za-z0-9_.\-]+$");
                    string pattern = asciiWord
                        ? @"(?<![A-Za-z0-9\[\]_])" + Regex.Escape(term) + @"(?![A-Za-z0-9\[\]_])"
                        : Regex.Escape(term);

                    Regex r = new Regex(pattern, RegexOptions.IgnoreCase);
                    working = r.Replace(working, delegate(Match m)
                    {
                        if (IsInsideToken(working, m.Index)) return m.Value;
                        string key = string.Format("[[KEEP_{0:D2}]]", keepCounter++);
                        map[key] = m.Value;
                        return key;
                    });
                }
            }

            // 4. Technical regex codes (diameters, concrete grades, rebar grades, elevations)
            if (protectTechRegex)
            {
                working = TechCodeRegex.Replace(working, delegate(Match m)
                {
                    if (IsInsideToken(working, m.Index)) return m.Value;
                    string key = string.Format("[[KEEP_{0:D2}]]", keepCounter++);
                    map[key] = m.Value;
                    return key;
                });
            }

            return working;
        }

        private static bool IsInsideToken(string text, int index)
        {
            int open = text.LastIndexOf("[[", index, StringComparison.Ordinal);
            if (open < 0) return false;
            int close = text.IndexOf("]]", open, StringComparison.Ordinal);
            return close < 0 || index < close + 2;
        }

        public static List<string> ParseDoNotTranslateList(string rawList)
        {
            List<string> list = new List<string>();
            if (string.IsNullOrWhiteSpace(rawList)) return list;
            string[] parts = rawList.Split(new char[] { ',', ';', '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries);
            for (int i = 0; i < parts.Length; i++)
            {
                string trimmed = parts[i].Trim();
                if (trimmed.Length > 0 && !list.Contains(trimmed))
                {
                    list.Add(trimmed);
                }
            }
            return list;
        }

        public static bool IsTranslatable(string protectedText)
        {
            if (string.IsNullOrWhiteSpace(protectedText)) return false;

            string stripped = TokenCleanupRegex.Replace(protectedText, " ");
            // Remove numbers, punctuation, common units when standing alone
            stripped = Regex.Replace(stripped, @"\b\d+(?:\.\d+)?\s*(?:mm|cm|m|km|kg|t|mpa|kpa|kn|kv|kw|hz|a|v|w|l|s|min|h|pcs|nos|ea|typ|ref|max|min)\b", " ", RegexOptions.IgnoreCase);
            stripped = Regex.Replace(stripped, @"[\d\s\p{P}\p{S}_]+", "");

            if (stripped.Length == 0) return false;

            // Skip single ASCII letter grid bubbles like "A", "B", "1A"
            if (stripped.Length == 1 && stripped[0] < 128) return false;

            return true;
        }

        public static string ToDisplayPreview(string rawOrProtected)
        {
            if (string.IsNullOrEmpty(rawOrProtected)) return "";
            string s = rawOrProtected.Replace("[[BR]]", " / ").Replace("\\P", " / ").Replace("\\p", " / ");
            s = Regex.Replace(s, @"\[\[FMT_\d+\]\]", "");
            return s.Trim();
        }

        public static bool ValidateAndRestore(
            string translatedProtected,
            Dictionary<string, string> tokenMap,
            out string restoredDxfText,
            out string warning)
        {
            warning = "";
            if (string.IsNullOrWhiteSpace(translatedProtected))
            {
                restoredDxfText = "";
                warning = "Empty translation";
                return false;
            }

            List<string> missing = new List<string>();
            if (tokenMap != null)
            {
                foreach (KeyValuePair<string, string> kv in tokenMap)
                {
                    if (!translatedProtected.Contains(kv.Key))
                    {
                        missing.Add(kv.Key);
                    }
                }
            }

            string result = translatedProtected;
            if (tokenMap != null)
            {
                foreach (KeyValuePair<string, string> kv in tokenMap)
                {
                    result = result.Replace(kv.Key, kv.Value);
                }
            }

            // Detect any stray/hallucinated tokens
            MatchCollection stray = TokenFindRegex.Matches(result);
            if (stray.Count > 0)
            {
                List<string> unknown = new List<string>();
                foreach (Match m in stray)
                {
                    unknown.Add(m.Value);
                }
                warning = "Unknown token(s): " + string.Join(", ", unknown.ToArray());
            }

            if (missing.Count > 0)
            {
                string missMsg = "Missing protected token(s): " + string.Join(", ", missing.ToArray());
                warning = string.IsNullOrEmpty(warning) ? missMsg : (warning + "; " + missMsg);
            }

            restoredDxfText = result;
            return missing.Count == 0;
        }
    }
}
