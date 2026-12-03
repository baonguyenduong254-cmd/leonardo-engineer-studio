using System;
using System.Collections.Generic;
using System.Text;
using System.Text.RegularExpressions;
using System.Web.Script.Serialization;

namespace LeonardoEngineerStudio
{
    public static class PromptComposer
    {
        public static string DefaultSystemPrompt()
        {
            StringBuilder sb = new StringBuilder();
            sb.AppendLine("You are a senior engineering CAD drawing translator inside Leonardo Engineer Studio.");
            sb.AppendLine("STRICT PRESERVATION RULES:");
            sb.AppendLine("1. You will receive a JSON array of objects: [{\"id\": \"T0001\", \"text\": \"...\"}, ...].");
            sb.AppendLine("2. Translate EVERY item accurately into the target language while keeping engineering meaning exact.");
            sb.AppendLine("3. NEVER translate, modify, split, reorder, or delete any protected token like [[KEEP_01]], [[FMT_01]], or [[BR]]. Keep them verbatim in the appropriate grammatical position.");
            sb.AppendLine("4. Keep numbers, units (mm, m, kN, MPa), standard codes, and punctuation intact.");
            sb.AppendLine("5. Keep CAD text concise so it fits inside drawing frames and leader callouts.");
            sb.AppendLine("6. Return ONLY ONE fenced ```json code block containing a JSON array of [{\"id\": \"T0001\", \"translation\": \"...\"}] for ALL input IDs, with no omitted items and no commentary outside the JSON block.");
            sb.AppendLine("7. When translating into Vietnamese or English, replace full-width CJK punctuation (、 ， ； ： 。 （ ）) with standard ASCII punctuation (. , ; : . ( )).");
            return sb.ToString().Trim();
        }

        public static string GetDomainHint(string preset)
        {
            string p = (preset ?? "").Trim().ToLowerInvariant();
            if (p == "structural" || p == "kết cấu")
            {
                return "Domain: Structural Engineering (bê tông cốt thép, dầm, cột, sàn, móng, vách, thép hình, TCVN 5574).";
            }
            if (p == "architectural" || p == "kiến trúc")
            {
                return "Domain: Architecture & Interior (mặt bằng, mặt cắt, hoàn thiện, cửa đi/cửa sổ, vật liệu, cao độ).";
            }
            if (p == "mep")
            {
                return "Domain: MEP / HVAC / Electrical / Plumbing (ống gió, cấp thoát nước, PCCC, tủ điện, van, bơm).";
            }
            if (p == "mechanical" || p == "cơ khí")
            {
                return "Domain: Mechanical & Manufacturing (dung sai, độ nhám, mối hàn, bulông, chi tiết máy, lắp ghép).";
            }
            if (p == "infrastructure" || p == "hạ tầng")
            {
                return "Domain: Civil Infrastructure & Roads (san nền, thoát nước mưa/thải, mặt đường, hố ga, taluy).";
            }
            return "Domain: General Engineering CAD.";
        }

        public static string BuildBatchPrompt(List<UniqueTranslationItem> batch, StudioSettings settings, int batchNumber, int totalBatches)
        {
            return BuildBatchPrompt(batch, settings, batchNumber, totalBatches, "");
        }

        public static string BuildBatchPrompt(List<UniqueTranslationItem> batch, StudioSettings settings, int batchNumber, int totalBatches, string fileName)
        {
            StringBuilder sb = new StringBuilder();
            sb.AppendLine("[PRESERVATION SYSTEM PROMPT]");
            sb.AppendLine(string.IsNullOrWhiteSpace(settings.SystemPrompt) ? DefaultSystemPrompt() : settings.SystemPrompt.Trim());
            sb.AppendLine();
            sb.AppendLine("[TRANSLATION TASK]");
            sb.AppendLine(string.Format("- Source Language: {0}", settings.SourceLang));
            sb.AppendLine(string.Format("- Target Language: {0}", settings.TargetLang));
            sb.AppendLine(string.Format("- {0}", GetDomainHint(settings.DomainPreset)));
            if (!string.IsNullOrWhiteSpace(settings.UserPrompt))
            {
                sb.AppendLine(string.Format("- Engineer Instructions: {0}", settings.UserPrompt.Trim()));
            }
            if (!string.IsNullOrWhiteSpace(fileName))
            {
                sb.AppendLine(string.Format("- Drawing File {0}/{1}: {2} ({3} items — 1 file = 1 batch). Translate ALL {3} IDs without skipping any.", batchNumber, totalBatches, fileName, batch.Count));
            }
            else
            {
                sb.AppendLine(string.Format("- Batch {0}/{1} ({2} items). Translate ALL {2} IDs without skipping any.", batchNumber, totalBatches, batch.Count));
            }
            sb.AppendLine();
            sb.AppendLine("[INPUT JSON]");
            sb.AppendLine("```json");

            List<Dictionary<string, string>> payload = new List<Dictionary<string, string>>(batch.Count);
            for (int i = 0; i < batch.Count; i++)
            {
                Dictionary<string, string> row = new Dictionary<string, string>();
                row["id"] = batch[i].Id;
                row["text"] = batch[i].SourceProtected;
                payload.Add(row);
            }

            JavaScriptSerializer ser = new JavaScriptSerializer();
            ser.MaxJsonLength = int.MaxValue;
            sb.AppendLine(ser.Serialize(payload));
            sb.AppendLine("```");
            return sb.ToString();
        }

        public static Dictionary<string, string> ParseAiJsonResponse(string rawResponse)
        {
            Dictionary<string, string> map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            if (string.IsNullOrWhiteSpace(rawResponse)) return map;

            List<string> candidates = new List<string>();

            // 1. Collect all ```json ... ``` or ``` ... ``` fenced blocks (prefer last valid one)
            MatchCollection fenced = Regex.Matches(rawResponse, @"```(?:json)?\s*([\s\S]*?)```", RegexOptions.IgnoreCase);
            for (int i = fenced.Count - 1; i >= 0; i--)
            {
                candidates.Add(fenced[i].Groups[1].Value.Trim());
            }

            // 2. Fallback: find outermost [ ... ] array in raw text
            int firstBracket = rawResponse.IndexOf('[');
            int lastBracket = rawResponse.LastIndexOf(']');
            if (firstBracket >= 0 && lastBracket > firstBracket)
            {
                candidates.Add(rawResponse.Substring(firstBracket, lastBracket - firstBracket + 1));
            }

            // 3. Fallback: whole string
            candidates.Add(rawResponse.Trim());

            JavaScriptSerializer ser = new JavaScriptSerializer();
            ser.MaxJsonLength = int.MaxValue;

            for (int c = 0; c < candidates.Count; c++)
            {
                string json = candidates[c];
                if (string.IsNullOrWhiteSpace(json)) continue;

                // Clean common trailing commas before ] or }
                string cleaned = Regex.Replace(json, @",\s*([\]\}])", "$1");

                try
                {
                    object parsed = ser.DeserializeObject(cleaned);
                    object[] arr = parsed as object[];
                    if (arr != null)
                    {
                        for (int k = 0; k < arr.Length; k++)
                        {
                            Dictionary<string, object> obj = arr[k] as Dictionary<string, object>;
                            if (obj == null) continue;
                            string id = GetAnyString(obj, "id", "ID", "key");
                            string tr = GetAnyString(obj, "translation", "translated", "text", "value", "vi");
                            if (!string.IsNullOrWhiteSpace(id) && tr != null)
                            {
                                map[id.Trim()] = tr;
                            }
                        }
                        if (map.Count > 0) return map;
                    }

                    // Also support {"T0001": "..."} object format
                    Dictionary<string, object> dict = parsed as Dictionary<string, object>;
                    if (dict != null)
                    {
                        foreach (KeyValuePair<string, object> kv in dict)
                        {
                            if (kv.Value != null)
                            {
                                map[kv.Key.Trim()] = kv.Value.ToString();
                            }
                        }
                        if (map.Count > 0) return map;
                    }
                }
                catch
                {
                }
            }

            return map;
        }

        public static bool ContainsAnyExpectedId(string rawResponse, List<UniqueTranslationItem> batch)
        {
            if (string.IsNullOrWhiteSpace(rawResponse) || batch == null || batch.Count == 0) return false;
            Dictionary<string, string> parsed = ParseAiJsonResponse(rawResponse);
            for (int i = 0; i < batch.Count; i++)
            {
                string id = batch[i].Id;
                if (string.IsNullOrEmpty(id)) continue;
                if (parsed.ContainsKey(id)) return true;
            }
            return false;
        }

        private static string GetAnyString(Dictionary<string, object> obj, params string[] keys)
        {
            for (int i = 0; i < keys.Length; i++)
            {
                object val;
                if (obj.TryGetValue(keys[i], out val) && val != null)
                {
                    return val.ToString();
                }
            }
            return null;
        }
    }
}
