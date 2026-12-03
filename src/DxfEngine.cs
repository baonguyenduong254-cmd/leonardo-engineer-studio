using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;

namespace LeonardoEngineerStudio
{
    public class DxfPair
    {
        public int Code { get; set; }
        public string Value { get; set; }

        public DxfPair(int code, string value)
        {
            Code = code;
            Value = value;
        }
    }

    public class DxfScanResult
    {
        public List<ExtractedOccurrence> Occurrences { get; set; }
        public List<string> DiscoveredLayers { get; set; }
        public int TotalTextEntities { get; set; }

        public DxfScanResult()
        {
            Occurrences = new List<ExtractedOccurrence>();
            DiscoveredLayers = new List<string>();
        }
    }

    public static class DxfEngine
    {
        public const string BilingualLayerName = "LES_TRANSLATION";

        public static List<DxfPair> ParseDxf(string path)
        {
            byte[] bytes = File.ReadAllBytes(path);
            Encoding enc = DetectEncoding(bytes);
            string content = enc.GetString(bytes);
            if (content.Length > 0 && content[0] == '\uFEFF')
            {
                content = content.Substring(1);
            }

            string[] lines = content.Split(new string[] { "\r\n", "\n", "\r" }, StringSplitOptions.None);
            List<DxfPair> pairs = new List<DxfPair>(lines.Length / 2 + 16);

            for (int i = 0; i + 1 < lines.Length; i += 2)
            {
                string codeLine = lines[i].Trim();
                int code;
                if (!int.TryParse(codeLine, NumberStyles.Integer, CultureInfo.InvariantCulture, out code))
                {
                    continue;
                }
                pairs.Add(new DxfPair(code, lines[i + 1]));
            }
            return pairs;
        }

        private static Encoding DetectEncoding(byte[] bytes)
        {
            try
            {
                UTF8Encoding strictUtf8 = new UTF8Encoding(false, true);
                strictUtf8.GetString(bytes);
                return strictUtf8;
            }
            catch
            {
                return Encoding.Default;
            }
        }

        public static void WriteDxf(string path, List<DxfPair> pairs)
        {
            string dir = Path.GetDirectoryName(path);
            if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
            {
                Directory.CreateDirectory(dir);
            }

            using (StreamWriter sw = new StreamWriter(path, false, new UTF8Encoding(false)))
            {
                sw.NewLine = "\r\n";
                for (int i = 0; i < pairs.Count; i++)
                {
                    sw.WriteLine(pairs[i].Code.ToString(CultureInfo.InvariantCulture).PadLeft(3));
                    sw.WriteLine(pairs[i].Value ?? "");
                }
            }
        }

        public static DxfScanResult ScanDxf(
            string dxfPath,
            string fileId,
            StudioSettings settings)
        {
            List<DxfPair> pairs = ParseDxf(dxfPath);
            DxfScanResult result = new DxfScanResult();
            HashSet<string> layerSet = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            Dictionary<string, int> layerColors = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            HashSet<string> excludeLayerSet = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            if (settings.ExcludeLayers != null)
            {
                for (int i = 0; i < settings.ExcludeLayers.Count; i++)
                {
                    string l = (settings.ExcludeLayers[i] ?? "").Trim();
                    if (l.Length > 0) excludeLayerSet.Add(l);
                }
            }

            List<string> doNotTranslate = TextProtector.ParseDoNotTranslateList(settings.DoNotTranslateList);

            string currentSection = "";
            string currentBlock = "";
            int iPair = 0;

            while (iPair < pairs.Count)
            {
                DxfPair p = pairs[iPair];
                if (p.Code == 0 && p.Value == "SECTION" && iPair + 1 < pairs.Count && pairs[iPair + 1].Code == 2)
                {
                    currentSection = pairs[iPair + 1].Value.Trim().ToUpperInvariant();
                    iPair += 2;
                    continue;
                }
                if (p.Code == 0 && p.Value == "ENDSEC")
                {
                    currentSection = "";
                    currentBlock = "";
                    iPair++;
                    continue;
                }

                // Collect layers from TABLES -> LAYER as well
                if (currentSection == "TABLES" && p.Code == 0 && p.Value == "LAYER")
                {
                    int end = FindEntityEnd(pairs, iPair + 1);
                    string lname = "";
                    int lcolor = 7;
                    for (int k = iPair + 1; k < end; k++)
                    {
                        if (pairs[k].Code == 2)
                        {
                            lname = pairs[k].Value.Trim();
                        }
                        else if (pairs[k].Code == 62)
                        {
                            int parsedColor;
                            if (int.TryParse(pairs[k].Value.Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out parsedColor))
                            {
                                lcolor = Math.Abs(parsedColor);
                            }
                        }
                    }
                    if (lname.Length > 0)
                    {
                        layerSet.Add(lname);
                        layerColors[lname] = lcolor;
                    }
                    iPair = end;
                    continue;
                }

                if (currentSection == "BLOCKS" && p.Code == 0 && p.Value == "BLOCK")
                {
                    int end = FindEntityEnd(pairs, iPair + 1);
                    for (int k = iPair + 1; k < end; k++)
                    {
                        if (pairs[k].Code == 2)
                        {
                            currentBlock = pairs[k].Value.Trim();
                            break;
                        }
                    }
                    iPair = end;
                    continue;
                }
                if (currentSection == "BLOCKS" && p.Code == 0 && p.Value == "ENDBLK")
                {
                    currentBlock = "";
                    iPair = FindEntityEnd(pairs, iPair + 1);
                    continue;
                }

                if ((currentSection == "ENTITIES" || currentSection == "BLOCKS") && p.Code == 0)
                {
                    string entType = p.Value.Trim().ToUpperInvariant();
                    int end = FindEntityEnd(pairs, iPair + 1);

                    // Ignore modelspace/paperspace pseudo-blocks if they duplicate ENTITIES?
                    // In DXF, *Model_Space / *Paper_Space block definitions have no entities; ENTITIES holds them.
                    string layer = GetEntityLayer(pairs, iPair + 1, end);
                    if (!string.IsNullOrEmpty(layer))
                    {
                        layerSet.Add(layer);
                    }

                    bool isExcludedLayer = !string.IsNullOrEmpty(layer) && excludeLayerSet.Contains(layer);
                    bool isBilingualLayer = string.Equals(layer, BilingualLayerName, StringComparison.OrdinalIgnoreCase);

                    if (!isBilingualLayer && IsSupportedTextEntity(entType))
                    {
                        string rawText = ExtractEntityText(pairs, iPair, end, entType);
                        if (!string.IsNullOrEmpty(rawText))
                        {
                            result.TotalTextEntities++;
                            if (!isExcludedLayer)
                            {
                                Dictionary<string, string> tokenMap;
                                string prot = TextProtector.Protect(
                                    rawText,
                                    settings.ExcludeRegexEnabled,
                                    doNotTranslate,
                                    out tokenMap);

                                if (TextProtector.IsTranslatable(prot))
                                {
                                    ExtractedOccurrence occ = new ExtractedOccurrence();
                                    occ.FileId = fileId;
                                    occ.EntityIndex = iPair;
                                    occ.EntityHandle = GetEntityHandle(pairs, iPair + 1, end);
                                    occ.EntityType = entType;
                                    occ.Layer = string.IsNullOrEmpty(layer) ? "0" : layer;
                                    occ.BlockName = currentBlock;
                                    occ.Section = currentSection;
                                    occ.RawText = rawText;
                                    occ.ProtectedText = prot;
                                    occ.TokenMap = tokenMap;
                                    PopulateSpatialAndColor(pairs, iPair + 1, end, occ, layerColors);
                                    result.Occurrences.Add(occ);
                                }
                            }
                        }
                    }

                    iPair = end;
                    continue;
                }

                iPair++;
            }

            List<string> sortedLayers = new List<string>(layerSet);
            sortedLayers.Sort(StringComparer.OrdinalIgnoreCase);
            result.DiscoveredLayers = sortedLayers;
            return result;
        }

        private static bool IsSupportedTextEntity(string entType)
        {
            return entType == "TEXT" ||
                   entType == "MTEXT" ||
                   entType == "ATTRIB" ||
                   entType == "ATTDEF" ||
                   entType == "DIMENSION" ||
                   entType == "MULTILEADER" ||
                   entType == "MLEADER" ||
                   entType == "ACAD_TABLE";
        }

        private static int FindEntityEnd(List<DxfPair> pairs, int startAfterZero)
        {
            int k = startAfterZero;
            while (k < pairs.Count && pairs[k].Code != 0)
            {
                k++;
            }
            return k;
        }

        private static string GetEntityHandle(List<DxfPair> pairs, int start, int end)
        {
            for (int k = start; k < end; k++)
            {
                if (pairs[k].Code == 5) return pairs[k].Value.Trim();
            }
            return "";
        }

        private static void PopulateSpatialAndColor(
            List<DxfPair> pairs,
            int start,
            int end,
            ExtractedOccurrence occ,
            Dictionary<string, int> layerColors)
        {
            double x = 0.0;
            double y = 0.0;
            bool hasX = false;
            bool hasY = false;
            double x11 = 0.0;
            double y11 = 0.0;
            bool has11 = false;
            double h = 2.5;
            int entColor = 256;
            int trueColor = -1;

            for (int k = start; k < end; k++)
            {
                DxfPair p = pairs[k];
                if (p.Code == 10 && !hasX)
                {
                    if (double.TryParse(p.Value.Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out x)) hasX = true;
                }
                else if (p.Code == 20 && !hasY)
                {
                    if (double.TryParse(p.Value.Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out y)) hasY = true;
                }
                else if (p.Code == 11)
                {
                    if (double.TryParse(p.Value.Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out x11)) has11 = true;
                }
                else if (p.Code == 21)
                {
                    double.TryParse(p.Value.Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out y11);
                }
                else if (p.Code == 40)
                {
                    double parsedH;
                    if (double.TryParse(p.Value.Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out parsedH) && parsedH > 0)
                    {
                        h = parsedH;
                    }
                }
                else if (p.Code == 62)
                {
                    int parsedC;
                    if (int.TryParse(p.Value.Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out parsedC))
                    {
                        entColor = Math.Abs(parsedC);
                    }
                }
                else if (p.Code == 420)
                {
                    int.TryParse(p.Value.Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out trueColor);
                }
            }

            if (!hasX && has11) x = x11;
            if (!hasY && has11) y = y11;

            int resolvedAci = 7;
            if (entColor > 0 && entColor < 256)
            {
                resolvedAci = entColor;
            }
            else if (layerColors != null && !string.IsNullOrEmpty(occ.Layer))
            {
                int lc;
                if (layerColors.TryGetValue(occ.Layer, out lc) && lc > 0 && lc < 256)
                {
                    resolvedAci = lc;
                }
            }

            occ.X = x;
            occ.Y = y;
            occ.TextHeight = h;
            occ.AciColor = resolvedAci;

            bool inlineRed = !string.IsNullOrEmpty(occ.RawText) &&
                (occ.RawText.IndexOf("\\C1;", StringComparison.OrdinalIgnoreCase) >= 0);

            if (trueColor >= 0)
            {
                int r = (trueColor >> 16) & 255;
                int g = (trueColor >> 8) & 255;
                int b = trueColor & 255;
                occ.ColorHex = string.Format("#{0:X2}{1:X2}{2:X2}", r, g, b);
                occ.IsRedColor = (r >= 180 && g <= 85 && b <= 85) || inlineRed;
            }
            else
            {
                occ.ColorHex = MapAciToHex(resolvedAci);
                occ.IsRedColor = (resolvedAci == 1) || inlineRed;
            }
        }

        private static string MapAciToHex(int aci)
        {
            if (aci == 1) return "#ff453a";
            if (aci == 2) return "#facc15";
            if (aci == 3) return "#22c55e";
            if (aci == 4) return "#22d3ee";
            if (aci == 5) return "#3b82f6";
            if (aci == 6) return "#e879f9";
            if (aci == 7) return "#e2e8f0";
            if (aci == 8) return "#94a3b8";
            if (aci == 9) return "#cbd5e1";
            if (aci == 30) return "#fb923c";
            return "#a5b4fc";
        }

        private static string GetEntityLayer(List<DxfPair> pairs, int start, int end)
        {
            for (int k = start; k < end; k++)
            {
                if (pairs[k].Code == 8) return pairs[k].Value.Trim();
            }
            return "";
        }

        private static string ExtractEntityText(List<DxfPair> pairs, int entStart, int entEnd, string entType)
        {
            if (entType == "TEXT" || entType == "ATTRIB" || entType == "ATTDEF")
            {
                for (int k = entStart + 1; k < entEnd; k++)
                {
                    if (pairs[k].Code == 1) return pairs[k].Value;
                }
                return "";
            }
            if (entType == "MTEXT")
            {
                StringBuilder sb = new StringBuilder();
                string code1 = "";
                for (int k = entStart + 1; k < entEnd; k++)
                {
                    if (pairs[k].Code == 3) sb.Append(pairs[k].Value);
                    else if (pairs[k].Code == 1) code1 = pairs[k].Value;
                }
                sb.Append(code1);
                return sb.ToString();
            }
            if (entType == "DIMENSION")
            {
                for (int k = entStart + 1; k < entEnd; k++)
                {
                    if (pairs[k].Code == 1)
                    {
                        string v = pairs[k].Value.Trim();
                        if (v.Length == 0 || v == "<>") return "";
                        return pairs[k].Value;
                    }
                }
                return "";
            }
            if (entType == "MULTILEADER" || entType == "MLEADER")
            {
                for (int k = entStart + 1; k < entEnd; k++)
                {
                    if (pairs[k].Code == 304) return pairs[k].Value;
                }
                return "";
            }
            if (entType == "ACAD_TABLE")
            {
                // Extract first non-trivial cell text or handle via PatchTable; for simplicity join or patch individual 1/302?
                // To patch individual table cells cleanly, we skip joining and instead only handle single-text or code 302/1?
                // Note: ACAD_TABLE can have multiple code 1/302 cells; we skip multi-cell in v1 unless single, or extract code 1 if non-numeric.
                return "";
            }
            return "";
        }

        public static void PatchDxf(
            string inDxfPath,
            string outDxfPath,
            Dictionary<int, string> entityIndexToRestoredText,
            StudioSettings settings)
        {
            List<DxfPair> pairs = ParseDxf(inDxfPath);

            // Parse $HANDSEED so we can mint unique handles for cloned bilingual entities & new LAYER
            long nextHandle = ParseHandseed(pairs);
            bool needBilingualLayer = string.Equals(settings.OutputMode, "bilingual_layer", StringComparison.OrdinalIgnoreCase);

            // Rebuild pairs cleanly
            List<DxfPair> output = new List<DxfPair>(pairs.Count + 128);
            List<DxfPair> clonedEntities = new List<DxfPair>();

            string currentSection = "";
            string currentTable = "";
            bool bilingualLayerExists = false;
            List<DxfPair> templateLayerPairs = null;

            int i = 0;
            while (i < pairs.Count)
            {
                DxfPair p = pairs[i];

                if (p.Code == 0 && p.Value == "SECTION" && i + 1 < pairs.Count && pairs[i + 1].Code == 2)
                {
                    currentSection = pairs[i + 1].Value.Trim().ToUpperInvariant();
                    output.Add(p);
                    output.Add(pairs[i + 1]);
                    i += 2;
                    continue;
                }

                if (p.Code == 0 && p.Value == "ENDSEC")
                {
                    if (currentSection == "ENTITIES" && needBilingualLayer && clonedEntities.Count > 0)
                    {
                        output.AddRange(clonedEntities);
                    }
                    currentSection = "";
                    currentTable = "";
                    output.Add(p);
                    i++;
                    continue;
                }

                // Fix Unicode font in TABLES -> STYLE
                if (currentSection == "TABLES")
                {
                    if (p.Code == 0 && p.Value == "TABLE" && i + 1 < pairs.Count && pairs[i + 1].Code == 2)
                    {
                        currentTable = pairs[i + 1].Value.Trim().ToUpperInvariant();
                        output.Add(p);
                        output.Add(pairs[i + 1]);
                        i += 2;
                        continue;
                    }
                    if (p.Code == 0 && p.Value == "ENDTAB")
                    {
                        if (currentTable == "LAYER" && needBilingualLayer && !bilingualLayerExists)
                        {
                            // Insert LES_TRANSLATION layer right before ENDTAB by cloning template layer (preserves 390 PlotStyleName etc.)
                            output.AddRange(BuildLayerPairsFromTemplate(templateLayerPairs, nextHandle++, BilingualLayerName, 4));
                            bilingualLayerExists = true;
                        }
                        currentTable = "";
                        output.Add(p);
                        i++;
                        continue;
                    }
                    if (currentTable == "LAYER" && p.Code == 0 && p.Value == "LAYER")
                    {
                        int end = FindEntityEnd(pairs, i + 1);
                        if (templateLayerPairs == null)
                        {
                            templateLayerPairs = new List<DxfPair>(end - i);
                            for (int k = i; k < end; k++) templateLayerPairs.Add(pairs[k]);
                        }
                        for (int k = i + 1; k < end; k++)
                        {
                            if (pairs[k].Code == 2 && string.Equals(pairs[k].Value.Trim(), BilingualLayerName, StringComparison.OrdinalIgnoreCase))
                            {
                                bilingualLayerExists = true;
                            }
                        }
                        for (int k = i; k < end; k++) output.Add(pairs[k]);
                        i = end;
                        continue;
                    }
                    if (currentTable == "STYLE" && p.Code == 0 && p.Value == "STYLE" && settings.FixUnicodeFont)
                    {
                        int end = FindEntityEnd(pairs, i + 1);
                        output.AddRange(NormalizeTextStyleToUnicode(pairs, i, end));
                        i = end;
                        continue;
                    }
                }

                // Patch entities in ENTITIES and BLOCKS
                if ((currentSection == "ENTITIES" || currentSection == "BLOCKS") && p.Code == 0)
                {
                    int end = FindEntityEnd(pairs, i + 1);
                    string entType = p.Value.Trim().ToUpperInvariant();
                    string newText;

                    if (entityIndexToRestoredText != null && entityIndexToRestoredText.TryGetValue(i, out newText))
                    {
                        string origText = ExtractEntityText(pairs, i, end, entType);

                        // In bilingual_layer mode, Entities in ENTITIES (TEXT/MTEXT) get cloned onto LES_TRANSLATION.
                        // Entities inside BLOCKS or ATTRIB/DIMENSION/MLEADER fall back to bilingual_inline or replace cleanly.
                        bool canCloneToLayer = needBilingualLayer &&
                                               currentSection == "ENTITIES" &&
                                               (entType == "TEXT" || entType == "MTEXT");

                        if (canCloneToLayer)
                        {
                            // Keep original untouched in output
                            for (int k = i; k < end; k++) output.Add(pairs[k]);
                            // Build translated clone on LES_TRANSLATION with downward Y offset
                            List<DxfPair> clone = BuildPatchedEntityPairs(
                                pairs, i, end, entType, origText, newText, settings, nextHandle++, BilingualLayerName, true);
                            clonedEntities.AddRange(clone);
                        }
                        else
                        {
                            string finalVal = newText;
                            if (string.Equals(settings.OutputMode, "bilingual_inline", StringComparison.OrdinalIgnoreCase) ||
                                (needBilingualLayer && !canCloneToLayer))
                            {
                                string sep = (entType == "MTEXT" || entType == "MULTILEADER" || entType == "MLEADER") ? "\\P" : " / ";
                                finalVal = origText + sep + newText;
                            }

                            List<DxfPair> patched = BuildPatchedEntityPairs(
                                pairs, i, end, entType, origText, finalVal, settings, 0, null, false);
                            output.AddRange(patched);
                        }
                    }
                    else
                    {
                        for (int k = i; k < end; k++) output.Add(pairs[k]);
                    }

                    i = end;
                    continue;
                }

                output.Add(p);
                i++;
            }

            // Update $HANDSEED in output if we allocated any new handles
            UpdateHandseed(output, nextHandle);

            WriteDxf(outDxfPath, output);
        }

        private static List<DxfPair> BuildPatchedEntityPairs(
            List<DxfPair> sourcePairs,
            int start,
            int end,
            string entType,
            string origText,
            string finalText,
            StudioSettings settings,
            long newHandle,
            string overrideLayer,
            bool offsetDownward)
        {
            finalText = SanitizeTranslatedDxfText(finalText, entType, settings);
            List<DxfPair> res = new List<DxfPair>((end - start) + 8);
            double textHeight = 250.0;
            bool hasHeight = false;
            double origWidthFactor = 1.0;
            bool hasWidthFactor = false;

            for (int k = start + 1; k < end; k++)
            {
                if (sourcePairs[k].Code == 40)
                {
                    double h;
                    if (double.TryParse(sourcePairs[k].Value.Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out h) && h > 0)
                    {
                        textHeight = h;
                        hasHeight = true;
                    }
                }
                else if (sourcePairs[k].Code == 41)
                {
                    double wf;
                    if (double.TryParse(sourcePairs[k].Value.Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out wf) && wf > 0)
                    {
                        origWidthFactor = wf;
                        hasWidthFactor = true;
                    }
                }
            }

            double scaleRatio = 1.0;
            if (settings.AutoScaleWidth && (entType == "TEXT" || entType == "ATTRIB" || entType == "ATTDEF"))
            {
                int origLen = Math.Max(1, origText.Length);
                int newLen = finalText.Length;
                if (newLen > origLen * 1.3)
                {
                    scaleRatio = Math.Max(0.65, Math.Min(0.88, (double)origLen * 1.2 / (double)newLen));
                }
            }

            bool emittedText = false;
            for (int k = start; k < end; k++)
            {
                DxfPair p = sourcePairs[k];

                if (newHandle > 0 && p.Code == 5)
                {
                    res.Add(new DxfPair(5, newHandle.ToString("X", CultureInfo.InvariantCulture)));
                    continue;
                }
                if (!string.IsNullOrEmpty(overrideLayer) && p.Code == 8)
                {
                    res.Add(new DxfPair(8, overrideLayer));
                    continue;
                }
                if (offsetDownward && p.Code == 20)
                {
                    double y;
                    if (double.TryParse(p.Value.Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out y))
                    {
                        double offset = hasHeight ? textHeight * 1.5 : 300.0;
                        res.Add(new DxfPair(20, (y - offset).ToString("G", CultureInfo.InvariantCulture)));
                        continue;
                    }
                }
                if (offsetDownward && p.Code == 21 && entType == "TEXT")
                {
                    // Second alignment point Y for TEXT
                    double y2;
                    if (double.TryParse(p.Value.Trim(), NumberStyles.Float, CultureInfo.InvariantCulture, out y2))
                    {
                        double offset = hasHeight ? textHeight * 1.5 : 300.0;
                        res.Add(new DxfPair(21, (y2 - offset).ToString("G", CultureInfo.InvariantCulture)));
                        continue;
                    }
                }
                if (scaleRatio < 0.999 && p.Code == 41 && hasWidthFactor)
                {
                    double newWf = origWidthFactor * scaleRatio;
                    res.Add(new DxfPair(41, newWf.ToString("0.###", CultureInfo.InvariantCulture)));
                    continue;
                }

                if (entType == "MTEXT")
                {
                    if (p.Code == 3)
                    {
                        // Skip old 3 chunks; we'll emit fresh chunks at code 1
                        continue;
                    }
                    if (p.Code == 1 && !emittedText)
                    {
                        EmitMtextChunks(res, finalText);
                        emittedText = true;
                        continue;
                    }
                }
                else if (entType == "MULTILEADER" || entType == "MLEADER")
                {
                    if (p.Code == 304 && !emittedText)
                    {
                        res.Add(new DxfPair(304, finalText));
                        emittedText = true;
                        continue;
                    }
                }
                else
                {
                    if (p.Code == 1 && !emittedText)
                    {
                        // TEXT / ATTRIB / ATTDEF / DIMENSION group 1 max is 255 bytes too
                        res.Add(new DxfPair(1, TruncateUtf8Bytes(finalText, 240)));
                        if (scaleRatio < 0.999 && !hasWidthFactor && (entType == "TEXT" || entType == "ATTRIB" || entType == "ATTDEF"))
                        {
                            res.Add(new DxfPair(41, scaleRatio.ToString("0.###", CultureInfo.InvariantCulture)));
                        }
                        emittedText = true;
                        continue;
                    }
                }

                res.Add(p);
            }

            return res;
        }

        private static void EmitMtextChunks(List<DxfPair> target, string text)
        {
            List<string> chunks = SplitUtf8ByMaxBytes(text ?? "", 220);
            if (chunks.Count == 0)
            {
                target.Add(new DxfPair(1, ""));
                return;
            }
            for (int c = 0; c < chunks.Count - 1; c++)
            {
                target.Add(new DxfPair(3, chunks[c]));
            }
            target.Add(new DxfPair(1, chunks[chunks.Count - 1]));
        }

        public static List<string> SplitUtf8ByMaxBytes(string text, int maxBytes)
        {
            List<string> chunks = new List<string>();
            if (string.IsNullOrEmpty(text))
            {
                chunks.Add("");
                return chunks;
            }

            UTF8Encoding utf8 = new UTF8Encoding(false);
            StringBuilder current = new StringBuilder();
            int currentBytes = 0;

            int i = 0;
            while (i < text.Length)
            {
                int charLen = char.IsHighSurrogate(text, i) && i + 1 < text.Length ? 2 : 1;
                string glyph = text.Substring(i, charLen);
                int glyphBytes = utf8.GetByteCount(glyph);

                if (currentBytes + glyphBytes > maxBytes && current.Length > 0)
                {
                    chunks.Add(current.ToString());
                    current.Clear();
                    currentBytes = 0;
                }

                current.Append(glyph);
                currentBytes += glyphBytes;
                i += charLen;
            }

            if (current.Length > 0)
            {
                chunks.Add(current.ToString());
            }
            return chunks;
        }

        private static string TruncateUtf8Bytes(string text, int maxBytes)
        {
            List<string> parts = SplitUtf8ByMaxBytes(text, maxBytes);
            return parts.Count > 0 ? parts[0] : "";
        }

        private static List<DxfPair> NormalizeTextStyleToUnicode(List<DxfPair> pairs, int start, int end)
        {
            string styleName = "";
            int flags70 = 0;
            string fontFile = "";
            string acadFontFamily = "";
            int acadFontFlags = 34;
            bool inAcad = false;

            for (int k = start; k < end; k++)
            {
                DxfPair sp = pairs[k];
                if (sp.Code == 2 && string.IsNullOrEmpty(styleName))
                {
                    styleName = sp.Value.Trim();
                }
                else if (sp.Code == 70)
                {
                    int.TryParse(sp.Value.Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out flags70);
                }
                else if (sp.Code == 3)
                {
                    fontFile = sp.Value.Trim();
                }
                else if (sp.Code == 1001)
                {
                    inAcad = string.Equals(sp.Value.Trim(), "ACAD", StringComparison.OrdinalIgnoreCase);
                }
                else if (inAcad && sp.Code == 1000)
                {
                    acadFontFamily = sp.Value.Trim();
                }
                else if (inAcad && sp.Code == 1071)
                {
                    int.TryParse(sp.Value.Trim(), NumberStyles.Integer, CultureInfo.InvariantCulture, out acadFontFlags);
                }
            }

            // Skip shape-file entries (code 70 bit 1 or unnamed style like ltypeshp)
            if (string.IsNullOrWhiteSpace(styleName) || (flags70 & 1) != 0)
            {
                List<DxfPair> untouched = new List<DxfPair>(end - start);
                for (int k = start; k < end; k++) untouched.Add(pairs[k]);
                return untouched;
            }

            if (IsUnicodeSafeFont(fontFile, acadFontFamily, acadFontFlags))
            {
                List<DxfPair> untouched = new List<DxfPair>(end - start);
                for (int k = start; k < end; k++) untouched.Add(pairs[k]);
                return untouched;
            }

            List<DxfPair> normalized = new List<DxfPair>((end - start) + 4);
            bool skipAcadXdata = false;
            bool replacedCode3 = false;
            bool replacedCode4 = false;

            for (int k = start; k < end; k++)
            {
                DxfPair sp = pairs[k];
                if (sp.Code == 1001)
                {
                    skipAcadXdata = string.Equals(sp.Value.Trim(), "ACAD", StringComparison.OrdinalIgnoreCase);
                    if (skipAcadXdata) continue;
                }
                else if (skipAcadXdata)
                {
                    if (sp.Code >= 1000) continue;
                    skipAcadXdata = false;
                }

                if (sp.Code == 3)
                {
                    normalized.Add(new DxfPair(3, "arial.ttf"));
                    replacedCode3 = true;
                }
                else if (sp.Code == 4)
                {
                    normalized.Add(new DxfPair(4, ""));
                    replacedCode4 = true;
                }
                else
                {
                    normalized.Add(sp);
                }
            }

            if (!replacedCode3) normalized.Add(new DxfPair(3, "arial.ttf"));
            if (!replacedCode4) normalized.Add(new DxfPair(4, ""));

            int clean1071 = (acadFontFlags & 0x03000000) | 34;
            normalized.Add(new DxfPair(1001, "ACAD"));
            normalized.Add(new DxfPair(1000, "Arial"));
            normalized.Add(new DxfPair(1071, clean1071.ToString(CultureInfo.InvariantCulture)));
            return normalized;
        }

        private static bool IsUnicodeSafeFont(string fontFile, string acadFontFamily, int acadFontFlags)
        {
            int charset = (acadFontFlags >> 8) & 0xFF;
            if (charset != 0) return false;

            string checkName = !string.IsNullOrWhiteSpace(acadFontFamily) ? acadFontFamily : fontFile;
            if (string.IsNullOrWhiteSpace(checkName)) return false;

            string lower = checkName.Trim().ToLowerInvariant();
            if (lower.EndsWith(".ttf") || lower.EndsWith(".ttc") || lower.EndsWith(".otf"))
            {
                lower = Path.GetFileNameWithoutExtension(lower);
            }
            if (lower.EndsWith(".shx")) return false;
            if (lower.StartsWith(".vn") || lower.StartsWith("vni")) return false;

            string[] safeFamilies = new string[]
            {
                "arial",
                "arial narrow",
                "arial unicode ms",
                "tahoma",
                "times new roman",
                "segoe ui",
                "calibri",
                "cambria",
                "verdana",
                "consolas",
                "courier new",
                "noto sans",
                "roboto",
                "georgia",
                "trebuchet ms"
            };
            for (int i = 0; i < safeFamilies.Length; i++)
            {
                if (lower == safeFamilies[i]) return true;
            }
            return false;
        }

        public static string SanitizeTranslatedDxfText(string text, string entType, StudioSettings settings)
        {
            if (string.IsNullOrEmpty(text)) return "";
            string result = text;

            if (settings != null && settings.FixUnicodeFont &&
                (entType == "MTEXT" || entType == "MULTILEADER" || entType == "MLEADER"))
            {
                // Rewrite inline \fFontName|bX|iY|cZ|pW; to Arial Unicode while preserving bold/italic
                result = Regex.Replace(result, @"\\f([^;]*);", delegate(Match m)
                {
                    string body = m.Groups[1].Value;
                    string b = Regex.IsMatch(body, @"\|b1\b", RegexOptions.IgnoreCase) ? "1" : "0";
                    string it = Regex.IsMatch(body, @"\|i1\b", RegexOptions.IgnoreCase) ? "1" : "0";
                    return string.Format("\\fArial|b{0}|i{1}|c0|p34;", b, it);
                });
                // Strip inline SHX overrides like \Ftxt.shx;
                result = Regex.Replace(result, @"\\F[^;]*;", "");
            }

            string targetLang = (settings != null && settings.TargetLang != null) ? settings.TargetLang.ToLowerInvariant() : "";
            if (targetLang.Contains("viet") || targetLang.Contains("eng"))
            {
                result = Regex.Replace(result, @"(\d)\s*、", "$1. ");
                result = result.Replace("、", ", ");
                result = result.Replace("，", ", ");
                result = result.Replace("；", "; ");
                result = result.Replace("：", ": ");
                result = result.Replace("。", ".");
                result = result.Replace("（", "(");
                result = result.Replace("）", ")");
                result = Regex.Replace(result, @"[ ]{2,}", " ");
            }

            return result;
        }

        private static List<DxfPair> BuildLayerPairsFromTemplate(List<DxfPair> template, long handle, string layerName, int aciColor)
        {
            List<DxfPair> list = new List<DxfPair>();
            if (template != null && template.Count > 0)
            {
                for (int i = 0; i < template.Count; i++)
                {
                    DxfPair p = template[i];
                    if (p.Code == 5)
                    {
                        list.Add(new DxfPair(5, handle.ToString("X", CultureInfo.InvariantCulture)));
                    }
                    else if (p.Code == 2)
                    {
                        list.Add(new DxfPair(2, layerName));
                    }
                    else if (p.Code == 62)
                    {
                        list.Add(new DxfPair(62, aciColor.ToString(CultureInfo.InvariantCulture)));
                    }
                    else if (p.Code == 70)
                    {
                        list.Add(new DxfPair(70, "0"));
                    }
                    else
                    {
                        list.Add(new DxfPair(p.Code, p.Value));
                    }
                }
                return list;
            }

            list.Add(new DxfPair(0, "LAYER"));
            list.Add(new DxfPair(5, handle.ToString("X", CultureInfo.InvariantCulture)));
            list.Add(new DxfPair(100, "AcDbSymbolTableRecord"));
            list.Add(new DxfPair(100, "AcDbLayerTableRecord"));
            list.Add(new DxfPair(2, layerName));
            list.Add(new DxfPair(70, "0"));
            list.Add(new DxfPair(62, aciColor.ToString(CultureInfo.InvariantCulture)));
            list.Add(new DxfPair(6, "Continuous"));
            return list;
        }

        private static long ParseHandseed(List<DxfPair> pairs)
        {
            for (int i = 0; i + 1 < pairs.Count; i++)
            {
                if (pairs[i].Code == 9 && pairs[i].Value.Trim() == "$HANDSEED" && pairs[i + 1].Code == 5)
                {
                    long val;
                    if (long.TryParse(pairs[i + 1].Value.Trim(), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out val))
                    {
                        return val + 16;
                    }
                }
            }
            return 0x10000;
        }

        public static void UpdateHandseedPublic(List<DxfPair> pairs, long nextHandle)
        {
            UpdateHandseed(pairs, nextHandle);
        }

        private static void UpdateHandseed(List<DxfPair> pairs, long nextHandle)
        {
            for (int i = 0; i + 1 < pairs.Count; i++)
            {
                if (pairs[i].Code == 9 && pairs[i].Value.Trim() == "$HANDSEED" && pairs[i + 1].Code == 5)
                {
                    long existing;
                    if (!long.TryParse(pairs[i + 1].Value.Trim(), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out existing) || nextHandle > existing)
                    {
                        pairs[i + 1].Value = nextHandle.ToString("X", CultureInfo.InvariantCulture);
                    }
                    return;
                }
            }
        }
    }
}
