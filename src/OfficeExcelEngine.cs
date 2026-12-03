using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;

namespace LeonardoEngineerStudio
{
    public class HeaderPreset
    {
        public string Id { get; set; }
        public string Name { get; set; }
        public string LayoutMode { get; set; }
        public string CompanyName { get; set; }
        public string DocCode { get; set; }
        public string SubCode { get; set; }
        public string LeftText { get; set; }
        public string CenterText { get; set; }
        public string RightText { get; set; }
        public string FontName { get; set; }
        public int FontSize { get; set; }
        public string ColorHex { get; set; }
        public string AccentHex { get; set; }
        public bool Bold { get; set; }
        public string LogoPath { get; set; }
        public string LogoPosition { get; set; }
        public int LogoHeightMm { get; set; }
        public bool AllowWrap { get; set; }
        public int MaxCharsPerLine { get; set; }

        public HeaderPreset()
        {
            Id = "";
            Name = "";
            LayoutMode = "4Slot";
            CompanyName = "";
            DocCode = "";
            SubCode = "";
            LeftText = "";
            CenterText = "";
            RightText = "";
            FontName = "Arial";
            FontSize = 9;
            ColorHex = "#555555";
            AccentHex = "#D5B477";
            Bold = false;
            LogoPath = "";
            LogoPosition = "left";
            LogoHeightMm = 14;
            AllowWrap = true;
            MaxCharsPerLine = 36;
        }
    }

    public class OfficeHeaderConfig
    {
        public bool Enabled { get; set; }
        public string LayoutMode { get; set; }
        public string CompanyName { get; set; }
        public string DocCode { get; set; }
        public string SubCode { get; set; }
        public string LeftText { get; set; }
        public string CenterText { get; set; }
        public string RightText { get; set; }
        public string FontName { get; set; }
        public int FontSize { get; set; }
        public string ColorHex { get; set; }
        public string AccentHex { get; set; }
        public bool Bold { get; set; }
        public bool ApplyExcel { get; set; }
        public bool ApplyWord { get; set; }
        public string LogoPath { get; set; }
        public string LogoPosition { get; set; }
        public int LogoHeightMm { get; set; }
        public string HeaderAnchorMode { get; set; }
        public bool RepeatBannerOnPages { get; set; }
        public bool AllowWrap { get; set; }
        public int MaxCharsPerLine { get; set; }
        public string ActivePresetId { get; set; }
        public List<HeaderPreset> SavedPresets { get; set; }

        public OfficeHeaderConfig()
        {
            Enabled = false;
            LayoutMode = "4Slot";
            CompanyName = "THANH DAT COMPANY";
            DocCode = "{FILE}";
            SubCode = "{DATE} · {SHEET}";
            LeftText = "{FILE}";
            CenterText = "LEONARDO ENGINEER STUDIO";
            RightText = "{DATE} · Page {PAGE}/{PAGES}";
            FontName = "Arial";
            FontSize = 9;
            ColorHex = "#555555";
            AccentHex = "#D5B477";
            Bold = false;
            ApplyExcel = true;
            ApplyWord = true;
            LogoPath = "";
            LogoPosition = "left";
            LogoHeightMm = 14;
            HeaderAnchorMode = "TableTop";
            RepeatBannerOnPages = true;
            AllowWrap = true;
            MaxCharsPerLine = 36;
            ActivePresetId = "preset_4slot_default";
            SavedPresets = new List<HeaderPreset>();
            HeaderPreset defaultPreset = new HeaderPreset();
            defaultPreset.Id = "preset_4slot_default";
            defaultPreset.Name = "Chuẩn Hồ Sơ Kỹ Thuật (4 Cột)";
            defaultPreset.LayoutMode = "4Slot";
            defaultPreset.CompanyName = "THANH DAT COMPANY";
            defaultPreset.DocCode = "{FILE}";
            defaultPreset.SubCode = "{DATE} · {SHEET}";
            defaultPreset.FontName = "Arial";
            defaultPreset.FontSize = 9;
            defaultPreset.ColorHex = "#555555";
            defaultPreset.AccentHex = "#D5B477";
            defaultPreset.Bold = false;
            defaultPreset.LogoPosition = "left";
            defaultPreset.LogoHeightMm = 14;
            defaultPreset.AllowWrap = true;
            defaultPreset.MaxCharsPerLine = 36;
            SavedPresets.Add(defaultPreset);
        }
    }

    public class OfficeScanResult
    {
        public int TotalTextUnits { get; set; }
        public List<ExtractedOccurrence> Occurrences { get; set; }
        public List<string> PartNames { get; set; }

        public OfficeScanResult()
        {
            Occurrences = new List<ExtractedOccurrence>();
            PartNames = new List<string>();
        }
    }

    public static class OfficeExcelEngine
    {
        private static readonly XNamespace MainNs = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
        private static readonly XName XmlSpaceAttr = XNamespace.Xml + "space";
        private static readonly string[] AfterHeaderFooterElements = new string[]
        {
            "rowBreaks", "colBreaks", "customProperties", "cellWatches",
            "ignoredErrors", "smartTags", "drawing", "legacyDrawing",
            "legacyDrawingHF", "drawingHF", "picture", "oleObjects", "controls",
            "webPublishItems", "tableParts", "extLst"
        };

        public static OfficeScanResult ScanXlsx(string path, string fileId, StudioSettings settings)
        {
            OfficeScanResult res = new OfficeScanResult();
            if (!File.Exists(path)) return res;

            bool protectRegex = settings != null ? settings.ExcludeRegexEnabled : true;
            List<string> doNotTrans = TextProtector.ParseDoNotTranslateList(settings != null ? settings.DoNotTranslateList : "");
            HashSet<string> parts = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            using (ZipArchive zip = ZipFile.OpenRead(path))
            {
                ZipArchiveEntry ssEntry = FindEntry(zip, "xl/sharedStrings.xml");
                if (ssEntry != null)
                {
                    parts.Add("SharedStrings");
                    XDocument doc = ReadXmlEntry(ssEntry);
                    if (doc.Root != null)
                    {
                        int idx = 0;
                        foreach (XElement si in doc.Root.Elements(MainNs + "si"))
                        {
                            string raw = ExtractSiText(si);
                            res.TotalTextUnits++;
                            AddOccurrenceIfTranslatable(res, fileId, idx, "SS:" + idx.ToString(CultureInfo.InvariantCulture),
                                "XLSX_SHARED", "SharedStrings", "xl/sharedStrings.xml", raw, protectRegex, doNotTrans);
                            idx++;
                        }
                    }
                }

                List<ZipArchiveEntry> sheets = GetSheetEntries(zip);
                for (int s = 0; s < sheets.Count; s++)
                {
                    ZipArchiveEntry entry = sheets[s];
                    string sheetLayer = Path.GetFileNameWithoutExtension(entry.FullName);
                    parts.Add(sheetLayer);

                    XDocument sheetDoc = ReadXmlEntry(entry);
                    if (sheetDoc.Root == null) continue;

                    int inlineIdx = 0;
                    foreach (XElement cell in sheetDoc.Root.Descendants(MainNs + "c"))
                    {
                        XAttribute typeAttr = cell.Attribute("t");
                        if (typeAttr == null || !string.Equals(typeAttr.Value, "inlineStr", StringComparison.OrdinalIgnoreCase))
                        {
                            continue;
                        }
                        XElement isEl = cell.Element(MainNs + "is");
                        if (isEl == null) continue;

                        string raw = ExtractSiText(isEl);
                        XAttribute refAttr = cell.Attribute("r");
                        string cellRef = refAttr != null && !string.IsNullOrWhiteSpace(refAttr.Value)
                            ? refAttr.Value
                            : ("R" + inlineIdx.ToString(CultureInfo.InvariantCulture));
                        res.TotalTextUnits++;
                        AddOccurrenceIfTranslatable(res, fileId, inlineIdx, "IS:" + entry.FullName + ":" + cellRef,
                            "XLSX_INLINE", sheetLayer, entry.FullName, raw, protectRegex, doNotTrans);
                        inlineIdx++;
                    }
                }
            }

            res.PartNames.AddRange(parts);
            res.PartNames.Sort(StringComparer.OrdinalIgnoreCase);
            return res;
        }

        public static int PatchXlsx(
            string srcPath,
            string dstPath,
            List<ExtractedOccurrence> fileOccurrences,
            Dictionary<string, UniqueTranslationItem> uniqueById,
            StudioSettings settings,
            OfficeHeaderConfig headerCfg,
            bool autoFitLayout)
        {
            if (!File.Exists(srcPath)) throw new FileNotFoundException("Source XLSX not found.", srcPath);
            string dstDir = Path.GetDirectoryName(dstPath);
            if (!string.IsNullOrEmpty(dstDir) && !Directory.Exists(dstDir)) Directory.CreateDirectory(dstDir);

            // Rewrite into a fresh ZIP archive (never mutate in-place with ZipArchiveMode.Update, which can leave malformed central directory / missing content in Excel!)
            string stagedZip = Path.Combine(Path.GetTempPath(), "les_xlsx_" + Guid.NewGuid().ToString("N") + ".xlsx");
            Dictionary<string, string> handleToPatched = BuildHandlePatchMap(fileOccurrences, uniqueById, settings);
            int patchedCount = 0;

            try
            {
                Dictionary<string, byte[]> overrides = new Dictionary<string, byte[]>(StringComparer.OrdinalIgnoreCase);
                Dictionary<int, int> maxLenBySharedIndex = new Dictionary<int, int>();

                using (ZipArchive srcZip = ZipFile.OpenRead(srcPath))
                {
                    ZipArchiveEntry ssEntry = FindEntry(srcZip, "xl/sharedStrings.xml");
                    if (ssEntry != null)
                    {
                        XDocument ssDoc = ReadXmlEntry(ssEntry);
                        bool ssChanged = false;
                        if (ssDoc.Root != null)
                        {
                            int idx = 0;
                            foreach (XElement si in ssDoc.Root.Elements(MainNs + "si"))
                            {
                                string key = "SS:" + idx.ToString(CultureInfo.InvariantCulture);
                                string val;
                                if (handleToPatched.TryGetValue(key, out val))
                                {
                                    ReplaceContainerText(si, val);
                                    patchedCount++;
                                    ssChanged = true;
                                }
                                maxLenBySharedIndex[idx] = ExtractSiText(si).Length;
                                idx++;
                            }
                        }
                        if (ssChanged)
                        {
                            overrides[NormalizeEntryName(ssEntry.FullName)] = SerializeXmlNoBom(ssDoc);
                        }
                    }

                    List<ZipArchiveEntry> sheets = GetSheetEntries(srcZip);
                    bool applyHeader = headerCfg != null && headerCfg.Enabled && headerCfg.ApplyExcel;
                    string fileBase = Path.GetFileNameWithoutExtension(srcPath);

                    for (int s = 0; s < sheets.Count; s++)
                    {
                        ZipArchiveEntry entry = sheets[s];
                        string entryName = entry.FullName;
                        XDocument sheetDoc = ReadXmlEntry(entry);
                        if (sheetDoc.Root == null) continue;

                        bool sheetChanged = false;
                        Dictionary<int, int> colMaxChars = new Dictionary<int, int>();

                        foreach (XElement cell in sheetDoc.Root.Descendants(MainNs + "c"))
                        {
                            XAttribute refAttr = cell.Attribute("r");
                            string cellRef = refAttr != null ? refAttr.Value : "";
                            int colIndex = ParseColumnIndex(cellRef);
                            XAttribute typeAttr = cell.Attribute("t");
                            string tVal = typeAttr != null ? typeAttr.Value : "";

                            if (string.Equals(tVal, "inlineStr", StringComparison.OrdinalIgnoreCase))
                            {
                                XElement isEl = cell.Element(MainNs + "is");
                                if (isEl != null)
                                {
                                    string key = "IS:" + entryName + ":" + cellRef;
                                    string val;
                                    if (handleToPatched.TryGetValue(key, out val))
                                    {
                                        ReplaceContainerText(isEl, val);
                                        patchedCount++;
                                        sheetChanged = true;
                                    }
                                    if (colIndex > 0)
                                    {
                                        int len = ExtractSiText(isEl).Length;
                                        int prev;
                                        if (!colMaxChars.TryGetValue(colIndex, out prev) || len > prev)
                                        {
                                            colMaxChars[colIndex] = len;
                                        }
                                    }
                                }
                            }
                            else if (string.Equals(tVal, "s", StringComparison.OrdinalIgnoreCase) && colIndex > 0)
                            {
                                XElement vEl = cell.Element(MainNs + "v");
                                int sIdx;
                                int slen;
                                if (vEl != null && int.TryParse(vEl.Value, out sIdx) && maxLenBySharedIndex.TryGetValue(sIdx, out slen))
                                {
                                    int prev;
                                    if (!colMaxChars.TryGetValue(colIndex, out prev) || slen > prev)
                                    {
                                        colMaxChars[colIndex] = slen;
                                    }
                                }
                            }
                        }

                        if (autoFitLayout && colMaxChars.Count > 0)
                        {
                            if (WidenExistingColumns(sheetDoc.Root, colMaxChars))
                            {
                                sheetChanged = true;
                            }
                        }

                        if (applyHeader)
                        {
                            InjectExcelHeader(sheetDoc.Root, headerCfg, fileBase);
                            sheetChanged = true;
                        }

                        if (sheetChanged)
                        {
                            overrides[NormalizeEntryName(entryName)] = SerializeXmlNoBom(sheetDoc);
                        }
                    }

                    using (ZipArchive outZip = ZipFile.Open(stagedZip, ZipArchiveMode.Create))
                    {
                        for (int i = 0; i < srcZip.Entries.Count; i++)
                        {
                            ZipArchiveEntry srcEntry = srcZip.Entries[i];
                            string norm = NormalizeEntryName(srcEntry.FullName);
                            ZipArchiveEntry dstEntry = outZip.CreateEntry(srcEntry.FullName, CompressionLevel.Optimal);
                            byte[] replaced;
                            if (overrides.TryGetValue(norm, out replaced))
                            {
                                using (Stream ds = dstEntry.Open())
                                {
                                    ds.Write(replaced, 0, replaced.Length);
                                }
                            }
                            else
                            {
                                using (Stream ss = srcEntry.Open())
                                using (Stream ds = dstEntry.Open())
                                {
                                    ss.CopyTo(ds);
                                }
                            }
                        }
                    }
                }

                File.Copy(stagedZip, dstPath, true);
                return patchedCount;
            }
            finally
            {
                try { if (File.Exists(stagedZip)) File.Delete(stagedZip); } catch { }
            }
        }

        private static string NormalizeEntryName(string name)
        {
            return (name ?? "").Replace('\\', '/');
        }

        private static byte[] SerializeXmlNoBom(XDocument doc)
        {
            using (MemoryStream ms = new MemoryStream())
            {
                using (StreamWriter sw = new StreamWriter(ms, new UTF8Encoding(false), 4096, true))
                {
                    doc.Save(sw, SaveOptions.DisableFormatting);
                }
                return ms.ToArray();
            }
        }

        private static bool WidenExistingColumns(XElement worksheet, Dictionary<int, int> colMaxChars)
        {
            XElement cols = worksheet.Element(MainNs + "cols");
            if (cols == null) return false;

            bool changed = false;
            foreach (XElement col in cols.Elements(MainNs + "col"))
            {
                XAttribute minA = col.Attribute("min");
                XAttribute maxA = col.Attribute("max");
                XAttribute widthA = col.Attribute("width");
                int minC, maxC;
                double curW;
                if (minA == null || maxA == null || widthA == null) continue;
                if (!int.TryParse(minA.Value, out minC) || !int.TryParse(maxA.Value, out maxC)) continue;
                if (!double.TryParse(widthA.Value, NumberStyles.Any, CultureInfo.InvariantCulture, out curW)) continue;

                int maxLen = 0;
                for (int c = minC; c <= maxC && c <= minC + 20; c++)
                {
                    int len;
                    if (colMaxChars.TryGetValue(c, out len) && len > maxLen) maxLen = len;
                }
                if (maxLen > 0)
                {
                    double targetW = Math.Min(58.0, Math.Max(curW, maxLen + 4.0));
                    if (targetW > curW + 0.5)
                    {
                        widthA.Value = targetW.ToString("0.00", CultureInfo.InvariantCulture);
                        XAttribute customA = col.Attribute("customWidth");
                        if (customA == null) col.Add(new XAttribute("customWidth", "1"));
                        else customA.Value = "1";
                        changed = true;
                    }
                }
            }
            return changed;
        }

        private static void InjectExcelHeader(XElement worksheet, OfficeHeaderConfig cfg, string fileBase)
        {
            XElement existing = worksheet.Element(MainNs + "headerFooter");
            if (existing != null) existing.Remove();

            string fontName = string.IsNullOrWhiteSpace(cfg.FontName) ? "Arial" : cfg.FontName.Replace("\"", "").Trim();
            int fontSize = cfg.FontSize > 4 && cfg.FontSize < 72 ? cfg.FontSize : 9;
            string styleTag = "&\"" + fontName + "," + (cfg.Bold ? "Bold" : "Regular") + "\"&" + fontSize.ToString(CultureInfo.InvariantCulture);
            string colorHex = (cfg.ColorHex ?? "").Trim().TrimStart('#').ToUpperInvariant();
            if (colorHex.Length == 6)
            {
                styleTag += "&K" + colorHex;
            }

            StringBuilder headerText = new StringBuilder();
            string left = ExpandExcelTokens(cfg.LeftText, fileBase);
            string center = ExpandExcelTokens(cfg.CenterText, fileBase);
            string right = ExpandExcelTokens(cfg.RightText, fileBase);

            if (!string.IsNullOrEmpty(left)) headerText.Append("&L").Append(styleTag).Append(left);
            if (!string.IsNullOrEmpty(center)) headerText.Append("&C").Append(styleTag).Append(center);
            if (!string.IsNullOrEmpty(right)) headerText.Append("&R").Append(styleTag).Append(right);

            XElement hf = new XElement(MainNs + "headerFooter",
                new XElement(MainNs + "oddHeader", headerText.ToString()));

            XElement insertBefore = null;
            foreach (XElement child in worksheet.Elements())
            {
                string local = child.Name.LocalName;
                for (int i = 0; i < AfterHeaderFooterElements.Length; i++)
                {
                    if (local == AfterHeaderFooterElements[i])
                    {
                        insertBefore = child;
                        break;
                    }
                }
                if (insertBefore != null) break;
            }

            if (insertBefore != null) insertBefore.AddBeforeSelf(hf);
            else worksheet.Add(hf);
        }

        private static string ExpandExcelTokens(string raw, string fileBase)
        {
            if (string.IsNullOrEmpty(raw)) return "";
            return raw
                .Replace("&", "&&")
                .Replace("{FILE}", fileBase ?? "")
                .Replace("{DATE}", DateTime.Now.ToString("yyyy-MM-dd"))
                .Replace("{PAGE}", "&P")
                .Replace("{PAGES}", "&N");
        }

        private static Dictionary<string, string> BuildHandlePatchMap(
            List<ExtractedOccurrence> fileOccurrences,
            Dictionary<string, UniqueTranslationItem> uniqueById,
            StudioSettings settings)
        {
            Dictionary<string, string> map = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            if (fileOccurrences == null || uniqueById == null) return map;

            string mode = settings != null ? (settings.OutputMode ?? "") : "";
            for (int i = 0; i < fileOccurrences.Count; i++)
            {
                ExtractedOccurrence occ = fileOccurrences[i];
                if (string.IsNullOrEmpty(occ.UniqueItemId) || string.IsNullOrEmpty(occ.EntityHandle)) continue;

                UniqueTranslationItem item;
                if (!uniqueById.TryGetValue(occ.UniqueItemId, out item)) continue;
                if (string.IsNullOrWhiteSpace(item.TranslatedProtected)) continue;

                string restored;
                string warning;
                bool ok = TextProtector.ValidateAndRestore(item.TranslatedProtected, occ.TokenMap, out restored, out warning);
                if (!ok && !string.IsNullOrWhiteSpace(warning))
                {
                    item.Warning = warning;
                }
                restored = CleanOfficeControlChars(restored).Replace("\\P", "\n");

                if (string.Equals(mode, "bilingual_inline", StringComparison.OrdinalIgnoreCase) &&
                    !string.Equals((occ.RawText ?? "").Trim(), restored.Trim(), StringComparison.Ordinal))
                {
                    map[occ.EntityHandle] = occ.RawText + " / " + restored;
                }
                else
                {
                    map[occ.EntityHandle] = restored;
                }
            }
            return map;
        }

        private static void ReplaceContainerText(XElement siOrIs, string newText)
        {
            List<XElement> runs = new List<XElement>(siOrIs.Elements(MainNs + "r"));
            if (runs.Count > 0)
            {
                XElement firstRun = runs[0];
                XElement rPr = firstRun.Element(MainNs + "rPr");
                siOrIs.RemoveNodes();
                XElement tEl = new XElement(MainNs + "t", new XAttribute(XmlSpaceAttr, "preserve"), newText);
                if (rPr != null)
                {
                    siOrIs.Add(new XElement(MainNs + "r", new XElement(rPr), tEl));
                }
                else
                {
                    siOrIs.Add(tEl);
                }
            }
            else
            {
                siOrIs.RemoveNodes();
                siOrIs.Add(new XElement(MainNs + "t", new XAttribute(XmlSpaceAttr, "preserve"), newText));
            }
        }

        private static string ExtractSiText(XElement siOrIs)
        {
            StringBuilder sb = new StringBuilder();
            foreach (XElement t in siOrIs.Descendants(MainNs + "t"))
            {
                sb.Append(t.Value);
            }
            return sb.ToString();
        }

        private static void AddOccurrenceIfTranslatable(
            OfficeScanResult res, string fileId, int idx, string handle, string entityType,
            string layer, string section, string raw, bool protectRegex, List<string> doNotTrans)
        {
            if (string.IsNullOrWhiteSpace(raw)) return;
            Dictionary<string, string> tokenMap;
            string prot = TextProtector.Protect(raw, protectRegex, doNotTrans, out tokenMap);
            if (!TextProtector.IsTranslatable(prot)) return;

            ExtractedOccurrence occ = new ExtractedOccurrence();
            occ.FileId = fileId;
            occ.EntityIndex = idx;
            occ.EntityHandle = handle;
            occ.EntityType = entityType;
            occ.Layer = layer;
            occ.BlockName = "";
            occ.Section = section;
            occ.RawText = raw;
            occ.ProtectedText = prot;
            occ.TokenMap = tokenMap;
            res.Occurrences.Add(occ);
        }

        private static int ParseColumnIndex(string cellRef)
        {
            if (string.IsNullOrEmpty(cellRef)) return 0;
            int col = 0;
            for (int i = 0; i < cellRef.Length; i++)
            {
                char ch = char.ToUpperInvariant(cellRef[i]);
                if (ch >= 'A' && ch <= 'Z')
                {
                    col = col * 26 + (ch - 'A' + 1);
                }
                else break;
            }
            return col;
        }

        private static List<ZipArchiveEntry> GetSheetEntries(ZipArchive zip)
        {
            List<ZipArchiveEntry> list = new List<ZipArchiveEntry>();
            for (int i = 0; i < zip.Entries.Count; i++)
            {
                ZipArchiveEntry e = zip.Entries[i];
                string norm = e.FullName.Replace('\\', '/');
                if (norm.StartsWith("xl/worksheets/sheet", StringComparison.OrdinalIgnoreCase) &&
                    norm.EndsWith(".xml", StringComparison.OrdinalIgnoreCase))
                {
                    list.Add(e);
                }
            }
            list.Sort(delegate(ZipArchiveEntry a, ZipArchiveEntry b)
            {
                return StringComparer.OrdinalIgnoreCase.Compare(a.FullName, b.FullName);
            });
            return list;
        }

        private static ZipArchiveEntry FindEntry(ZipArchive zip, string fullName)
        {
            for (int i = 0; i < zip.Entries.Count; i++)
            {
                if (string.Equals(zip.Entries[i].FullName.Replace('\\', '/'), fullName, StringComparison.OrdinalIgnoreCase))
                {
                    return zip.Entries[i];
                }
            }
            return null;
        }

        private static XDocument ReadXmlEntry(ZipArchiveEntry entry)
        {
            using (Stream s = entry.Open())
            {
                return XDocument.Load(s, LoadOptions.PreserveWhitespace);
            }
        }

        private static void WriteXmlEntryNoBom(ZipArchive zip, string fullName, XDocument doc)
        {
            ZipArchiveEntry existing = FindEntry(zip, fullName);
            if (existing != null) existing.Delete();
            ZipArchiveEntry created = zip.CreateEntry(fullName, CompressionLevel.Optimal);
            using (Stream s = created.Open())
            using (StreamWriter sw = new StreamWriter(s, new UTF8Encoding(false)))
            {
                doc.Save(sw, SaveOptions.DisableFormatting);
            }
        }

        private static string CleanOfficeControlChars(string text)
        {
            if (string.IsNullOrEmpty(text)) return "";
            StringBuilder sb = new StringBuilder(text.Length);
            for (int i = 0; i < text.Length; i++)
            {
                char ch = text[i];
                if (ch == '\t' || ch == '\n' || ch == '\r' || ch >= 0x20) sb.Append(ch);
            }
            return sb.ToString();
        }

        public static void CreateSampleXlsx(string path)
        {
            string dir = Path.GetDirectoryName(path);
            if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir)) Directory.CreateDirectory(dir);
            if (File.Exists(path)) File.Delete(path);

            using (ZipArchive zip = ZipFile.Open(path, ZipArchiveMode.Create))
            {
                WriteStringEntry(zip, "[Content_Types].xml",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    "<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">" +
                    "<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>" +
                    "<Default Extension=\"xml\" ContentType=\"application/xml\"/>" +
                    "<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>" +
                    "<Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>" +
                    "<Override PartName=\"/xl/sharedStrings.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml\"/>" +
                    "</Types>");

                WriteStringEntry(zip, "_rels/.rels",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                    "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/>" +
                    "</Relationships>");

                WriteStringEntry(zip, "xl/workbook.xml",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    "<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">" +
                    "<sheets><sheet name=\"BOQ\" sheetId=\"1\" r:id=\"rId1\"/></sheets></workbook>");

                WriteStringEntry(zip, "xl/_rels/workbook.xml.rels",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                    "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/>" +
                    "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings\" Target=\"sharedStrings.xml\"/>" +
                    "</Relationships>");

                WriteStringEntry(zip, "xl/sharedStrings.xml",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    "<sst xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\" count=\"2\" uniqueCount=\"2\">" +
                    "<si><t>Bản thống kê cốt thép dầm C30</t></si>" +
                    "<si><t>Cao độ đỉnh móng ±0.000</t></si>" +
                    "</sst>");

                WriteStringEntry(zip, "xl/worksheets/sheet1.xml",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    "<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">" +
                    "<cols><col min=\"1\" max=\"2\" width=\"14\" customWidth=\"1\"/></cols>" +
                    "<sheetData>" +
                    "<row r=\"1\"><c r=\"A1\" t=\"s\"><v>0</v></c></row>" +
                    "<row r=\"2\"><c r=\"A2\" t=\"s\"><v>1</v></c></row>" +
                    "<row r=\"3\"><c r=\"B3\" t=\"inlineStr\"><is><t>Ghi chú nghiệm thu phần ngầm</t></is></c></row>" +
                    "</sheetData>" +
                    "<pageMargins left=\"0.7\" right=\"0.7\" top=\"0.75\" bottom=\"0.75\" header=\"0.3\" footer=\"0.3\"/>" +
                    "<extLst><ext uri=\"{00000000-0000-0000-0000-000000000001}\"/></extLst>" +
                    "</worksheet>");
            }
        }

        private static void WriteStringEntry(ZipArchive zip, string entryName, string content)
        {
            ZipArchiveEntry e = zip.CreateEntry(entryName, CompressionLevel.Optimal);
            using (Stream s = e.Open())
            using (StreamWriter sw = new StreamWriter(s, new UTF8Encoding(false)))
            {
                sw.Write(content);
            }
        }
    }
}
