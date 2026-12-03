using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;

namespace LeonardoEngineerStudio
{
    public static class OfficeWordEngine
    {
        private static readonly XNamespace WNs = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        private static readonly XNamespace RNs = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        private static readonly XNamespace RelNs = "http://schemas.openxmlformats.org/package/2006/relationships";
        private static readonly XNamespace CtNs = "http://schemas.openxmlformats.org/package/2006/content-types";
        private static readonly XName XmlSpaceAttr = XNamespace.Xml + "space";
        private const string HeaderRelType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header";
        private const string HeaderContentType = "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml";

        public static OfficeScanResult ScanDocx(string path, string fileId, StudioSettings settings)
        {
            OfficeScanResult res = new OfficeScanResult();
            if (!File.Exists(path)) return res;

            bool protectRegex = settings != null ? settings.ExcludeRegexEnabled : true;
            List<string> doNotTrans = TextProtector.ParseDoNotTranslateList(settings != null ? settings.DoNotTranslateList : "");

            using (ZipArchive zip = ZipFile.OpenRead(path))
            {
                List<ZipArchiveEntry> parts = GetWordTextEntries(zip);
                for (int i = 0; i < parts.Count; i++)
                {
                    ZipArchiveEntry entry = parts[i];
                    string partName = entry.FullName.Replace('\\', '/');
                    string layer = Path.GetFileNameWithoutExtension(partName);
                    res.PartNames.Add(layer);

                    XDocument doc = ReadXmlEntry(entry);
                    if (doc.Root == null) continue;

                    int pIdx = 0;
                    foreach (XElement p in doc.Root.Descendants(WNs + "p"))
                    {
                        string raw = ExtractParagraphText(p);
                        res.TotalTextUnits++;
                        if (!string.IsNullOrWhiteSpace(raw))
                        {
                            Dictionary<string, string> tokenMap;
                            string prot = TextProtector.Protect(raw, protectRegex, doNotTrans, out tokenMap);
                            if (TextProtector.IsTranslatable(prot))
                            {
                                ExtractedOccurrence occ = new ExtractedOccurrence();
                                occ.FileId = fileId;
                                occ.EntityIndex = pIdx;
                                occ.EntityHandle = partName + "|P" + pIdx.ToString(CultureInfo.InvariantCulture);
                                occ.EntityType = "DOCX_PARA";
                                occ.Layer = layer;
                                occ.BlockName = "";
                                occ.Section = partName;
                                occ.RawText = raw;
                                occ.ProtectedText = prot;
                                occ.TokenMap = tokenMap;
                                res.Occurrences.Add(occ);
                            }
                        }
                        pIdx++;
                    }
                }
            }

            return res;
        }

        public static int PatchDocx(
            string srcPath,
            string dstPath,
            List<ExtractedOccurrence> fileOccurrences,
            Dictionary<string, UniqueTranslationItem> uniqueById,
            StudioSettings settings,
            OfficeHeaderConfig headerCfg,
            bool autoFitLayout)
        {
            if (!File.Exists(srcPath)) throw new FileNotFoundException("Source DOCX not found.", srcPath);
            string dstDir = Path.GetDirectoryName(dstPath);
            if (!string.IsNullOrEmpty(dstDir) && !Directory.Exists(dstDir)) Directory.CreateDirectory(dstDir);
            File.Copy(srcPath, dstPath, true);

            Dictionary<string, string> handleToPatched = BuildHandlePatchMap(fileOccurrences, uniqueById, settings);
            int patchedCount = 0;

            using (ZipArchive zip = ZipFile.Open(dstPath, ZipArchiveMode.Update))
            {
                List<ZipArchiveEntry> parts = GetWordTextEntries(zip);
                for (int i = 0; i < parts.Count; i++)
                {
                    ZipArchiveEntry entry = parts[i];
                    string partName = entry.FullName.Replace('\\', '/');
                    XDocument doc = ReadXmlEntry(entry);
                    if (doc.Root == null) continue;

                    bool changed = false;
                    int pIdx = 0;
                    foreach (XElement p in doc.Root.Descendants(WNs + "p"))
                    {
                        string handle = partName + "|P" + pIdx.ToString(CultureInfo.InvariantCulture);
                        string val;
                        if (handleToPatched.TryGetValue(handle, out val))
                        {
                            if (ReplaceParagraphText(p, val))
                            {
                                patchedCount++;
                                changed = true;
                            }
                        }
                        pIdx++;
                    }

                    if (changed)
                    {
                        WriteXmlEntryNoBom(zip, entry.FullName, doc);
                    }
                }

                if (headerCfg != null && headerCfg.Enabled && headerCfg.ApplyWord)
                {
                    InjectCustomWordHeader(zip, headerCfg, Path.GetFileNameWithoutExtension(srcPath));
                }
            }

            return patchedCount;
        }

        private static void InjectCustomWordHeader(ZipArchive zip, OfficeHeaderConfig cfg, string fileBase)
        {
            // 1. Build word/header_les.xml (3-column borderless table with thin gold bottom rule)
            XDocument hdrDoc = BuildWordHeaderXml(cfg, fileBase);
            WriteXmlEntryNoBom(zip, "word/header_les.xml", hdrDoc);

            // 2. Ensure Override in [Content_Types].xml
            ZipArchiveEntry ctEntry = FindEntry(zip, "[Content_Types].xml");
            if (ctEntry != null)
            {
                XDocument ctDoc = ReadXmlEntry(ctEntry);
                if (ctDoc.Root != null)
                {
                    bool exists = false;
                    foreach (XElement ov in ctDoc.Root.Elements(CtNs + "Override"))
                    {
                        XAttribute pn = ov.Attribute("PartName");
                        if (pn != null && string.Equals(pn.Value, "/word/header_les.xml", StringComparison.OrdinalIgnoreCase))
                        {
                            exists = true;
                            break;
                        }
                    }
                    if (!exists)
                    {
                        ctDoc.Root.Add(new XElement(CtNs + "Override",
                            new XAttribute("PartName", "/word/header_les.xml"),
                            new XAttribute("ContentType", HeaderContentType)));
                        WriteXmlEntryNoBom(zip, ctEntry.FullName, ctDoc);
                    }
                }
            }

            // 3. Ensure Relationship in word/_rels/document.xml.rels
            string relId = "rIdLesHdr1";
            ZipArchiveEntry relsEntry = FindEntry(zip, "word/_rels/document.xml.rels");
            XDocument relsDoc;
            if (relsEntry != null)
            {
                relsDoc = ReadXmlEntry(relsEntry);
            }
            else
            {
                relsDoc = new XDocument(new XDeclaration("1.0", "UTF-8", "yes"),
                    new XElement(RelNs + "Relationships"));
            }

            if (relsDoc.Root != null)
            {
                HashSet<string> usedIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                string existingLesId = null;
                foreach (XElement rel in relsDoc.Root.Elements(RelNs + "Relationship"))
                {
                    XAttribute idA = rel.Attribute("Id");
                    XAttribute tgtA = rel.Attribute("Target");
                    if (idA != null) usedIds.Add(idA.Value);
                    if (tgtA != null && string.Equals(tgtA.Value, "header_les.xml", StringComparison.OrdinalIgnoreCase) && idA != null)
                    {
                        existingLesId = idA.Value;
                    }
                }
                if (!string.IsNullOrEmpty(existingLesId))
                {
                    relId = existingLesId;
                }
                else
                {
                    int n = 1;
                    while (usedIds.Contains(relId))
                    {
                        n++;
                        relId = "rIdLesHdr" + n.ToString(CultureInfo.InvariantCulture);
                    }
                    relsDoc.Root.Add(new XElement(RelNs + "Relationship",
                        new XAttribute("Id", relId),
                        new XAttribute("Type", HeaderRelType),
                        new XAttribute("Target", "header_les.xml")));
                    WriteXmlEntryNoBom(zip, "word/_rels/document.xml.rels", relsDoc);
                }
            }

            // 4. Insert <w:headerReference w:type="default" r:id="..."/> inside every <w:sectPr>
            ZipArchiveEntry docEntry = FindEntry(zip, "word/document.xml");
            if (docEntry != null)
            {
                XDocument wDoc = ReadXmlEntry(docEntry);
                if (wDoc.Root != null)
                {
                    XElement body = wDoc.Root.Element(WNs + "body");
                    if (body != null)
                    {
                        List<XElement> sectPrs = new List<XElement>(body.Descendants(WNs + "sectPr"));
                        if (sectPrs.Count == 0)
                        {
                            XElement sp = new XElement(WNs + "sectPr");
                            body.Add(sp);
                            sectPrs.Add(sp);
                        }
                        for (int i = 0; i < sectPrs.Count; i++)
                        {
                            XElement sectPr = sectPrs[i];
                            List<XElement> toRemove = new List<XElement>();
                            foreach (XElement hr in sectPr.Elements(WNs + "headerReference"))
                            {
                                XAttribute tp = hr.Attribute(WNs + "type");
                                if (tp == null || string.Equals(tp.Value, "default", StringComparison.OrdinalIgnoreCase))
                                {
                                    toRemove.Add(hr);
                                }
                            }
                            for (int r = 0; r < toRemove.Count; r++) toRemove[r].Remove();

                            sectPr.AddFirst(new XElement(WNs + "headerReference",
                                new XAttribute(WNs + "type", "default"),
                                new XAttribute(RNs + "id", relId)));
                        }
                        WriteXmlEntryNoBom(zip, docEntry.FullName, wDoc);
                    }
                }
            }
        }

        private static XDocument BuildWordHeaderXml(OfficeHeaderConfig cfg, string fileBase)
        {
            string fontName = string.IsNullOrWhiteSpace(cfg.FontName) ? "Arial" : cfg.FontName.Trim();
            int fontSz = cfg.FontSize > 4 && cfg.FontSize < 72 ? cfg.FontSize : 9;
            string halfPts = (fontSz * 2).ToString(CultureInfo.InvariantCulture);
            string colorHex = (cfg.ColorHex ?? "555555").Trim().TrimStart('#').ToUpperInvariant();
            if (colorHex.Length != 6) colorHex = "555555";
            string dateStr = DateTime.Now.ToString("yyyy-MM-dd");

            XElement tblPr = new XElement(WNs + "tblPr",
                new XElement(WNs + "tblW", new XAttribute(WNs + "w", "5000"), new XAttribute(WNs + "type", "pct")),
                new XElement(WNs + "tblBorders",
                    new XElement(WNs + "top", new XAttribute(WNs + "val", "none")),
                    new XElement(WNs + "left", new XAttribute(WNs + "val", "none")),
                    new XElement(WNs + "bottom", new XAttribute(WNs + "val", "single"), new XAttribute(WNs + "sz", "6"), new XAttribute(WNs + "space", "0"), new XAttribute(WNs + "color", "D5B477")),
                    new XElement(WNs + "right", new XAttribute(WNs + "val", "none")),
                    new XElement(WNs + "insideH", new XAttribute(WNs + "val", "none")),
                    new XElement(WNs + "insideV", new XAttribute(WNs + "val", "none"))));

            XElement tr = new XElement(WNs + "tr",
                BuildHeaderCell(cfg.LeftText, "left", fontName, halfPts, colorHex, cfg.Bold, fileBase, dateStr),
                BuildHeaderCell(cfg.CenterText, "center", fontName, halfPts, colorHex, cfg.Bold, fileBase, dateStr),
                BuildHeaderCell(cfg.RightText, "right", fontName, halfPts, colorHex, cfg.Bold, fileBase, dateStr));

            XElement hdr = new XElement(WNs + "hdr",
                new XAttribute(XNamespace.Xmlns + "w", WNs.NamespaceName),
                new XAttribute(XNamespace.Xmlns + "r", RNs.NamespaceName),
                new XElement(WNs + "tbl", tblPr, tr));

            return new XDocument(new XDeclaration("1.0", "UTF-8", "yes"), hdr);
        }

        private static XElement BuildHeaderCell(
            string rawTemplate, string jcVal, string fontName, string halfPts, string colorHex, bool bold,
            string fileBase, string dateStr)
        {
            string expanded = (rawTemplate ?? "")
                .Replace("{FILE}", fileBase ?? "")
                .Replace("{DATE}", dateStr ?? "");

            XElement p = new XElement(WNs + "p",
                new XElement(WNs + "pPr",
                    new XElement(WNs + "spacing", new XAttribute(WNs + "before", "0"), new XAttribute(WNs + "after", "40")),
                    new XElement(WNs + "jc", new XAttribute(WNs + "val", jcVal))));

            int pos = 0;
            while (pos < expanded.Length)
            {
                int iPage = expanded.IndexOf("{PAGE}", pos, StringComparison.OrdinalIgnoreCase);
                int iPages = expanded.IndexOf("{PAGES}", pos, StringComparison.OrdinalIgnoreCase);

                int next = -1;
                string tok = "";
                if (iPage >= 0 && (iPages < 0 || iPage <= iPages))
                {
                    next = iPage;
                    tok = "{PAGE}";
                }
                else if (iPages >= 0)
                {
                    next = iPages;
                    tok = "{PAGES}";
                }

                if (next < 0)
                {
                    p.Add(MakeStyledRun(expanded.Substring(pos), fontName, halfPts, colorHex, bold));
                    break;
                }
                if (next > pos)
                {
                    p.Add(MakeStyledRun(expanded.Substring(pos, next - pos), fontName, halfPts, colorHex, bold));
                }

                string instr = tok == "{PAGE}" ? "PAGE" : "NUMPAGES";
                p.Add(new XElement(WNs + "fldSimple",
                    new XAttribute(WNs + "instr", " " + instr + " "),
                    MakeStyledRun("1", fontName, halfPts, colorHex, bold)));
                pos = next + tok.Length;
            }

            return new XElement(WNs + "tc",
                new XElement(WNs + "tcPr",
                    new XElement(WNs + "tcW", new XAttribute(WNs + "w", "1666"), new XAttribute(WNs + "type", "pct"))),
                p);
        }

        private static XElement MakeStyledRun(string text, string fontName, string halfPts, string colorHex, bool bold)
        {
            XElement rPr = new XElement(WNs + "rPr",
                new XElement(WNs + "rFonts", new XAttribute(WNs + "ascii", fontName), new XAttribute(WNs + "hAnsi", fontName)),
                new XElement(WNs + "color", new XAttribute(WNs + "val", colorHex)),
                new XElement(WNs + "sz", new XAttribute(WNs + "val", halfPts)),
                new XElement(WNs + "szCs", new XAttribute(WNs + "val", halfPts)));
            if (bold) rPr.Add(new XElement(WNs + "b"));

            return new XElement(WNs + "r",
                rPr,
                new XElement(WNs + "t", new XAttribute(XmlSpaceAttr, "preserve"), text ?? ""));
        }

        private static string ExtractParagraphText(XElement p)
        {
            StringBuilder sb = new StringBuilder();
            bool inFieldCode = false;
            foreach (XElement r in p.Elements(WNs + "r"))
            {
                XElement fldChar = r.Element(WNs + "fldChar");
                if (fldChar != null)
                {
                    XAttribute ft = fldChar.Attribute(WNs + "fldCharType");
                    string fv = ft != null ? ft.Value : "";
                    if (fv == "begin") inFieldCode = true;
                    else if (fv == "separate" || fv == "end") inFieldCode = false;
                    continue;
                }
                if (inFieldCode || r.Element(WNs + "instrText") != null) continue;

                foreach (XElement t in r.Elements(WNs + "t"))
                {
                    sb.Append(t.Value);
                }
            }
            return sb.ToString();
        }

        private static bool ReplaceParagraphText(XElement p, string newText)
        {
            List<XElement> textNodes = new List<XElement>();
            bool inFieldCode = false;
            foreach (XElement r in p.Elements(WNs + "r"))
            {
                XElement fldChar = r.Element(WNs + "fldChar");
                if (fldChar != null)
                {
                    XAttribute ft = fldChar.Attribute(WNs + "fldCharType");
                    string fv = ft != null ? ft.Value : "";
                    if (fv == "begin") inFieldCode = true;
                    else if (fv == "separate" || fv == "end") inFieldCode = false;
                    continue;
                }
                if (inFieldCode || r.Element(WNs + "instrText") != null) continue;

                foreach (XElement t in r.Elements(WNs + "t"))
                {
                    textNodes.Add(t);
                }
            }
            if (textNodes.Count == 0) return false;

            textNodes[0].SetAttributeValue(XmlSpaceAttr, "preserve");
            textNodes[0].Value = newText;
            for (int i = 1; i < textNodes.Count; i++)
            {
                textNodes[i].Value = "";
            }
            return true;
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
                restored = CleanXmlText(restored).Replace("\\P", " ");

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

        private static List<ZipArchiveEntry> GetWordTextEntries(ZipArchive zip)
        {
            List<ZipArchiveEntry> list = new List<ZipArchiveEntry>();
            for (int i = 0; i < zip.Entries.Count; i++)
            {
                ZipArchiveEntry e = zip.Entries[i];
                string norm = e.FullName.Replace('\\', '/');
                if (string.Equals(norm, "word/document.xml", StringComparison.OrdinalIgnoreCase) ||
                    (norm.StartsWith("word/header", StringComparison.OrdinalIgnoreCase) && norm.EndsWith(".xml", StringComparison.OrdinalIgnoreCase)) ||
                    (norm.StartsWith("word/footer", StringComparison.OrdinalIgnoreCase) && norm.EndsWith(".xml", StringComparison.OrdinalIgnoreCase)))
                {
                    list.Add(e);
                }
            }
            list.Sort(delegate(ZipArchiveEntry a, ZipArchiveEntry b)
            {
                bool aDoc = string.Equals(a.FullName.Replace('\\', '/'), "word/document.xml", StringComparison.OrdinalIgnoreCase);
                bool bDoc = string.Equals(b.FullName.Replace('\\', '/'), "word/document.xml", StringComparison.OrdinalIgnoreCase);
                if (aDoc != bDoc) return aDoc ? -1 : 1;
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

        private static string CleanXmlText(string text)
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

        public static void CreateSampleDocx(string path)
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
                    "<Override PartName=\"/word/document.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml\"/>" +
                    "</Types>");

                WriteStringEntry(zip, "_rels/.rels",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">" +
                    "<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"word/document.xml\"/>" +
                    "</Relationships>");

                WriteStringEntry(zip, "word/_rels/document.xml.rels",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    "<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\"/>");

                WriteStringEntry(zip, "word/document.xml",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" +
                    "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">" +
                    "<w:body>" +
                    "<w:p><w:r><w:t>Thuyết minh kết cấu móng tuabin gió</w:t></w:r></w:p>" +
                    "<w:p><w:r><w:t>Cường độ bê tông C35 và cốt thép HRB400</w:t></w:r></w:p>" +
                    "<w:sectPr><w:pgSz w:w=\"11906\" w:h=\"16838\"/></w:sectPr>" +
                    "</w:body></w:document>");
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
