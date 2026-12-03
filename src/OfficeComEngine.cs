using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;

namespace LeonardoEngineerStudio
{
    public static class OfficeComEngine
    {
        [DllImport("user32.dll")]
        private static extern uint GetWindowThreadProcessId(IntPtr hWnd, out uint lpdwProcessId);

        public static bool IsCadExtension(string ext)
        {
            string e = (ext ?? "").Trim().ToLowerInvariant();
            return e == ".dwg" || e == ".dxf";
        }

        public static bool IsExcelExtension(string ext)
        {
            string e = (ext ?? "").Trim().ToLowerInvariant();
            return e == ".xls" || e == ".xlsx" || e == ".xlsm" || e == ".xlsb" || e == ".xltx" || e == ".xltm";
        }

        public static bool IsWordExtension(string ext)
        {
            string e = (ext ?? "").Trim().ToLowerInvariant();
            return e == ".doc" || e == ".docx" || e == ".docm" || e == ".rtf";
        }

        public static bool IsOfficeExtension(string ext)
        {
            return IsExcelExtension(ext) || IsWordExtension(ext);
        }

        public static bool IsSupportedExtension(string ext)
        {
            return IsCadExtension(ext) || IsOfficeExtension(ext);
        }

        public static bool IsExcelAvailable()
        {
            try { return Type.GetTypeFromProgID("Excel.Application") != null; }
            catch { return false; }
        }

        public static bool IsWordAvailable()
        {
            try { return Type.GetTypeFromProgID("Word.Application") != null; }
            catch { return false; }
        }

        // Pure IDispatch reflection helpers — immune to Office TypeLib / PIA version mismatch (0x8002802B)
        internal static object ComGet(object target, string name, params object[] args)
        {
            return target.GetType().InvokeMember(name, BindingFlags.GetProperty, null, target, args != null && args.Length > 0 ? args : null);
        }

        internal static void ComSet(object target, string name, object val)
        {
            target.GetType().InvokeMember(name, BindingFlags.SetProperty, null, target, new object[] { val });
        }

        internal static object ComCall(object target, string name, params object[] args)
        {
            return target.GetType().InvokeMember(name, BindingFlags.InvokeMethod, null, target, args != null && args.Length > 0 ? args : null);
        }

        public static bool NormalizeLogoToPng(string inputPath, out string pngPath, out string error)
        {
            pngPath = "";
            error = "";
            try
            {
                if (string.IsNullOrWhiteSpace(inputPath) || !File.Exists(inputPath))
                {
                    error = "Logo file does not exist.";
                    return false;
                }

                string ext = Path.GetExtension(inputPath).ToLowerInvariant();
                string cacheDir = Path.Combine(Path.GetTempPath(), "les_logos");
                Directory.CreateDirectory(cacheDir);
                string outPng = Path.Combine(cacheDir, "logo_" + Math.Abs(inputPath.ToLowerInvariant().GetHashCode()) + "_" + File.GetLastWriteTimeUtc(inputPath).Ticks + ".png");
                if (File.Exists(outPng) && new FileInfo(outPng).Length > 64)
                {
                    pngPath = outPng;
                    return true;
                }

                if (ext == ".ico")
                {
                    using (Icon ic = new Icon(inputPath, 256, 256))
                    using (Bitmap bmp = ic.ToBitmap())
                    {
                        SaveResizedPng(bmp, outPng, 900);
                    }
                    pngPath = outPng;
                    return true;
                }

                if (ext == ".svg" || ext == ".webp" || ext == ".avif")
                {
                    if (TryConvertRasterWithEdge(inputPath, outPng))
                    {
                        pngPath = outPng;
                        return true;
                    }
                    error = "Định dạng " + ext + " không giải mã được. Hãy dùng PNG, JPG, BMP, GIF, ICO hoặc TIFF.";
                    return false;
                }

                using (Image img = Image.FromFile(inputPath))
                using (Bitmap bmp = new Bitmap(img))
                {
                    SaveResizedPng(bmp, outPng, 900);
                }
                pngPath = outPng;
                return true;
            }
            catch (Exception ex)
            {
                error = "Không đọc được file logo: " + ex.Message;
                return false;
            }
        }

        public static string GetLogoDataUri(string inputPath)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(inputPath) || !File.Exists(inputPath)) return "";
                string ext = Path.GetExtension(inputPath).ToLowerInvariant();
                if (ext == ".svg")
                {
                    return "data:image/svg+xml;base64," + Convert.ToBase64String(File.ReadAllBytes(inputPath));
                }
                string png;
                string err;
                if (NormalizeLogoToPng(inputPath, out png, out err) && File.Exists(png))
                {
                    return "data:image/png;base64," + Convert.ToBase64String(File.ReadAllBytes(png));
                }
                return "";
            }
            catch
            {
                return "";
            }
        }

        private static void SaveResizedPng(Bitmap src, string outPng, int maxDim)
        {
            int w = src.Width;
            int h = src.Height;
            if (w <= maxDim && h <= maxDim && src.PixelFormat == PixelFormat.Format32bppArgb)
            {
                src.Save(outPng, ImageFormat.Png);
                return;
            }
            double scale = (w > maxDim || h > maxDim) ? Math.Min((double)maxDim / w, (double)maxDim / h) : 1.0;
            int nw = Math.Max(1, (int)Math.Round(w * scale));
            int nh = Math.Max(1, (int)Math.Round(h * scale));
            using (Bitmap dst = new Bitmap(nw, nh, PixelFormat.Format32bppArgb))
            using (Graphics g = Graphics.FromImage(dst))
            {
                g.SmoothingMode = SmoothingMode.HighQuality;
                g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                g.Clear(Color.Transparent);
                g.DrawImage(src, 0, 0, nw, nh);
                dst.Save(outPng, ImageFormat.Png);
            }
        }

        private static bool TryConvertRasterWithEdge(string inputPath, string outPng)
        {
            try
            {
                string[] edgeCandidates = new string[]
                {
                    @"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
                    @"C:\Program Files\Microsoft\Edge\Application\msedge.exe"
                };
                string edge = null;
                for (int i = 0; i < edgeCandidates.Length; i++)
                {
                    if (File.Exists(edgeCandidates[i])) { edge = edgeCandidates[i]; break; }
                }
                if (edge == null) return false;

                string htmlPath = Path.Combine(Path.GetTempPath(), "les_img_" + Guid.NewGuid().ToString("N") + ".html");
                string uri = new Uri(Path.GetFullPath(inputPath)).AbsoluteUri;
                File.WriteAllText(htmlPath, "<html><body style='margin:0;background:transparent'><img src='" + uri + "' style='max-width:480px;max-height:240px;display:block'/></body></html>", Encoding.UTF8);
                try
                {
                    ProcessStartInfo psi = new ProcessStartInfo();
                    psi.FileName = edge;
                    psi.Arguments = "--headless --disable-gpu --default-background-color=00000000 --window-size=480,240 --screenshot=\"" + outPng + "\" \"" + new Uri(htmlPath).AbsoluteUri + "\"";
                    psi.UseShellExecute = false;
                    psi.CreateNoWindow = true;
                    using (Process p = Process.Start(psi))
                    {
                        p.WaitForExit(12000);
                    }
                    return File.Exists(outPng) && new FileInfo(outPng).Length > 200;
                }
                finally
                {
                    try { if (File.Exists(htmlPath)) File.Delete(htmlPath); } catch { }
                }
            }
            catch
            {
                return false;
            }
        }

        // =========================================================================
        // EXCEL COM ENGINE (.xls, .xlsx, .xlsm, .xlsb, .xltx, .xltm)
        // =========================================================================

        public static OfficeScanResult ScanExcelCom(string path, string fileId, StudioSettings settings)
        {
            OfficeScanResult result = null;
            Exception capturedEx = null;
            RunInSta(delegate
            {
                try { result = ScanExcelComCore(path, fileId, settings); }
                catch (Exception ex) { capturedEx = ex; }
            });
            if (capturedEx != null) throw capturedEx;
            return result ?? new OfficeScanResult();
        }

        private static OfficeScanResult ScanExcelComCore(string path, string fileId, StudioSettings settings)
        {
            OfficeScanResult res = new OfficeScanResult();
            if (!File.Exists(path)) return res;

            bool protectRegex = settings != null ? settings.ExcludeRegexEnabled : true;
            List<string> doNotTrans = TextProtector.ParseDoNotTranslateList(settings != null ? settings.DoNotTranslateList : "");

            Type xlType = Type.GetTypeFromProgID("Excel.Application", true);
            object app = null;
            object books = null;
            object wb = null;
            uint ownedPid = 0;

            try
            {
                app = Activator.CreateInstance(xlType);
                ownedPid = TryGetHwndPid(app);
                ComSet(app, "Visible", false);
                ComSet(app, "DisplayAlerts", false);
                ComSet(app, "ScreenUpdating", false);
                ComSet(app, "EnableEvents", false);
                try { ComSet(app, "AutomationSecurity", 3); } catch { }

                books = ComGet(app, "Workbooks");
                wb = ComCall(books, "Open", Path.GetFullPath(path), 0, true);

                object sheets = ComGet(wb, "Worksheets");
                int sheetCount = Convert.ToInt32(ComGet(sheets, "Count"));
                for (int s = 1; s <= sheetCount; s++)
                {
                    object ws = ComGet(sheets, "Item", s);
                    string sheetName = "Sheet" + s;
                    try { sheetName = Convert.ToString(ComGet(ws, "Name")); } catch { }
                    res.PartNames.Add(sheetName);

                    object usedRange = null;
                    try
                    {
                        usedRange = ComGet(ws, "UsedRange");
                        object valObj = ComGet(usedRange, "Value2");
                        object formObj = null;
                        try { formObj = ComGet(usedRange, "Formula"); } catch { }

                        int firstRow = Convert.ToInt32(ComGet(usedRange, "Row"));
                        int firstCol = Convert.ToInt32(ComGet(usedRange, "Column"));

                        if (valObj is Array)
                        {
                            Array va = (Array)valObj;
                            Array fa = formObj as Array;
                            int rLo = va.GetLowerBound(0), rHi = va.GetUpperBound(0);
                            int cLo = va.GetLowerBound(1), cHi = va.GetUpperBound(1);

                            for (int r = rLo; r <= rHi; r++)
                            {
                                for (int c = cLo; c <= cHi; c++)
                                {
                                    object cv = va.GetValue(r, c);
                                    string raw = cv as string;
                                    if (string.IsNullOrWhiteSpace(raw)) continue;

                                    if (fa != null)
                                    {
                                        string fm = fa.GetValue(r, c) as string;
                                        if (!string.IsNullOrEmpty(fm) && fm.StartsWith("=")) continue;
                                    }

                                    int absRow = firstRow + (r - rLo);
                                    int absCol = firstCol + (c - cLo);
                                    res.TotalTextUnits++;
                                    TryAddExcelOccurrence(res, fileId, res.TotalTextUnits - 1, s, absRow, absCol, sheetName, raw, protectRegex, doNotTrans);
                                }
                            }
                        }
                        else if (valObj is string)
                        {
                            string raw = (string)valObj;
                            string fm = formObj as string;
                            if (!string.IsNullOrWhiteSpace(raw) && (string.IsNullOrEmpty(fm) || !fm.StartsWith("=")))
                            {
                                res.TotalTextUnits++;
                                TryAddExcelOccurrence(res, fileId, res.TotalTextUnits - 1, s, firstRow, firstCol, sheetName, raw, protectRegex, doNotTrans);
                            }
                        }
                    }
                    finally
                    {
                        ReleaseCom(usedRange);
                        ReleaseCom(ws);
                    }
                }
                ReleaseCom(sheets);
            }
            finally
            {
                CloseExcelQuietly(app, books, wb, ownedPid);
            }
            return res;
        }

        private static void TryAddExcelOccurrence(
            OfficeScanResult res, string fileId, int idx, int sheetIdx, int row, int col,
            string sheetName, string raw, bool protectRegex, List<string> doNotTrans)
        {
            Dictionary<string, string> tokenMap;
            string prot = TextProtector.Protect(raw, protectRegex, doNotTrans, out tokenMap);
            if (!TextProtector.IsTranslatable(prot)) return;

            ExtractedOccurrence occ = new ExtractedOccurrence();
            occ.FileId = fileId;
            occ.EntityIndex = idx;
            occ.EntityHandle = string.Format(CultureInfo.InvariantCulture, "XL:{0}:{1}:{2}", sheetIdx, row, col);
            occ.EntityType = "EXCEL_CELL";
            occ.Layer = sheetName;
            occ.BlockName = "";
            occ.Section = sheetName;
            occ.RawText = raw;
            occ.ProtectedText = prot;
            occ.TokenMap = tokenMap;
            res.Occurrences.Add(occ);
        }

        public static int PatchExcelCom(
            string srcPath,
            string dstPath,
            List<ExtractedOccurrence> fileOccurrences,
            Dictionary<string, UniqueTranslationItem> uniqueById,
            StudioSettings settings,
            OfficeHeaderConfig headerCfg,
            bool autoFitLayout)
        {
            int patched = 0;
            Exception capturedEx = null;
            RunInSta(delegate
            {
                try { patched = PatchExcelComCore(srcPath, dstPath, fileOccurrences, uniqueById, settings, headerCfg, autoFitLayout); }
                catch (Exception ex) { capturedEx = ex; }
            });
            if (capturedEx != null) throw capturedEx;
            return patched;
        }

        private static int PatchExcelComCore(
            string srcPath,
            string dstPath,
            List<ExtractedOccurrence> fileOccurrences,
            Dictionary<string, UniqueTranslationItem> uniqueById,
            StudioSettings settings,
            OfficeHeaderConfig headerCfg,
            bool autoFitLayout)
        {
            if (!File.Exists(srcPath)) throw new FileNotFoundException("Excel source not found.", srcPath);
            string dstDir = Path.GetDirectoryName(dstPath);
            if (!string.IsNullOrEmpty(dstDir) && !Directory.Exists(dstDir)) Directory.CreateDirectory(dstDir);

            string ext = Path.GetExtension(srcPath);
            string workCopy = Path.Combine(Path.GetTempPath(), "les_xl_work_" + Guid.NewGuid().ToString("N") + ext);
            string outStage = Path.Combine(Path.GetTempPath(), "les_xl_out_" + Guid.NewGuid().ToString("N") + ext);
            File.Copy(srcPath, workCopy, true);

            Dictionary<int, List<KeyValuePair<string, string>>> patchesBySheet = BuildExcelPatchesBySheet(fileOccurrences, uniqueById, settings);
            string logoPng = "";
            if (headerCfg != null && headerCfg.Enabled && headerCfg.ApplyExcel && !string.IsNullOrWhiteSpace(headerCfg.LogoPath))
            {
                string logoErr;
                NormalizeLogoToPng(headerCfg.LogoPath, out logoPng, out logoErr);
            }

            Type xlType = Type.GetTypeFromProgID("Excel.Application", true);
            object app = null;
            object books = null;
            object wb = null;
            uint ownedPid = 0;
            int patchedCount = 0;

            try
            {
                app = Activator.CreateInstance(xlType);
                ownedPid = TryGetHwndPid(app);
                ComSet(app, "Visible", false);
                ComSet(app, "DisplayAlerts", false);
                ComSet(app, "ScreenUpdating", false);
                ComSet(app, "EnableEvents", false);
                try { ComSet(app, "AutomationSecurity", 3); } catch { }

                books = ComGet(app, "Workbooks");
                wb = ComCall(books, "Open", workCopy, 0, false);
                int origFormat = Convert.ToInt32(ComGet(wb, "FileFormat"));

                object sheets = ComGet(wb, "Worksheets");
                int sheetCount = Convert.ToInt32(ComGet(sheets, "Count"));
                string fileBase = Path.GetFileNameWithoutExtension(srcPath);

                for (int s = 1; s <= sheetCount; s++)
                {
                    object ws = ComGet(sheets, "Item", s);
                    try
                    {
                        List<KeyValuePair<string, string>> cellPatches;
                        if (patchesBySheet.TryGetValue(s, out cellPatches))
                        {
                            for (int i = 0; i < cellPatches.Count; i++)
                            {
                                string[] rc = cellPatches[i].Key.Split(':');
                                int r = int.Parse(rc[0], CultureInfo.InvariantCulture);
                                int c = int.Parse(rc[1], CultureInfo.InvariantCulture);
                                string val = cellPatches[i].Value;
                                if (val.StartsWith("=")) val = "'" + val;

                                object cell = ComGet(ws, "Cells", r, c);
                                try
                                {
                                    ComSet(cell, "Value2", val);
                                    if (autoFitLayout && val.Length > 18)
                                    {
                                        try { ComSet(cell, "WrapText", true); } catch { }
                                    }
                                    patchedCount++;
                                }
                                finally
                                {
                                    ReleaseCom(cell);
                                }
                            }

                            if (autoFitLayout)
                            {
                                object ur = null;
                                object cols = null;
                                try
                                {
                                    ur = ComGet(ws, "UsedRange");
                                    cols = ComGet(ur, "Columns");
                                    ComCall(cols, "AutoFit");
                                }
                                catch { }
                                finally
                                {
                                    ReleaseCom(cols);
                                    ReleaseCom(ur);
                                }
                            }
                        }

                        if (headerCfg != null && headerCfg.Enabled && headerCfg.ApplyExcel)
                        {
                            if (string.Equals(headerCfg.HeaderAnchorMode, "PageMargin", StringComparison.OrdinalIgnoreCase))
                            {
                                ApplyExcelComHeader(ws, headerCfg, fileBase, logoPng);
                            }
                            else
                            {
                                ExcelPrintStudioEngine.ApplyTableAnchoredHeaderAutoOnSheet(ws, headerCfg, fileBase, logoPng);
                            }
                        }
                    }
                    finally
                    {
                        ReleaseCom(ws);
                    }
                }
                ReleaseCom(sheets);

                if (File.Exists(outStage)) File.Delete(outStage);
                ComCall(wb, "SaveAs", outStage, origFormat);
                ComCall(wb, "Close", false);
                ReleaseCom(wb);
                wb = null;

                File.Copy(outStage, dstPath, true);
                return patchedCount;
            }
            finally
            {
                CloseExcelQuietly(app, books, wb, ownedPid);
                try { if (File.Exists(workCopy)) File.Delete(workCopy); } catch { }
                try { if (File.Exists(outStage)) File.Delete(outStage); } catch { }
            }
        }

        internal static void ApplyExcelComHeader(object ws, OfficeHeaderConfig cfg, string fileBase, string logoPng)
        {
            object ps = null;
            try
            {
                ps = ComGet(ws, "PageSetup");
                try { ComSet(ps, "ScaleWithDocHeaderFooter", false); } catch { }
                try { ComSet(ps, "AlignMarginsHeaderFooter", true); } catch { }
                try { ComSet(ps, "HeaderMargin", 14.0); } catch { }
                string fontName = string.IsNullOrWhiteSpace(cfg.FontName) ? "Arial" : cfg.FontName.Replace("\"", "").Trim();
                int fontSize = cfg.FontSize > 4 && cfg.FontSize < 72 ? cfg.FontSize : 9;
                string styleTag = "&\"" + fontName + "," + (cfg.Bold ? "Bold" : "Regular") + "\"&" + fontSize.ToString(CultureInfo.InvariantCulture);
                string hex = (cfg.ColorHex ?? "").Trim().TrimStart('#').ToUpperInvariant();
                if (hex.Length == 6) styleTag += "&K" + hex;

                string left = FormatExcelHeaderSlot(cfg.LeftText, fileBase, styleTag);
                string center = FormatExcelHeaderSlot(cfg.CenterText, fileBase, styleTag);
                string right = FormatExcelHeaderSlot(cfg.RightText, fileBase, styleTag);

                double minTop = 14.0 + (fontSize * 1.8) + 18.0;
                string pos = (cfg.LogoPosition ?? "left").Trim().ToLowerInvariant();
                if (!string.IsNullOrEmpty(logoPng) && File.Exists(logoPng))
                {
                    int mm = cfg.LogoHeightMm >= 4 && cfg.LogoHeightMm <= 50 ? cfg.LogoHeightMm : 14;
                    float heightPt = mm * 2.83465f;
                    minTop = Math.Max(minTop, 14.0 + heightPt + 24.0);
                    object pic = null;
                    try
                    {
                        if (pos == "center")
                        {
                            pic = ComGet(ps, "CenterHeaderPicture");
                            center = string.IsNullOrEmpty(center) ? "&G" : ("&G " + center);
                        }
                        else if (pos == "right")
                        {
                            pic = ComGet(ps, "RightHeaderPicture");
                            right = string.IsNullOrEmpty(right) ? "&G" : (right + " &G");
                        }
                        else
                        {
                            pic = ComGet(ps, "LeftHeaderPicture");
                            left = string.IsNullOrEmpty(left) ? "&G" : ("&G " + left);
                        }
                        ComSet(pic, "Filename", logoPng);
                        try { ComSet(pic, "LockAspectRatio", -1); } catch { }
                        try { ComSet(pic, "Height", heightPt); } catch { }
                    }
                    finally
                    {
                        ReleaseCom(pic);
                    }
                }

                try
                {
                    if (Convert.ToDouble(ComGet(ps, "TopMargin")) < minTop) ComSet(ps, "TopMargin", minTop);
                }
                catch { }

                ComSet(ps, "LeftHeader", Truncate255(left));
                ComSet(ps, "CenterHeader", Truncate255(center));
                ComSet(ps, "RightHeader", Truncate255(right));
            }
            finally
            {
                ReleaseCom(ps);
            }
        }

        private static string FormatExcelHeaderSlot(string raw, string fileBase, string styleTag)
        {
            if (string.IsNullOrWhiteSpace(raw)) return "";
            string expanded = raw
                .Replace("&", "&&")
                .Replace("{FILE}", fileBase ?? "")
                .Replace("{DATE}", DateTime.Now.ToString("yyyy-MM-dd"))
                .Replace("{PAGE}", "&P")
                .Replace("{PAGES}", "&N");
            return styleTag + expanded;
        }

        private static string Truncate255(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            return s.Length <= 255 ? s : s.Substring(0, 255);
        }

        public static CadPrintResult PrintExcelToPdfCom(string excelPath, CadPrintOptions opt, Action<string> log)
        {
            return ExcelPrintStudioEngine.PrintExcelWithPlanCom(excelPath, null, opt, null, false, log);
        }

        // =========================================================================
        // WORD COM ENGINE (.doc, .docx, .docm, .rtf)
        // =========================================================================

        public static OfficeScanResult ScanWordCom(string path, string fileId, StudioSettings settings)
        {
            OfficeScanResult result = null;
            Exception capturedEx = null;
            RunInSta(delegate
            {
                try { result = ScanWordComCore(path, fileId, settings); }
                catch (Exception ex) { capturedEx = ex; }
            });
            if (capturedEx != null) throw capturedEx;
            return result ?? new OfficeScanResult();
        }

        private static OfficeScanResult ScanWordComCore(string path, string fileId, StudioSettings settings)
        {
            OfficeScanResult res = new OfficeScanResult();
            if (!File.Exists(path)) return res;

            bool protectRegex = settings != null ? settings.ExcludeRegexEnabled : true;
            List<string> doNotTrans = TextProtector.ParseDoNotTranslateList(settings != null ? settings.DoNotTranslateList : "");

            Type wdType = Type.GetTypeFromProgID("Word.Application", true);
            object app = null;
            object docs = null;
            object doc = null;
            uint ownedPid = 0;

            try
            {
                app = Activator.CreateInstance(wdType);
                ownedPid = TryGetHwndPid(app);
                ComSet(app, "Visible", false);
                try { ComSet(app, "DisplayAlerts", 0); } catch { }
                try { ComSet(app, "AutomationSecurity", 3); } catch { }

                docs = ComGet(app, "Documents");
                doc = ComCall(docs, "Open", Path.GetFullPath(path), false, true, false);

                object paras = ComGet(doc, "Paragraphs");
                int count = Convert.ToInt32(ComGet(paras, "Count"));
                for (int i = 1; i <= count; i++)
                {
                    object p = ComCall(paras, "Item", i);
                    object r = null;
                    try
                    {
                        r = ComGet(p, "Range");
                        string raw = CleanWordParaText(Convert.ToString(ComGet(r, "Text")));
                        res.TotalTextUnits++;
                        if (string.IsNullOrWhiteSpace(raw)) continue;

                        Dictionary<string, string> tokenMap;
                        string prot = TextProtector.Protect(raw, protectRegex, doNotTrans, out tokenMap);
                        if (!TextProtector.IsTranslatable(prot)) continue;

                        ExtractedOccurrence occ = new ExtractedOccurrence();
                        occ.FileId = fileId;
                        occ.EntityIndex = i;
                        occ.EntityHandle = "WD:P:" + i.ToString(CultureInfo.InvariantCulture);
                        occ.EntityType = "WORD_PARA";
                        occ.Layer = "Document";
                        occ.BlockName = "";
                        occ.Section = "Document";
                        occ.RawText = raw;
                        occ.ProtectedText = prot;
                        occ.TokenMap = tokenMap;
                        res.Occurrences.Add(occ);
                    }
                    finally
                    {
                        ReleaseCom(r);
                        ReleaseCom(p);
                    }
                }
                ReleaseCom(paras);
                res.PartNames.Add("Document");
            }
            finally
            {
                CloseWordQuietly(app, docs, doc, ownedPid);
            }
            return res;
        }

        public static int PatchWordCom(
            string srcPath,
            string dstPath,
            List<ExtractedOccurrence> fileOccurrences,
            Dictionary<string, UniqueTranslationItem> uniqueById,
            StudioSettings settings,
            OfficeHeaderConfig headerCfg)
        {
            int patched = 0;
            Exception capturedEx = null;
            RunInSta(delegate
            {
                try { patched = PatchWordComCore(srcPath, dstPath, fileOccurrences, uniqueById, settings, headerCfg); }
                catch (Exception ex) { capturedEx = ex; }
            });
            if (capturedEx != null) throw capturedEx;
            return patched;
        }

        private static int PatchWordComCore(
            string srcPath,
            string dstPath,
            List<ExtractedOccurrence> fileOccurrences,
            Dictionary<string, UniqueTranslationItem> uniqueById,
            StudioSettings settings,
            OfficeHeaderConfig headerCfg)
        {
            if (!File.Exists(srcPath)) throw new FileNotFoundException("Word source not found.", srcPath);
            string dstDir = Path.GetDirectoryName(dstPath);
            if (!string.IsNullOrEmpty(dstDir) && !Directory.Exists(dstDir)) Directory.CreateDirectory(dstDir);

            string ext = Path.GetExtension(srcPath);
            string workCopy = Path.Combine(Path.GetTempPath(), "les_wd_work_" + Guid.NewGuid().ToString("N") + ext);
            string outStage = Path.Combine(Path.GetTempPath(), "les_wd_out_" + Guid.NewGuid().ToString("N") + ext);
            File.Copy(srcPath, workCopy, true);

            Dictionary<int, string> paraPatches = BuildWordParaPatchMap(fileOccurrences, uniqueById, settings);
            string logoPng = "";
            if (headerCfg != null && headerCfg.Enabled && headerCfg.ApplyWord && !string.IsNullOrWhiteSpace(headerCfg.LogoPath))
            {
                string logoErr;
                NormalizeLogoToPng(headerCfg.LogoPath, out logoPng, out logoErr);
            }

            Type wdType = Type.GetTypeFromProgID("Word.Application", true);
            object app = null;
            object docs = null;
            object doc = null;
            uint ownedPid = 0;
            int patchedCount = 0;

            try
            {
                app = Activator.CreateInstance(wdType);
                ownedPid = TryGetHwndPid(app);
                ComSet(app, "Visible", false);
                try { ComSet(app, "DisplayAlerts", 0); } catch { }
                try { ComSet(app, "AutomationSecurity", 3); } catch { }

                docs = ComGet(app, "Documents");
                doc = ComCall(docs, "Open", workCopy, false, false, false);
                int origFormat = Convert.ToInt32(ComGet(doc, "SaveFormat"));

                object paras = ComGet(doc, "Paragraphs");
                int count = Convert.ToInt32(ComGet(paras, "Count"));
                foreach (KeyValuePair<int, string> kv in paraPatches)
                {
                    if (kv.Key < 1 || kv.Key > count) continue;
                    object p = ComCall(paras, "Item", kv.Key);
                    object r = null;
                    try
                    {
                        r = ComGet(p, "Range");
                        string rawFull = Convert.ToString(ComGet(r, "Text"));
                        int trimEnd = 0;
                        while (rawFull != null && trimEnd < rawFull.Length &&
                               (rawFull[rawFull.Length - 1 - trimEnd] == '\r' || rawFull[rawFull.Length - 1 - trimEnd] == '\a'))
                        {
                            trimEnd++;
                        }
                        int startPos = Convert.ToInt32(ComGet(r, "Start"));
                        int endPos = Convert.ToInt32(ComGet(r, "End")) - trimEnd;
                        if (endPos > startPos)
                        {
                            ComCall(r, "SetRange", startPos, endPos);
                            ComSet(r, "Text", kv.Value);
                            patchedCount++;
                        }
                    }
                    finally
                    {
                        ReleaseCom(r);
                        ReleaseCom(p);
                    }
                }
                ReleaseCom(paras);

                if (headerCfg != null && headerCfg.Enabled && headerCfg.ApplyWord)
                {
                    ApplyWordComHeader(doc, headerCfg, Path.GetFileNameWithoutExtension(srcPath), logoPng);
                }

                if (File.Exists(outStage)) File.Delete(outStage);
                ComCall(doc, "SaveAs2", outStage, origFormat);
                ComCall(doc, "Close", 0);
                ReleaseCom(doc);
                doc = null;

                File.Copy(outStage, dstPath, true);
                return patchedCount;
            }
            finally
            {
                CloseWordQuietly(app, docs, doc, ownedPid);
                try { if (File.Exists(workCopy)) File.Delete(workCopy); } catch { }
                try { if (File.Exists(outStage)) File.Delete(outStage); } catch { }
            }
        }

        private static void ApplyWordComHeader(object doc, OfficeHeaderConfig cfg, string fileBase, string logoPng)
        {
            object sections = ComGet(doc, "Sections");
            int secCount = Convert.ToInt32(ComGet(sections, "Count"));
            string dateStr = DateTime.Now.ToString("yyyy-MM-dd");
            string fontName = string.IsNullOrWhiteSpace(cfg.FontName) ? "Arial" : cfg.FontName.Trim();
            float fontSize = cfg.FontSize > 4 && cfg.FontSize < 72 ? cfg.FontSize : 9f;
            int rgbOle = ParseHexColorToOleRgb(cfg.ColorHex);
            int accentOle = ParseHexColorToOleRgb(cfg.AccentHex ?? "#D5B477");
            string pos = (cfg.LogoPosition ?? "left").Trim().ToLowerInvariant();
            int mm = cfg.LogoHeightMm >= 4 && cfg.LogoHeightMm <= 50 ? cfg.LogoHeightMm : 14;
            float heightPt = mm * 2.83465f;

            // Determine layout mode: 4Slot (default) or 3Slot
            bool is4Slot = string.IsNullOrWhiteSpace(cfg.LayoutMode) || string.Equals(cfg.LayoutMode, "4Slot", StringComparison.OrdinalIgnoreCase);
            int numCols = is4Slot ? 4 : 3;

            for (int s = 1; s <= secCount; s++)
            {
                object sec = ComCall(sections, "Item", s);
                object headers = null;
                object hdr = null;
                object rng = null;
                object tables = null;
                object tbl = null;
                try
                {
                    // Get section name for {SHEET} placeholder (use section index as fallback)
                    string sectionName = "Section " + s;

                    headers = ComGet(sec, "Headers");
                    hdr = ComCall(headers, "Item", 1);
                    try { ComSet(hdr, "LinkToPrevious", false); } catch { }
                    rng = ComGet(hdr, "Range");
                    ComSet(rng, "Text", "");

                    tables = ComGet(rng, "Tables");
                    tbl = ComCall(tables, "Add", rng, 1, numCols);
                    try
                    {
                        object borders = ComGet(tbl, "Borders");
                        ComSet(borders, "Enable", 0);
                        object bot = ComCall(borders, "Item", -3);
                        ComSet(bot, "LineStyle", 1);
                        ComSet(bot, "LineWidth", 6);
                        ComSet(bot, "Color", accentOle);
                        ReleaseCom(bot);
                        ReleaseCom(borders);
                    }
                    catch { }

                    if (is4Slot)
                    {
                        // 4Slot: [Logo] | [CompanyName] | [DocCode] | [SubCode]
                        string companyTxt = ExpandWordHeaderText(cfg.CompanyName, fileBase, dateStr, sectionName);
                        string docCodeTxt = ExpandWordHeaderText(cfg.DocCode, fileBase, dateStr, sectionName);
                        string subCodeTxt = ExpandWordHeaderText(cfg.SubCode, fileBase, dateStr, sectionName);

                        FillWordHeaderCell(tbl, 1, 0, "", fileBase, dateStr, fontName, fontSize, cfg.Bold, rgbOle,
                            logoPng, heightPt);
                        FillWordHeaderCellWithLineBreaks(tbl, 2, 0, companyTxt, fontName, fontSize, cfg.Bold, rgbOle);
                        FillWordHeaderCellWithLineBreaks(tbl, 3, 1, docCodeTxt, fontName, fontSize, cfg.Bold, rgbOle);
                        FillWordHeaderCellWithLineBreaks(tbl, 4, 2, subCodeTxt, fontName, fontSize, cfg.Bold, rgbOle);
                    }
                    else
                    {
                        // 3Slot: [Left] | [Center] | [Right] with LogoPosition
                        FillWordHeaderCell(tbl, 1, 0, cfg.LeftText, fileBase, dateStr, fontName, fontSize, cfg.Bold, rgbOle,
                            pos == "left" ? logoPng : "", heightPt);
                        FillWordHeaderCell(tbl, 2, 1, cfg.CenterText, fileBase, dateStr, fontName, fontSize, cfg.Bold, rgbOle,
                            pos == "center" ? logoPng : "", heightPt);
                        FillWordHeaderCell(tbl, 3, 2, cfg.RightText, fileBase, dateStr, fontName, fontSize, cfg.Bold, rgbOle,
                            pos == "right" ? logoPng : "", heightPt);
                    }
                }
                finally
                {
                    ReleaseCom(tbl);
                    ReleaseCom(tables);
                    ReleaseCom(rng);
                    ReleaseCom(hdr);
                    ReleaseCom(headers);
                    ReleaseCom(sec);
                }
            }
            ReleaseCom(sections);
        }

        private static string ExpandWordHeaderText(string raw, string fileBase, string dateStr, string sectionName)
        {
            if (string.IsNullOrWhiteSpace(raw)) return "";
            string s = raw
                .Replace("{FILE}", fileBase ?? "")
                .Replace("{DATE}", dateStr ?? "")
                .Replace("{SHEET}", sectionName ?? "");
            // Strip {PAGE}/{PAGES} as they will be handled by field codes
            s = System.Text.RegularExpressions.Regex.Replace(s, @"(?i)[·\|\-\s]*page\s*\{page\}\s*/\s*\{pages\}", "");
            s = System.Text.RegularExpressions.Regex.Replace(s, @"(?i)\{page\}\s*/\s*\{pages\}", "");
            return s.Trim().Trim('·', '|', '-').Trim();
        }

        private static void FillWordHeaderCellWithLineBreaks(object tbl, int colIdx, int align, string text, string fontName, float fontSize, bool bold, int rgbOle)
        {
            object cell = null;
            object cr = null;
            try
            {
                cell = ComCall(tbl, "Cell", 1, colIdx);
                cr = ComGet(cell, "Range");
                ComSet(cr, "Text", "");
                try { object pf = ComGet(cr, "ParagraphFormat"); ComSet(pf, "Alignment", align); ReleaseCom(pf); } catch { }
                ApplyWordFontStyle(cr, fontName, fontSize, bold, rgbOle);

                if (!string.IsNullOrEmpty(text))
                {
                    // Convert \n to line breaks safely
                    string[] lines = text.Split(new string[] { "\\n", "\n" }, StringSplitOptions.None);
                    for (int i = 0; i < lines.Length; i++)
                    {
                        object insertRng = GetCellInsertEndRange(cell);
                        try
                        {
                            if (i > 0)
                            {
                                // Insert line break (vertical tab character for Word)
                                ComCall(insertRng, "InsertAfter", "\v");
                                ReleaseCom(insertRng);
                                insertRng = GetCellInsertEndRange(cell);
                            }
                            ComCall(insertRng, "InsertAfter", lines[i]);
                        }
                        finally { ReleaseCom(insertRng); }
                    }
                }

                object finalRng = ComGet(cell, "Range");
                try { ApplyWordFontStyle(finalRng, fontName, fontSize, bold, rgbOle); }
                finally { ReleaseCom(finalRng); }
            }
            finally
            {
                ReleaseCom(cr);
                ReleaseCom(cell);
            }
        }

        private static object GetCellInsertEndRange(object cell)
        {
            object r = ComGet(cell, "Range");
            int st = Convert.ToInt32(ComGet(r, "Start"));
            int en = Convert.ToInt32(ComGet(r, "End"));
            int ins = en > st ? en - 1 : st;
            ComCall(r, "SetRange", ins, ins);
            return r;
        }

        private static void ApplyWordFontStyle(object rangeObj, string fontName, float fontSize, bool bold, int rgbOle)
        {
            try
            {
                object fn = ComGet(rangeObj, "Font");
                ComSet(fn, "Name", fontName);
                ComSet(fn, "Size", fontSize);
                ComSet(fn, "Bold", bold ? 1 : 0);
                ComSet(fn, "Color", rgbOle);
                ReleaseCom(fn);
            }
            catch { }
        }

        private static void FillWordHeaderCell(
            object tbl, int colIdx, int align, string template, string fileBase, string dateStr,
            string fontName, float fontSize, bool bold, int rgbOle, string logoPng, float logoHeightPt)
        {
            object cell = null;
            object cr = null;
            try
            {
                cell = ComCall(tbl, "Cell", 1, colIdx);
                cr = ComGet(cell, "Range");
                ComSet(cr, "Text", "");
                try { object pf = ComGet(cr, "ParagraphFormat"); ComSet(pf, "Alignment", align); ReleaseCom(pf); } catch { }
                ApplyWordFontStyle(cr, fontName, fontSize, bold, rgbOle);

                string txt = (template ?? "")
                    .Replace("{FILE}", fileBase ?? "")
                    .Replace("{DATE}", dateStr ?? "");

                if (!string.IsNullOrEmpty(logoPng) && File.Exists(logoPng))
                {
                    object anchor = GetCellInsertEndRange(cell);
                    object shapes = ComGet(anchor, "InlineShapes");
                    object img = null;
                    try
                    {
                        img = ComCall(shapes, "AddPicture", logoPng, false, true, anchor);
                        try
                        {
                            float origH = Convert.ToSingle(ComGet(img, "Height"));
                            if (origH > 1.0f && logoHeightPt > 1.0f)
                            {
                                float pct = (logoHeightPt / origH) * 100.0f;
                                if (pct < 1.0f) pct = 1.0f;
                                if (pct > 500.0f) pct = 500.0f;
                                ComSet(img, "ScaleHeight", pct);
                                ComSet(img, "ScaleWidth", pct);
                            }
                        }
                        catch { }
                    }
                    finally
                    {
                        ReleaseCom(img);
                        ReleaseCom(shapes);
                        ReleaseCom(anchor);
                    }

                    if (!string.IsNullOrEmpty(txt))
                    {
                        object afterImg = GetCellInsertEndRange(cell);
                        try { ComCall(afterImg, "InsertAfter", " "); }
                        finally { ReleaseCom(afterImg); }
                    }
                }

                if (!string.IsNullOrEmpty(txt))
                {
                    AppendWordHeaderTokens(cell, txt);
                }

                object finalRng = ComGet(cell, "Range");
                try { ApplyWordFontStyle(finalRng, fontName, fontSize, bold, rgbOle); }
                finally { ReleaseCom(finalRng); }
            }
            finally
            {
                ReleaseCom(cr);
                ReleaseCom(cell);
            }
        }

        private static void AppendWordHeaderTokens(object cell, string expanded)
        {
            int pos = 0;
            while (pos < expanded.Length)
            {
                int iPage = expanded.IndexOf("{PAGE}", pos, StringComparison.OrdinalIgnoreCase);
                int iPages = expanded.IndexOf("{PAGES}", pos, StringComparison.OrdinalIgnoreCase);
                int next = -1;
                string tok = "";
                if (iPage >= 0 && (iPages < 0 || iPage <= iPages)) { next = iPage; tok = "{PAGE}"; }
                else if (iPages >= 0) { next = iPages; tok = "{PAGES}"; }

                if (next < 0)
                {
                    object tail = GetCellInsertEndRange(cell);
                    try { ComCall(tail, "InsertAfter", expanded.Substring(pos)); }
                    finally { ReleaseCom(tail); }
                    break;
                }
                if (next > pos)
                {
                    object pre = GetCellInsertEndRange(cell);
                    try { ComCall(pre, "InsertAfter", expanded.Substring(pos, next - pos)); }
                    finally { ReleaseCom(pre); }
                }
                object fldRng = GetCellInsertEndRange(cell);
                object flds = null;
                object addedFld = null;
                try
                {
                    flds = ComGet(fldRng, "Fields");
                    addedFld = ComCall(flds, "Add", fldRng, tok == "{PAGE}" ? 33 : 26);
                }
                finally
                {
                    ReleaseCom(addedFld);
                    ReleaseCom(flds);
                    ReleaseCom(fldRng);
                }
                pos = next + tok.Length;
            }
        }

        public static CadPrintResult PrintWordToPdfCom(string wordPath, CadPrintOptions opt, Action<string> log)
        {
            CadPrintResult result = new CadPrintResult { PdfPath = "", ConsoleOutput = "" };
            RunInSta(delegate
            {
                try { result = PrintWordToPdfComCore(wordPath, opt, log); }
                catch (Exception ex) { result.Success = false; result.Message = "Word PDF failed: " + ex.Message; }
            });
            return result;
        }

        private static CadPrintResult PrintWordToPdfComCore(string wordPath, CadPrintOptions opt, Action<string> log)
        {
            CadPrintResult res = new CadPrintResult { PdfPath = "", ConsoleOutput = "" };
            if (!File.Exists(wordPath)) { res.Message = "Word file not found."; return res; }

            opt = opt ?? new CadPrintOptions();
            string outPdf = string.IsNullOrWhiteSpace(opt.OutputPdfPath) ? Path.ChangeExtension(wordPath, ".pdf") : Path.GetFullPath(opt.OutputPdfPath);
            Directory.CreateDirectory(Path.GetDirectoryName(outPdf));
            if (File.Exists(outPdf)) File.Delete(outPdf);

            string stagedPdf = Path.Combine(Path.GetTempPath(), "les_wdpdf_" + Guid.NewGuid().ToString("N") + ".pdf");
            Type wdType = Type.GetTypeFromProgID("Word.Application", true);
            object app = null;
            object docs = null;
            object doc = null;
            uint ownedPid = 0;

            try
            {
                app = Activator.CreateInstance(wdType);
                ownedPid = TryGetHwndPid(app);
                ComSet(app, "Visible", false);
                try { ComSet(app, "DisplayAlerts", 0); } catch { }
                try { ComSet(app, "AutomationSecurity", 3); } catch { }

                docs = ComGet(app, "Documents");
                doc = ComCall(docs, "Open", Path.GetFullPath(wordPath), false, true, false);

                float wMm = 297f, hMm = 210f;
                string ps = (opt.PaperSize ?? "A4").Trim().ToUpperInvariant();
                if (ps == "A0") { wMm = 1189f; hMm = 841f; }
                else if (ps == "A1") { wMm = 841f; hMm = 594f; }
                else if (ps == "A2") { wMm = 594f; hMm = 420f; }
                else if (ps == "A3") { wMm = 420f; hMm = 297f; }
                else { wMm = 297f; hMm = 210f; }

                bool portrait = string.Equals(opt.Orientation, "Portrait", StringComparison.OrdinalIgnoreCase);
                float pw = (portrait ? hMm : wMm) * 2.83465f;
                float ph = (portrait ? wMm : hMm) * 2.83465f;
                try
                {
                    object setup = ComGet(doc, "PageSetup");
                    ComSet(setup, "Orientation", portrait ? 0 : 1);
                    ComSet(setup, "PageWidth", pw);
                    ComSet(setup, "PageHeight", ph);
                    ReleaseCom(setup);
                }
                catch { }

                int optimizeFor = string.Equals(opt.Quality, "Draft", StringComparison.OrdinalIgnoreCase) ? 1 : 0;
                ComCall(doc, "ExportAsFixedFormat", stagedPdf, 17, false, optimizeFor);
                if (IsValidPdf(stagedPdf))
                {
                    File.Copy(stagedPdf, outPdf, true);
                    res.Success = true;
                    res.PdfPath = outPdf;
                    res.Message = "Word PDF created successfully.";
                }
                else
                {
                    res.Message = "Word did not produce a valid PDF.";
                }
            }
            finally
            {
                CloseWordQuietly(app, docs, doc, ownedPid);
                try { if (File.Exists(stagedPdf)) File.Delete(stagedPdf); } catch { }
            }
            return res;
        }

        // =========================================================================
        // SHARED HELPERS & SAFE COM LIFECYCLE
        // =========================================================================

        private static Dictionary<int, List<KeyValuePair<string, string>>> BuildExcelPatchesBySheet(
            List<ExtractedOccurrence> fileOccurrences,
            Dictionary<string, UniqueTranslationItem> uniqueById,
            StudioSettings settings)
        {
            Dictionary<int, List<KeyValuePair<string, string>>> bySheet = new Dictionary<int, List<KeyValuePair<string, string>>>();
            if (fileOccurrences == null || uniqueById == null) return bySheet;
            string mode = settings != null ? (settings.OutputMode ?? "") : "";

            for (int i = 0; i < fileOccurrences.Count; i++)
            {
                ExtractedOccurrence occ = fileOccurrences[i];
                if (string.IsNullOrEmpty(occ.UniqueItemId) || string.IsNullOrEmpty(occ.EntityHandle) || !occ.EntityHandle.StartsWith("XL:")) continue;
                UniqueTranslationItem item;
                if (!uniqueById.TryGetValue(occ.UniqueItemId, out item) || string.IsNullOrWhiteSpace(item.TranslatedProtected)) continue;

                string restored;
                string warn;
                bool ok = TextProtector.ValidateAndRestore(item.TranslatedProtected, occ.TokenMap, out restored, out warn);
                if (!ok && !string.IsNullOrWhiteSpace(warn)) item.Warning = warn;
                restored = restored.Replace("\\P", "\n");
                if (string.Equals(mode, "bilingual_inline", StringComparison.OrdinalIgnoreCase) &&
                    !string.Equals((occ.RawText ?? "").Trim(), restored.Trim(), StringComparison.Ordinal))
                {
                    restored = occ.RawText + " / " + restored;
                }

                string[] parts = occ.EntityHandle.Split(':');
                int sIdx;
                if (parts.Length >= 4 && int.TryParse(parts[1], out sIdx))
                {
                    List<KeyValuePair<string, string>> list;
                    if (!bySheet.TryGetValue(sIdx, out list))
                    {
                        list = new List<KeyValuePair<string, string>>();
                        bySheet[sIdx] = list;
                    }
                    list.Add(new KeyValuePair<string, string>(parts[2] + ":" + parts[3], restored));
                }
            }
            return bySheet;
        }

        private static Dictionary<int, string> BuildWordParaPatchMap(
            List<ExtractedOccurrence> fileOccurrences,
            Dictionary<string, UniqueTranslationItem> uniqueById,
            StudioSettings settings)
        {
            Dictionary<int, string> map = new Dictionary<int, string>();
            if (fileOccurrences == null || uniqueById == null) return map;
            string mode = settings != null ? (settings.OutputMode ?? "") : "";

            for (int i = 0; i < fileOccurrences.Count; i++)
            {
                ExtractedOccurrence occ = fileOccurrences[i];
                if (string.IsNullOrEmpty(occ.UniqueItemId) || string.IsNullOrEmpty(occ.EntityHandle) || !occ.EntityHandle.StartsWith("WD:P:")) continue;
                UniqueTranslationItem item;
                if (!uniqueById.TryGetValue(occ.UniqueItemId, out item) || string.IsNullOrWhiteSpace(item.TranslatedProtected)) continue;

                string restored;
                string warn;
                bool ok = TextProtector.ValidateAndRestore(item.TranslatedProtected, occ.TokenMap, out restored, out warn);
                if (!ok && !string.IsNullOrWhiteSpace(warn)) item.Warning = warn;
                restored = restored.Replace("\\P", " ");
                if (string.Equals(mode, "bilingual_inline", StringComparison.OrdinalIgnoreCase) &&
                    !string.Equals((occ.RawText ?? "").Trim(), restored.Trim(), StringComparison.Ordinal))
                {
                    restored = occ.RawText + " / " + restored;
                }

                int pIdx;
                if (int.TryParse(occ.EntityHandle.Substring(5), out pIdx))
                {
                    map[pIdx] = restored;
                }
            }
            return map;
        }

        private static string CleanWordParaText(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            return s.TrimEnd('\r', '\n', '\a', '\f', '\v');
        }

        internal static int ParseHexColorToOleRgb(string hex)
        {
            try
            {
                string clean = (hex ?? "555555").Trim().TrimStart('#');
                if (clean.Length != 6) clean = "555555";
                int r = Convert.ToInt32(clean.Substring(0, 2), 16);
                int g = Convert.ToInt32(clean.Substring(2, 2), 16);
                int b = Convert.ToInt32(clean.Substring(4, 2), 16);
                return ColorTranslator.ToOle(Color.FromArgb(r, g, b));
            }
            catch
            {
                return ColorTranslator.ToOle(Color.FromArgb(85, 85, 85));
            }
        }

        internal static void RunInSta(ThreadStart action)
        {
            if (Thread.CurrentThread.GetApartmentState() == ApartmentState.STA)
            {
                action();
                return;
            }
            Thread t = new Thread(action);
            t.SetApartmentState(ApartmentState.STA);
            t.IsBackground = true;
            t.Start();
            t.Join();
        }

        internal static uint TryGetHwndPid(object app)
        {
            try
            {
                int hwndVal = Convert.ToInt32(ComGet(app, "Hwnd"));
                uint pid = 0;
                GetWindowThreadProcessId(new IntPtr(hwndVal), out pid);
                return pid;
            }
            catch
            {
                return 0;
            }
        }

        internal static void CloseExcelQuietly(object app, object books, object wb, uint ownedPid)
        {
            try { if (wb != null) ComCall(wb, "Close", false); } catch { }
            ReleaseCom(wb);
            ReleaseCom(books);
            try { if (app != null) ComCall(app, "Quit"); } catch { }
            ReleaseCom(app);
            try { GC.Collect(); GC.WaitForPendingFinalizers(); } catch { }
            CleanupOwnedPid(ownedPid);
        }

        internal static void CloseWordQuietly(object app, object docs, object doc, uint ownedPid)
        {
            try { if (doc != null) ComCall(doc, "Close", 0); } catch { }
            ReleaseCom(doc);
            ReleaseCom(docs);
            try { if (app != null) ComCall(app, "Quit", 0); } catch { }
            ReleaseCom(app);
            try { GC.Collect(); GC.WaitForPendingFinalizers(); } catch { }
            CleanupOwnedPid(ownedPid);
            if (ownedPid == 0) Thread.Sleep(250);
        }

        private static void CleanupOwnedPid(uint ownedPid)
        {
            if (ownedPid == 0) return;
            try
            {
                using (Process p = Process.GetProcessById((int)ownedPid))
                {
                    if (!p.WaitForExit(3000))
                    {
                        p.Kill();
                    }
                }
            }
            catch
            {
            }
        }

        internal static void ReleaseCom(object obj)
        {
            if (obj == null) return;
            try
            {
                if (Marshal.IsComObject(obj))
                {
                    Marshal.FinalReleaseComObject(obj);
                }
            }
            catch
            {
            }
        }

        internal static bool IsValidPdf(string path)
        {
            if (!File.Exists(path)) return false;
            using (FileStream stream = File.OpenRead(path))
            {
                return stream.Length > 512 &&
                    stream.ReadByte() == '%' &&
                    stream.ReadByte() == 'P' &&
                    stream.ReadByte() == 'D' &&
                    stream.ReadByte() == 'F' &&
                    stream.ReadByte() == '-';
            }
        }
    }
}
