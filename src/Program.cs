using System;
using System.Collections.Generic;
using System.IO;
using System.Reflection;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;

namespace LeonardoEngineerStudio
{
    public static class Program
    {
        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern bool SetDllDirectory(string lpPathName);

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern IntPtr LoadLibrary(string lpFileName);

        private static string _runtimeDir;

        [STAThread]
        public static int Main(string[] args)
        {
            if (args != null && args.Length > 0 && string.Equals(args[0], "--selftest", StringComparison.OrdinalIgnoreCase))
            {
                return RunSelfTest();
            }

            BootstrapWebView2Runtime();
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            RunGui();
            return 0;
        }

        [MethodImpl(MethodImplOptions.NoInlining)]
        private static void RunGui()
        {
            string logPath = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "LeonardoEngineerStudio",
                "last_error.txt");
            try
            {
                if (File.Exists(logPath)) File.Delete(logPath);
            }
            catch { }

            AppDomain.CurrentDomain.UnhandledException += delegate(object s, UnhandledExceptionEventArgs e)
            {
                try { File.WriteAllText(logPath, e.ExceptionObject.ToString()); } catch { }
            };
            Application.ThreadException += delegate(object s, System.Threading.ThreadExceptionEventArgs e)
            {
                try { File.WriteAllText(logPath, e.Exception.ToString()); } catch { }
            };

            try
            {
                Application.Run(new MainForm());
            }
            catch (Exception ex)
            {
                try { File.WriteAllText(logPath, ex.ToString()); } catch { }
                throw;
            }
        }

        private static void BootstrapWebView2Runtime()
        {
            _runtimeDir = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "LeonardoEngineerStudio",
                "runtime");
            Directory.CreateDirectory(_runtimeDir);

            ExtractResourceToFile("Microsoft.Web.WebView2.Core.dll", Path.Combine(_runtimeDir, "Microsoft.Web.WebView2.Core.dll"));
            ExtractResourceToFile("Microsoft.Web.WebView2.WinForms.dll", Path.Combine(_runtimeDir, "Microsoft.Web.WebView2.WinForms.dll"));
            ExtractResourceToFile("WebView2Loader.dll", Path.Combine(_runtimeDir, "WebView2Loader.dll"));

            SetDllDirectory(_runtimeDir);
            LoadLibrary(Path.Combine(_runtimeDir, "WebView2Loader.dll"));

            AppDomain.CurrentDomain.AssemblyResolve += delegate(object sender, ResolveEventArgs args)
            {
                string simpleName = new AssemblyName(args.Name).Name + ".dll";
                string candidate = Path.Combine(_runtimeDir, simpleName);
                if (File.Exists(candidate))
                {
                    return Assembly.LoadFrom(candidate);
                }
                return null;
            };
        }

        private static void ExtractResourceToFile(string endsWithName, string destPath)
        {
            Assembly asm = Assembly.GetExecutingAssembly();
            string[] names = asm.GetManifestResourceNames();
            for (int i = 0; i < names.Length; i++)
            {
                if (names[i].EndsWith(endsWithName, StringComparison.OrdinalIgnoreCase))
                {
                    using (Stream s = asm.GetManifestResourceStream(names[i]))
                    {
                        if (File.Exists(destPath) && new FileInfo(destPath).Length == s.Length)
                        {
                            return;
                        }
                        using (FileStream fs = new FileStream(destPath, FileMode.Create, FileAccess.Write))
                        {
                            s.CopyTo(fs);
                        }
                    }
                    return;
                }
            }
        }

        private static int RunSelfTest()
        {
            string tempDir = Path.Combine(Path.GetTempPath(), "LES_selftest_" + Guid.NewGuid().ToString("N").Substring(0, 8));
            Directory.CreateDirectory(tempDir);
            try
            {
                Console.WriteLine("=== Leonardo Engineer Studio Self-Test ===");

                // 1. Detect converter
                ConverterInfo conv = CadConverter.DetectConverter("auto", "");
                Console.WriteLine("[1] Converter detected: " + conv.DisplayName + " (" + conv.ExecutablePath + ")");
                if (conv.Kind == "none")
                {
                    Console.WriteLine("FAIL: No DWG converter detected.");
                    return 1;
                }

                // 2. Build a minimal AC1009 DXF + enrich with real AutoCAD 2021 MTEXT via accoreconsole
                string seedDxf = Path.Combine(tempDir, "seed.dxf");
                File.WriteAllText(seedDxf, BuildSampleDxf(), new UTF8Encoding(false));
                Console.WriteLine("[2] Seed DXF created: " + seedDxf);

                // 3. Create genuine AutoCAD 2021 DWG (with TEXT + MTEXT + LAYER + STYLE) via accoreconsole
                string testDwg = Path.Combine(tempDir, "sample.dwg");
                bool dwgOk = CreateSampleDwgWithAcCore(seedDxf, testDwg, conv.ExecutablePath);
                if (!dwgOk || !File.Exists(testDwg) || new FileInfo(testDwg).Length == 0)
                {
                    Console.WriteLine("FAIL: Seed DXF -> DWG failed.");
                    return 2;
                }
                Console.WriteLine("[3] AutoCAD 2021 sample.dwg created PASS (" + new FileInfo(testDwg).Length + " bytes)");

                string roundtripDxf = Path.Combine(tempDir, "roundtrip.dxf");
                bool dxfOk = CadConverter.ConvertDwgToDxf(testDwg, roundtripDxf, conv, delegate(string m) { Console.WriteLine("    " + m); });
                if (!dxfOk || !File.Exists(roundtripDxf) || new FileInfo(roundtripDxf).Length == 0)
                {
                    Console.WriteLine("FAIL: DWG -> DXF failed.");
                    return 3;
                }
                Console.WriteLine("[4] DWG -> DXF PASS (" + new FileInfo(roundtripDxf).Length + " bytes)");

                // 4. Scan + Exclude + Guardrail Token Protection + Global Deduplication across 2 files
                StudioSettings settings = new StudioSettings();
                settings.ExcludeLayers.Add("GRID");
                settings.ExcludeRegexEnabled = true;
                settings.FixUnicodeFont = true;
                settings.AutoScaleWidth = true;

                DxfScanResult scan1 = DxfEngine.ScanDxf(roundtripDxf, "F001", settings);
                DxfScanResult scan2 = DxfEngine.ScanDxf(roundtripDxf, "F002", settings);
                Console.WriteLine("[5] Scanned F001 occurrences: " + scan1.Occurrences.Count + ", Discovered layers: " + string.Join(", ", scan1.DiscoveredLayers.ToArray()));

                bool sawGridInExtracted = false;
                bool sawProtectedCode = false;
                bool sawMtextBreak = false;
                for (int i = 0; i < scan1.Occurrences.Count; i++)
                {
                    ExtractedOccurrence o = scan1.Occurrences[i];
                    if (string.Equals(o.Layer, "GRID", StringComparison.OrdinalIgnoreCase)) sawGridInExtracted = true;
                    if (o.ProtectedText.Contains("[[KEEP_")) sawProtectedCode = true;
                    if (o.ProtectedText.Contains("[[BR]]")) sawMtextBreak = true;
                    Console.WriteLine(string.Format("    - [{0}|{1}] {2} => {3}", o.EntityType, o.Layer, o.RawText, o.ProtectedText));
                }

                if (sawGridInExtracted)
                {
                    Console.WriteLine("FAIL: Excluded layer GRID was not filtered.");
                    return 4;
                }
                if (!sawProtectedCode || !sawMtextBreak)
                {
                    Console.WriteLine("FAIL: Expected [[KEEP_xx]] and [[BR]] protection tokens.");
                    return 5;
                }

                // Deduplicate across F001 + F002
                Dictionary<string, string> uniqueTranslations = new Dictionary<string, string>(StringComparer.Ordinal);
                List<ExtractedOccurrence> allOcc = new List<ExtractedOccurrence>();
                allOcc.AddRange(scan1.Occurrences);
                allOcc.AddRange(scan2.Occurrences);
                for (int i = 0; i < allOcc.Count; i++)
                {
                    if (!uniqueTranslations.ContainsKey(allOcc[i].ProtectedText))
                    {
                        uniqueTranslations[allOcc[i].ProtectedText] = "[VI] " + allOcc[i].ProtectedText + " (Dầm bê tông cốt thép)";
                    }
                }
                Console.WriteLine(string.Format("[6] Global Deduplication PASS: {0} occurrences -> {1} unique strings.", allOcc.Count, uniqueTranslations.Count));

                // 5. Patch in Replace mode and Bilingual Layer mode + convert BOTH back to DWG via AutoCAD 2021
                Dictionary<int, string> patchMap = new Dictionary<int, string>();
                for (int i = 0; i < scan1.Occurrences.Count; i++)
                {
                    ExtractedOccurrence occ = scan1.Occurrences[i];
                    string trProt = uniqueTranslations[occ.ProtectedText];
                    string restored;
                    string warn;
                    bool okRestore = TextProtector.ValidateAndRestore(trProt, occ.TokenMap, out restored, out warn);
                    if (!okRestore)
                    {
                        Console.WriteLine("FAIL: Token restore warning: " + warn);
                        return 6;
                    }
                    patchMap[occ.EntityIndex] = restored;
                }

                // 5a Replace mode
                settings.OutputMode = "replace";
                string patchedReplaceDxf = Path.Combine(tempDir, "patched_replace.dxf");
                DxfEngine.PatchDxf(roundtripDxf, patchedReplaceDxf, patchMap, settings);
                string outReplaceDwg = Path.Combine(tempDir, "out_replace.dwg");
                if (!CadConverter.ConvertDxfToDwg(patchedReplaceDxf, outReplaceDwg, conv, delegate(string m) { Console.WriteLine("    " + m); }))
                {
                    Console.WriteLine("FAIL: Replace patched DXF -> DWG failed.");
                    return 7;
                }
                Console.WriteLine("[7] Replace mode DXF -> DWG PASS (" + new FileInfo(outReplaceDwg).Length + " bytes)");

                // 5b Bilingual Separate Layer mode
                settings.OutputMode = "bilingual_layer";
                string patchedBiDxf = Path.Combine(tempDir, "patched_bilingual.dxf");
                DxfEngine.PatchDxf(roundtripDxf, patchedBiDxf, patchMap, settings);
                string outBiDwg = Path.Combine(tempDir, "out_bilingual.dwg");
                if (!CadConverter.ConvertDxfToDwg(patchedBiDxf, outBiDwg, conv, delegate(string m) { Console.WriteLine("    " + m); }))
                {
                    Console.WriteLine("FAIL: Bilingual patched DXF -> DWG failed.");
                    return 8;
                }
                Console.WriteLine("[8] Bilingual Layer (LES_TRANSLATION) DXF -> DWG PASS (" + new FileInfo(outBiDwg).Length + " bytes)");

                // Verify LES_TRANSLATION survived AutoCAD round-trip
                string verifyBiDxf = Path.Combine(tempDir, "verify_bilingual.dxf");
                CadConverter.ConvertDwgToDxf(outBiDwg, verifyBiDxf, conv, null);
                string verifyContent = File.ReadAllText(verifyBiDxf, Encoding.UTF8);
                if (!verifyContent.Contains("LES_TRANSLATION") || !verifyContent.Contains("Dầm bê tông"))
                {
                    Console.WriteLine("FAIL: LES_TRANSLATION layer or Vietnamese UTF-8 text missing after AutoCAD round-trip.");
                    return 9;
                }
                Console.WriteLine("[9] Verified LES_TRANSLATION layer & Vietnamese UTF-8 survived AutoCAD 2021 DWG round-trip!");

                // 10. Regression test: JavaScriptSerializer ArrayList deserialization for ExcludeLayers
                System.Web.Script.Serialization.JavaScriptSerializer jss = new System.Web.Script.Serialization.JavaScriptSerializer();
                Dictionary<string, object> rawSettings = jss.Deserialize<Dictionary<string, object>>("{\"ExcludeLayers\":[\"GRID\",\"DIM\"]}");
                List<string> parsedEx = MainForm.ParseExcludeLayers(rawSettings["ExcludeLayers"]);
                if (parsedEx == null || parsedEx.Count != 2 || parsedEx[0] != "GRID" || parsedEx[1] != "DIM")
                {
                    Console.WriteLine("FAIL: ExcludeLayers deserialization regression failed.");
                    return 10;
                }
                Console.WriteLine("[10] ExcludeLayers ArrayList deserialization PASS (" + string.Join(", ", parsedEx.ToArray()) + ")");

                // 11. Regression test: 1 file = 1 single batch even when > 60 items
                CadFileJob fj1 = new CadFileJob { Id = "F001", FileName = "A101.dwg", Status = "scanned" };
                CadFileJob fj2 = new CadFileJob { Id = "F002", FileName = "A102.dwg", Status = "scanned" };
                List<CadFileJob> fjobs = new List<CadFileJob> { fj1, fj2 };
                List<ExtractedOccurrence> foccs = new List<ExtractedOccurrence>();
                Dictionary<string, UniqueTranslationItem> funiq = new Dictionary<string, UniqueTranslationItem>(StringComparer.OrdinalIgnoreCase);

                for (int n = 1; n <= 75; n++)
                {
                    string uid = "T" + n.ToString("D4");
                    UniqueTranslationItem u = new UniqueTranslationItem { Id = uid, SourceProtected = "Line " + n, Status = "pending" };
                    funiq[uid] = u;
                    foccs.Add(new ExtractedOccurrence { FileId = "F001", UniqueItemId = uid });
                }
                // F002 shares T0001..T0010 (deduplicated) + has 5 unique strings of its own
                for (int n = 1; n <= 10; n++)
                {
                    foccs.Add(new ExtractedOccurrence { FileId = "F002", UniqueItemId = "T" + n.ToString("D4") });
                }
                for (int n = 76; n <= 80; n++)
                {
                    string uid = "T" + n.ToString("D4");
                    UniqueTranslationItem u = new UniqueTranslationItem { Id = uid, SourceProtected = "Line " + n, Status = "pending" };
                    funiq[uid] = u;
                    foccs.Add(new ExtractedOccurrence { FileId = "F002", UniqueItemId = uid });
                }

                List<FileBatch> batches = MainForm.BuildFileBatches(fjobs, foccs, funiq);
                if (batches.Count != 2 || batches[0].Items.Count != 75 || batches[1].Items.Count != 5)
                {
                    Console.WriteLine("FAIL: Expected 2 file batches (75 and 5 items), got " + batches.Count);
                    return 11;
                }
                Console.WriteLine(string.Format("[11] 1-File-1-Batch PASS: {0} ({1} items), {2} ({3} items).",
                    batches[0].FileName, batches[0].Items.Count, batches[1].FileName, batches[1].Items.Count));

                // 12. Real-world font XDATA (SimSun / .VnArial), shape skip (ltypeshp), inline \f rewrite, and CJK punctuation
                string fontTestDxf = BuildUnicodeFontTestDxfFromRoundtrip(roundtripDxf, tempDir);
                StudioSettings fontSettings = new StudioSettings();
                fontSettings.FixUnicodeFont = true;
                fontSettings.TargetLang = "Vietnamese";
                fontSettings.OutputMode = "replace";

                DxfScanResult fontScan = DxfEngine.ScanDxf(fontTestDxf, "F_FONT", fontSettings);
                Dictionary<int, string> fontPatchMap = new Dictionary<int, string>();
                for (int i = 0; i < fontScan.Occurrences.Count; i++)
                {
                    ExtractedOccurrence occ = fontScan.Occurrences[i];
                    if (occ.EntityType == "MTEXT")
                    {
                        string tr = occ.ProtectedText
                            .Replace("General Structural Note", "1、CÔNG SUẤT LẮP ĐẶT")
                            .Replace("Use", "TỶ LỆ 1:1000；Áp dụng");
                        string restored;
                        string warn;
                        TextProtector.ValidateAndRestore(tr, occ.TokenMap, out restored, out warn);
                        fontPatchMap[occ.EntityIndex] = restored;
                    }
                }

                string fontPatchedDxf = Path.Combine(tempDir, "font_patched.dxf");
                DxfEngine.PatchDxf(fontTestDxf, fontPatchedDxf, fontPatchMap, fontSettings);

                string fontOutDwg = Path.Combine(tempDir, "font_out.dwg");
                if (!CadConverter.ConvertDxfToDwg(fontPatchedDxf, fontOutDwg, conv, delegate(string m) { Console.WriteLine("    " + m); }))
                {
                    Console.WriteLine("FAIL: Font-normalized DXF -> DWG failed in AutoCAD 2021.");
                    return 12;
                }

                string fontVerifyDxf = Path.Combine(tempDir, "font_verify.dxf");
                if (!CadConverter.ConvertDwgToDxf(fontOutDwg, fontVerifyDxf, conv, null))
                {
                    Console.WriteLine("FAIL: Font-normalized DWG -> DXF verify failed.");
                    return 13;
                }

                string fv = File.ReadAllText(fontVerifyDxf, Encoding.UTF8);
                if (fv.Contains("SimSun") || fv.Contains(".VnArial") || fv.Contains("34306"))
                {
                    Console.WriteLine("FAIL: Legacy SimSun/.VnArial/GB2312 charset remained in STYLE or MTEXT.");
                    return 14;
                }
                if (!fv.Contains("ltypeshp"))
                {
                    Console.WriteLine("FAIL: Shape STYLE entry (ltypeshp) was mistakenly overwritten.");
                    return 15;
                }
                if (!fv.Contains("arial.ttf") || !fv.Contains("\\fArial|b1|i0|c0|p34;") || !fv.Contains("1. CÔNG SUẤT LẮP ĐẶT") || !fv.Contains("; Áp dụng"))
                {
                    Console.WriteLine("FAIL: Expected Arial Unicode normalization and CJK punctuation cleanup not found.");
                    return 16;
                }
                Console.WriteLine("[12] STYLE XDATA (.VnArial/SimSun -> Arial), shape skip (ltypeshp), inline \\f rewrite & CJK punctuation PASS!");

                // 13. Direct Native DWG Patching via AutoLISP (handent + entmod/entmake) — Replace & Bilingual Layer
                string directSrcDwg = Path.Combine(tempDir, "direct_src.dwg");
                if (!CadConverter.ConvertDxfToDwg(fontTestDxf, directSrcDwg, conv, null))
                {
                    Console.WriteLine("FAIL: Could not create direct_src.dwg.");
                    return 17;
                }
                string directScanDxf = Path.Combine(tempDir, "direct_scan.dxf");
                CadConverter.ConvertDwgToDxf(directSrcDwg, directScanDxf, conv, null);
                DxfScanResult directScan = DxfEngine.ScanDxf(directScanDxf, "F_DIRECT", fontSettings);

                string longVn = "1、CÔNG SUẤT LẮP ĐẶT CỦA DỰ ÁN ĐIỆN GIÓ LÀ 30MW，DỰ ÁN LẮP ĐẶT 5 TỔ MÁY PHÁT ĐIỆN GIÓ；CÔNG SUẤT MỖI TỔ MÁY LÀ 6000KW. DỰ ÁN GỒM XÂY DỰNG MỚI MỘT TRẠM BIẾN ÁP 110KV VÀ HỆ THỐNG ĐƯỜNG DÂY TRUYỀN TẢI ĐIỆN NỘI BỘ KÈM ĐƯỜNG BẢO TRÌ.";
                List<DirectDwgPatchItem> directItems = new List<DirectDwgPatchItem>();
                for (int i = 0; i < directScan.Occurrences.Count; i++)
                {
                    ExtractedOccurrence occ = directScan.Occurrences[i];
                    if (string.IsNullOrEmpty(occ.EntityHandle)) continue;
                    DirectDwgPatchItem dp = new DirectDwgPatchItem();
                    dp.Handle = occ.EntityHandle;
                    dp.EntityType = occ.EntityType;
                    dp.Section = occ.Section;
                    dp.OriginalText = occ.RawText;
                    dp.TranslatedText = (occ.EntityType == "MTEXT")
                        ? "{\\fSimSun|b1|i0|c134|p2;" + longVn + "}"
                        : "Dầm bê tông cốt thép C30";
                    directItems.Add(dp);
                }

                // 13a Replace mode direct DWG patch
                fontSettings.OutputMode = "replace";
                string directOutReplace = Path.Combine(tempDir, "direct_out_replace.dwg");
                if (!CadConverter.PatchDwgDirectlyWithAcCore(directSrcDwg, directOutReplace, directItems, fontSettings, conv, delegate(string m) { Console.WriteLine("    " + m); }))
                {
                    Console.WriteLine("FAIL: Direct DWG patch (replace) failed.");
                    return 18;
                }
                string directVerifyRep = Path.Combine(tempDir, "direct_verify_rep.dxf");
                CadConverter.ConvertDwgToDxf(directOutReplace, directVerifyRep, conv, null);
                string repTxt = File.ReadAllText(directVerifyRep, Encoding.UTF8);
                if (repTxt.Contains("SimSun") || repTxt.Contains(".VnArial") || !repTxt.Contains("ltypeshp") ||
                    !repTxt.Contains("Dầm bê tông cốt thép C30") || !repTxt.Contains("1. CÔNG SUẤT LẮP ĐẶT") || !repTxt.Contains("ĐƯỜNG BẢO TRÌ."))
                {
                    Console.WriteLine("FAIL: Direct DWG patch (replace) verification failed.");
                    return 19;
                }

                // 13b Bilingual Layer mode direct DWG patch
                fontSettings.OutputMode = "bilingual_layer";
                string directOutBi = Path.Combine(tempDir, "direct_out_bi.dwg");
                if (!CadConverter.PatchDwgDirectlyWithAcCore(directSrcDwg, directOutBi, directItems, fontSettings, conv, delegate(string m) { Console.WriteLine("    " + m); }))
                {
                    Console.WriteLine("FAIL: Direct DWG patch (bilingual_layer) failed.");
                    return 20;
                }
                string directVerifyBi = Path.Combine(tempDir, "direct_verify_bi.dxf");
                CadConverter.ConvertDwgToDxf(directOutBi, directVerifyBi, conv, null);
                string biTxt = File.ReadAllText(directVerifyBi, Encoding.UTF8);
                if (!biTxt.Contains("LES_TRANSLATION") || !biTxt.Contains("Dầm bê tông cốt thép C30") || !biTxt.Contains("ĐƯỜNG BẢO TRÌ."))
                {
                    Console.WriteLine("FAIL: Direct DWG patch (bilingual_layer) verification failed.");
                    return 21;
                }
                Console.WriteLine("[13] Direct Native DWG Patching (handent + multi-chunk UTF-8 MTEXT + STYLE + LES_TRANSLATION) PASS!");

                // 14. Same-chat continuity guard: ContainsAnyExpectedId + embedded site-adapters.json assistantMessageSelectors
                List<UniqueTranslationItem> batch2 = new List<UniqueTranslationItem>
                {
                    new UniqueTranslationItem { Id = "C9D_0001", SourceProtected = "Beam" }
                };
                string staleTurnJson = "```json\n[{\"id\":\"A1B_0001\",\"translation\":\"Cột\"}]\n```";
                string freshTurnJson = "```json\n[{\"id\":\"C9D_0001\",\"translation\":\"Dầm\"}]\n```";
                if (PromptComposer.ContainsAnyExpectedId(staleTurnJson, batch2) || !PromptComposer.ContainsAnyExpectedId(freshTurnJson, batch2))
                {
                    Console.WriteLine("FAIL: ContainsAnyExpectedId stale/fresh turn check failed.");
                    return 22;
                }

                string adaptersText = "";
                Assembly asm = Assembly.GetExecutingAssembly();
                string[] resNames = asm.GetManifestResourceNames();
                for (int r = 0; r < resNames.Length; r++)
                {
                    if (resNames[r].EndsWith("site-adapters.json", StringComparison.OrdinalIgnoreCase))
                    {
                        using (Stream strm = asm.GetManifestResourceStream(resNames[r]))
                        using (StreamReader sr = new StreamReader(strm, Encoding.UTF8))
                        {
                            adaptersText = sr.ReadToEnd();
                        }
                        break;
                    }
                }
                Dictionary<string, SiteAdapterConfig> parsedAdapters = jss.Deserialize<Dictionary<string, SiteAdapterConfig>>(adaptersText);
                if (parsedAdapters == null || !parsedAdapters.ContainsKey("chatgpt") || !parsedAdapters.ContainsKey("claude") ||
                    parsedAdapters["chatgpt"].assistantMessageSelectors == null || parsedAdapters["chatgpt"].assistantMessageSelectors.Length == 0 ||
                    parsedAdapters["chatgpt"].copyButtonSelectors == null || parsedAdapters["chatgpt"].copyButtonSelectors.Length == 0 ||
                    parsedAdapters["claude"].assistantMessageSelectors == null || parsedAdapters["claude"].assistantMessageSelectors.Length == 0 ||
                    parsedAdapters["claude"].copyButtonSelectors == null || parsedAdapters["claude"].copyButtonSelectors.Length == 0)
                {
                    Console.WriteLine("FAIL: Embedded site-adapters.json missing assistantMessageSelectors or copyButtonSelectors.");
                    return 23;
                }
                string multiJson = "Here is the translation:\n```json\n[\n  {\"id\":\"DAC_0177\",\"translation\":\"Bản vẽ (4)\"},\n  {\"id\":\"DAC_0178\",\"translation\":\"[[BR]][[FMT_01]]WTG-05\"}\n]\n```";
                Dictionary<string, string> multiParsed = PromptComposer.ParseAiJsonResponse(multiJson);
                if (multiParsed.Count != 2 || multiParsed["DAC_0177"] != "Bản vẽ (4)" || multiParsed["DAC_0178"] != "[[BR]][[FMT_01]]WTG-05")
                {
                    Console.WriteLine("FAIL: Multi-item ParseAiJsonResponse check failed.");
                    return 26;
                }
                Console.WriteLine("[14] Same-chat ID guard, copyButtonSelectors & multi-item JSON parser PASS!");

                // 15. Smart Title-Block Shield: Exploded Auto-Detection, Red-Text Exception, Cross-File Diff, Pin-by-Text
                StudioSettings shieldCfg = new StudioSettings();
                shieldCfg.TitleBlockShieldEnabled = true;
                shieldCfg.ShieldAllowRedText = true;
                shieldCfg.ShieldAllowLargestText = false;
                shieldCfg.ShieldAllowCrossFileDiff = true;

                List<CadFileJob> sJobs = new List<CadFileJob>
                {
                    new CadFileJob { Id = "F1", FileName = "Dwg1.dwg" },
                    new CadFileJob { Id = "F2", FileName = "Dwg2.dwg" }
                };

                List<ExtractedOccurrence> sOcc = new List<ExtractedOccurrence>
                {
                    // File 1 Main drawing text (far from bottom-right title block)
                    new ExtractedOccurrence { FileId = "F1", Section = "ENTITIES", Layer = "0", X = 100, Y = 900, TextHeight = 5, AciColor = 7, IsRedColor = false, RawText = "Concrete Beam Note", ProtectedText = "Concrete Beam Note" },
                    // File 1 Exploded title block in bottom-right corner (X=850..980, Y=20..120)
                    new ExtractedOccurrence { FileId = "F1", Section = "ENTITIES", Layer = "0", X = 860, Y = 110, TextHeight = 3, AciColor = 7, IsRedColor = false, RawText = "REV.", ProtectedText = "REV." },
                    new ExtractedOccurrence { FileId = "F1", Section = "ENTITIES", Layer = "0", X = 900, Y = 110, TextHeight = 3, AciColor = 7, IsRedColor = false, RawText = "DESIGNED", ProtectedText = "DESIGNED" },
                    new ExtractedOccurrence { FileId = "F1", Section = "ENTITIES", Layer = "0", X = 940, Y = 110, TextHeight = 3, AciColor = 7, IsRedColor = false, RawText = "CHECKED", ProtectedText = "CHECKED" },
                    new ExtractedOccurrence { FileId = "F1", Section = "ENTITIES", Layer = "0", X = 970, Y = 110, TextHeight = 3, AciColor = 7, IsRedColor = false, RawText = "APPROVED", ProtectedText = "APPROVED" },
                    new ExtractedOccurrence { FileId = "F1", Section = "ENTITIES", Layer = "0", X = 860, Y = 80, TextHeight = 3, AciColor = 4, IsRedColor = false, RawText = "GCL PALATIAL WIND POWER CO., LTD", ProtectedText = "GCL PALATIAL WIND POWER CO., LTD" },
                    new ExtractedOccurrence { FileId = "F1", Section = "ENTITIES", Layer = "0", X = 940, Y = 30, TextHeight = 3, AciColor = 7, IsRedColor = false, RawText = "LE NHAT CUONG", ProtectedText = "LE NHAT CUONG" },
                    new ExtractedOccurrence { FileId = "F1", Section = "ENTITIES", Layer = "0", X = 920, Y = 55, TextHeight = 6, AciColor = 1, IsRedColor = true, RawText = "GENERAL LAYOUT PLAN OF THE WIND FARM", ProtectedText = "GENERAL LAYOUT PLAN OF THE WIND FARM" },
                    // File 2 identical boilerplate + varying white title (tests Cross-File Diff)
                    new ExtractedOccurrence { FileId = "F2", Section = "ENTITIES", Layer = "0", X = 100, Y = 900, TextHeight = 5, AciColor = 7, IsRedColor = false, RawText = "Foundation Detail", ProtectedText = "Foundation Detail" },
                    new ExtractedOccurrence { FileId = "F2", Section = "ENTITIES", Layer = "0", X = 860, Y = 110, TextHeight = 3, AciColor = 7, IsRedColor = false, RawText = "REV.", ProtectedText = "REV." },
                    new ExtractedOccurrence { FileId = "F2", Section = "ENTITIES", Layer = "0", X = 900, Y = 110, TextHeight = 3, AciColor = 7, IsRedColor = false, RawText = "DESIGNED", ProtectedText = "DESIGNED" },
                    new ExtractedOccurrence { FileId = "F2", Section = "ENTITIES", Layer = "0", X = 940, Y = 110, TextHeight = 3, AciColor = 7, IsRedColor = false, RawText = "CHECKED", ProtectedText = "CHECKED" },
                    new ExtractedOccurrence { FileId = "F2", Section = "ENTITIES", Layer = "0", X = 970, Y = 110, TextHeight = 3, AciColor = 7, IsRedColor = false, RawText = "APPROVED", ProtectedText = "APPROVED" },
                    new ExtractedOccurrence { FileId = "F2", Section = "ENTITIES", Layer = "0", X = 860, Y = 80, TextHeight = 3, AciColor = 4, IsRedColor = false, RawText = "GCL PALATIAL WIND POWER CO., LTD", ProtectedText = "GCL PALATIAL WIND POWER CO., LTD" },
                    new ExtractedOccurrence { FileId = "F2", Section = "ENTITIES", Layer = "0", X = 940, Y = 30, TextHeight = 3, AciColor = 7, IsRedColor = false, RawText = "LE NHAT CUONG", ProtectedText = "LE NHAT CUONG" },
                    new ExtractedOccurrence { FileId = "F2", Section = "ENTITIES", Layer = "0", X = 920, Y = 55, TextHeight = 6, AciColor = 7, IsRedColor = false, RawText = "CABLE ROUTING PLAN", ProtectedText = "CABLE ROUTING PLAN" }
                };

                TitleBlockAnalysis tbRes = TitleBlockShield.AnalyzeAndFilter(sOcc, sJobs, shieldCfg);
                bool hasConcrete = false, hasRedTitle = false, hasDiffTitle = false, leakedGcl = false, leakedLeNhat = false;
                for (int i = 0; i < tbRes.ActiveOccurrences.Count; i++)
                {
                    string rt = tbRes.ActiveOccurrences[i].RawText;
                    if (rt == "Concrete Beam Note") hasConcrete = true;
                    if (rt == "GENERAL LAYOUT PLAN OF THE WIND FARM" && tbRes.ActiveOccurrences[i].ShieldReason == "Exception:RedColor") hasRedTitle = true;
                    if (rt == "CABLE ROUTING PLAN" && tbRes.ActiveOccurrences[i].ShieldReason == "Exception:CrossFileDiff") hasDiffTitle = true;
                    if (rt == "GCL PALATIAL WIND POWER CO., LTD") leakedGcl = true;
                    if (rt == "LE NHAT CUONG") leakedLeNhat = true;
                }
                if (!hasConcrete || !hasRedTitle || !hasDiffTitle || leakedGcl || leakedLeNhat || tbRes.AutoDetectedRegions.Count == 0)
                {
                    Console.WriteLine(string.Format("FAIL: TitleBlockShield assertions failed (concrete={0}, red={1}, diff={2}, leakedGcl={3}, leakedLeNhat={4}, autoReg={5})",
                        hasConcrete, hasRedTitle, hasDiffTitle, leakedGcl, leakedLeNhat, tbRes.AutoDetectedRegions.Count));
                    return 24;
                }

                string pinBlk;
                NormalizedRegion pinReg;
                if (!TitleBlockShield.BuildLockByText("GCL", sOcc, out pinBlk, out pinReg) || pinReg == null)
                {
                    Console.WriteLine("FAIL: BuildLockByText(\"GCL\") failed.");
                    return 25;
                }
                Console.WriteLine(string.Format("[15] Smart Title-Block Shield PASS ({0} shielded, {1} exceptions: RedColor + CrossFileDiff, Pin-by-Text OK)!",
                    tbRes.ShieldedItems.Count, tbRes.ExceptionItems.Count));

                // 16. Excel (.xlsx) OpenXML Scan + Patch + Custom Header Injection
                string sampleXlsx = Path.Combine(tempDir, "sample.xlsx");
                OfficeExcelEngine.CreateSampleXlsx(sampleXlsx);
                StudioSettings officeCfg = new StudioSettings();
                officeCfg.ExcludeRegexEnabled = true;
                officeCfg.OutputMode = "replace";
                OfficeScanResult xlsxScan = OfficeExcelEngine.ScanXlsx(sampleXlsx, "F_XLSX", officeCfg);
                if (xlsxScan.Occurrences.Count < 3)
                {
                    Console.WriteLine("FAIL: Expected >= 3 XLSX translatable strings, got " + xlsxScan.Occurrences.Count);
                    return 27;
                }
                Dictionary<string, UniqueTranslationItem> officeUniq = new Dictionary<string, UniqueTranslationItem>(StringComparer.OrdinalIgnoreCase);
                for (int i = 0; i < xlsxScan.Occurrences.Count; i++)
                {
                    ExtractedOccurrence o = xlsxScan.Occurrences[i];
                    string uid = "X" + (i + 1).ToString("D3");
                    o.UniqueItemId = uid;
                    officeUniq[uid] = new UniqueTranslationItem
                    {
                        Id = uid,
                        SourceProtected = o.ProtectedText,
                        TranslatedProtected = "EN: " + o.ProtectedText,
                        Status = "translated"
                    };
                }
                OfficeHeaderConfig hdrCfg = new OfficeHeaderConfig();
                hdrCfg.Enabled = true;
                hdrCfg.LeftText = "{FILE}";
                hdrCfg.CenterText = "LEONARDO HEADER";
                hdrCfg.RightText = "{DATE} Page {PAGE}/{PAGES}";
                string outXlsx = Path.Combine(tempDir, "out_translated.xlsx");
                int xlsxPatched = OfficeExcelEngine.PatchXlsx(sampleXlsx, outXlsx, xlsxScan.Occurrences, officeUniq, officeCfg, hdrCfg, true);
                if (xlsxPatched < 3 || !File.Exists(outXlsx))
                {
                    Console.WriteLine("FAIL: PatchXlsx failed (patched=" + xlsxPatched + ")");
                    return 28;
                }
                OfficeScanResult xlsxVerify = OfficeExcelEngine.ScanXlsx(outXlsx, "F_XLSX_V", officeCfg);
                string xlsxSheetXml = ReadZipEntryText(outXlsx, "xl/worksheets/sheet1.xml");
                if (xlsxVerify.Occurrences.Count < 3 || !xlsxVerify.Occurrences[0].RawText.StartsWith("EN:") ||
                    !xlsxSheetXml.Contains("oddHeader") || !xlsxSheetXml.Contains("LEONARDO HEADER") ||
                    xlsxSheetXml.IndexOf("headerFooter", StringComparison.Ordinal) < xlsxSheetXml.IndexOf("pageMargins", StringComparison.Ordinal) ||
                    xlsxSheetXml.IndexOf("headerFooter", StringComparison.Ordinal) > xlsxSheetXml.IndexOf("extLst", StringComparison.Ordinal))
                {
                    Console.WriteLine("FAIL: XLSX translated content or OOXML headerFooter order verification failed.");
                    return 29;
                }
                Console.WriteLine(string.Format("[16] Excel (.xlsx) OpenXML Scan, Translate & OOXML-Ordered Custom Header PASS ({0} patched)!", xlsxPatched));

                // 17. Word (.docx) OpenXML Scan + Patch + Custom Header Injection
                string sampleDocx = Path.Combine(tempDir, "sample.docx");
                OfficeWordEngine.CreateSampleDocx(sampleDocx);
                OfficeScanResult docxScan = OfficeWordEngine.ScanDocx(sampleDocx, "F_DOCX", officeCfg);
                if (docxScan.Occurrences.Count < 2)
                {
                    Console.WriteLine("FAIL: Expected >= 2 DOCX paragraphs, got " + docxScan.Occurrences.Count);
                    return 30;
                }
                Dictionary<string, UniqueTranslationItem> docxUniq = new Dictionary<string, UniqueTranslationItem>(StringComparer.OrdinalIgnoreCase);
                for (int i = 0; i < docxScan.Occurrences.Count; i++)
                {
                    ExtractedOccurrence o = docxScan.Occurrences[i];
                    string uid = "W" + (i + 1).ToString("D3");
                    o.UniqueItemId = uid;
                    docxUniq[uid] = new UniqueTranslationItem
                    {
                        Id = uid,
                        SourceProtected = o.ProtectedText,
                        TranslatedProtected = "EN: " + o.ProtectedText,
                        Status = "translated"
                    };
                }
                string outDocx = Path.Combine(tempDir, "out_translated.docx");
                int docxPatched = OfficeWordEngine.PatchDocx(sampleDocx, outDocx, docxScan.Occurrences, docxUniq, officeCfg, hdrCfg, true);
                string docxHdrXml = ReadZipEntryText(outDocx, "word/header_les.xml");
                string docxDocXml = ReadZipEntryText(outDocx, "word/document.xml");
                string docxCtXml = ReadZipEntryText(outDocx, "[Content_Types].xml");
                string docxRelsXml = ReadZipEntryText(outDocx, "word/_rels/document.xml.rels");
                if (docxPatched < 2 || string.IsNullOrEmpty(docxHdrXml) || !docxHdrXml.Contains("LEONARDO HEADER") ||
                    !docxDocXml.Contains("headerReference") || !docxCtXml.Contains("header_les.xml") || !docxRelsXml.Contains("header_les.xml"))
                {
                    Console.WriteLine("FAIL: DOCX translate or Custom Header part/rel/sectPr verification failed.");
                    return 31;
                }
                Console.WriteLine(string.Format("[17] Word (.docx) OpenXML Scan, Translate & 3-Column Custom Header PASS ({0} paragraphs)!", docxPatched));

                // 18. LayoutBeautifier visual width, overflow analysis & AI shorten prompt
                List<UniqueTranslationItem> laList = new List<UniqueTranslationItem>
                {
                    new UniqueTranslationItem { Id = "L001", SourceProtected = "梁配筋图", TranslatedProtected = "Bản vẽ bố trí cốt thép dầm chính tầng mái kéo dài", Status = "translated" },
                    new UniqueTranslationItem { Id = "L002", SourceProtected = "柱", TranslatedProtected = "Cột", Status = "translated" }
                };
                Dictionary<string, UniqueTranslationItem> laMap = new Dictionary<string, UniqueTranslationItem>(StringComparer.OrdinalIgnoreCase);
                laMap["L001"] = laList[0];
                laMap["L002"] = laList[1];
                LayoutAuditReport laRep = LayoutBeautifier.AnalyzeTranslations(laList, null);
                string aiShorten = LayoutBeautifier.BuildAiShortenPrompt(laRep.Issues, laMap, "Vietnamese");
                if (laRep.OverflowCount != 1 || !laRep.RecommendedWidthFactorByUniqueId.ContainsKey("L001") || !aiShorten.Contains("max_chars"))
                {
                    Console.WriteLine("FAIL: LayoutBeautifier overflow or AI shorten prompt check failed.");
                    return 32;
                }
                Console.WriteLine(string.Format("[18] LayoutBeautifier PASS (Overflow={0}, L001 WidthFactor={1:0.00}, AI Shorten Prompt OK)!",
                    laRep.OverflowCount, laRep.RecommendedWidthFactorByUniqueId["L001"]));

                // 19. AutoUpdater SemVer comparisons
                if (AutoUpdater.CompareVersions("2.1.0", "2.0.0") <= 0 ||
                    AutoUpdater.CompareVersions("v2.0.0", "2.0.0") != 0 ||
                    AutoUpdater.CompareVersions("1.9.9", "2.0.0") >= 0)
                {
                    Console.WriteLine("FAIL: AutoUpdater.CompareVersions check failed.");
                    return 33;
                }
                Console.WriteLine("[19] AutoUpdater SemVer Check PASS!");

                // 20. CadPrinter AutoCAD 2021 DWG -> Vector PDF Plot
                string outPdf = Path.Combine(tempDir, "plotted_test.pdf");
                CadPrintOptions printOpt = new CadPrintOptions();
                printOpt.PaperSize = "A3";
                printOpt.Orientation = "Landscape";
                printOpt.ColorMode = "Monochrome";
                printOpt.PlotArea = "Extents";
                printOpt.OutputPdfPath = outPdf;
                CadPrintResult printRes = CadPrinter.PrintDwgToPdf(directOutBi, printOpt, conv, delegate(string m) { Console.WriteLine("    " + m); });
                if (!printRes.Success || !File.Exists(outPdf) || new FileInfo(outPdf).Length < 512)
                {
                    Console.WriteLine("FAIL: CadPrinter PDF plot failed: " + printRes.Message + "\nConsole:\n" + printRes.ConsoleOutput);
                    return 34;
                }
                Console.WriteLine(string.Format("[20] CadPrinter Vector PDF Plot PASS ({0:N0} bytes)!", new FileInfo(outPdf).Length));

                // 21. Real Excel COM (.xlsx + .xls legacy + .xlsm macro) Scan, Formula Preservation, Patch + Logo Header
                if (OfficeComEngine.IsExcelAvailable())
                {
                    string sampleLogoPng = Path.Combine(tempDir, "test_logo.png");
                    ExtractEmbeddedResourceToFile("app.png", sampleLogoPng);
                    OfficeHeaderConfig comHdr = new OfficeHeaderConfig();
                    comHdr.Enabled = true;
                    comHdr.LeftText = "TDS & Partners";
                    comHdr.CenterText = "{FILE}";
                    comHdr.RightText = "{DATE} Page {PAGE}/{PAGES}";
                    comHdr.LogoPath = sampleLogoPng;
                    comHdr.LogoPosition = "left";
                    comHdr.LogoHeightMm = 12;

                    // Test Excel COM on sampleXlsx + export outXlsxCom + convert/test .xls & .xlsm!
                    OfficeScanResult xlComScan = OfficeComEngine.ScanExcelCom(sampleXlsx, "F_XL_COM", officeCfg);
                    if (xlComScan.Occurrences.Count < 2)
                    {
                        Console.WriteLine("FAIL: ScanExcelCom returned too few occurrences: " + xlComScan.Occurrences.Count);
                        return 35;
                    }
                    Dictionary<string, UniqueTranslationItem> xlUniq = new Dictionary<string, UniqueTranslationItem>(StringComparer.OrdinalIgnoreCase);
                    for (int i = 0; i < xlComScan.Occurrences.Count; i++)
                    {
                        ExtractedOccurrence o = xlComScan.Occurrences[i];
                        string uid = "EC" + (i + 1).ToString("D3");
                        o.UniqueItemId = uid;
                        xlUniq[uid] = new UniqueTranslationItem
                        {
                            Id = uid,
                            SourceProtected = o.ProtectedText,
                            TranslatedProtected = "EN_COM: " + o.ProtectedText,
                            Status = "translated"
                        };
                    }

                    // Test patching to .xlsx + legacy .xls (56) + macro .xlsm (52) via Excel COM save + formula preservation!
                    string outXlsxCom = Path.Combine(tempDir, "com_out.xlsx");
                    int xlComPatched = OfficeComEngine.PatchExcelCom(sampleXlsx, outXlsxCom, xlComScan.Occurrences, xlUniq, officeCfg, comHdr, true);
                    OfficeScanResult xlVerify = OfficeComEngine.ScanExcelCom(outXlsxCom, "F_XL_VER", officeCfg);
                    bool foundEnCom = false;
                    for (int vi = 0; vi < xlVerify.Occurrences.Count; vi++)
                    {
                        if ((xlVerify.Occurrences[vi].RawText ?? "").StartsWith("EN_COM:", StringComparison.Ordinal)) { foundEnCom = true; break; }
                    }
                    if (xlComPatched < 2 || xlVerify.Occurrences.Count < 2 || !foundEnCom)
                    {
                        Console.WriteLine("FAIL: PatchExcelCom verification failed.");
                        return 36;
                    }

                    string sampleXlsLegacy = Path.Combine(tempDir, "sample_legacy.xls");
                    string sampleXlsmMacro = Path.Combine(tempDir, "sample_macro.xlsm");
                    PrepareLegacyAndMacroExcelSamples(sampleXlsx, sampleXlsLegacy, sampleXlsmMacro);

                    string[] extraPaths = new string[] { sampleXlsLegacy, sampleXlsmMacro };
                    for (int ep = 0; ep < extraPaths.Length; ep++)
                    {
                        string varSrc = extraPaths[ep];
                        OfficeScanResult varScan = OfficeComEngine.ScanExcelCom(varSrc, "F_XLV_" + ep, officeCfg);
                        for (int k = 0; k < varScan.Occurrences.Count; k++)
                        {
                            if ((varScan.Occurrences[k].RawText ?? "").StartsWith("=SUM", StringComparison.OrdinalIgnoreCase))
                            {
                                Console.WriteLine("FAIL: Formula cell leaked into translatable list for " + Path.GetFileName(varSrc));
                                return 36;
                            }
                        }
                        Dictionary<string, UniqueTranslationItem> varUniq = new Dictionary<string, UniqueTranslationItem>(StringComparer.OrdinalIgnoreCase);
                        for (int k = 0; k < varScan.Occurrences.Count; k++)
                        {
                            ExtractedOccurrence o = varScan.Occurrences[k];
                            string uid = "EV" + ep + "_" + (k + 1);
                            o.UniqueItemId = uid;
                            varUniq[uid] = new UniqueTranslationItem
                            {
                                Id = uid,
                                SourceProtected = o.ProtectedText,
                                TranslatedProtected = "EN_COM: " + o.ProtectedText,
                                Status = "translated"
                            };
                        }
                        string varDst = Path.Combine(tempDir, "patched_" + Path.GetFileName(varSrc));
                        int varPatched = OfficeComEngine.PatchExcelCom(varSrc, varDst, varScan.Occurrences, varUniq, officeCfg, comHdr, true);
                        OfficeScanResult varVer = OfficeComEngine.ScanExcelCom(varDst, "F_XLVER_" + ep, officeCfg);
                        bool foundVarEn = false;
                        for (int vi = 0; vi < varVer.Occurrences.Count; vi++)
                        {
                            if ((varVer.Occurrences[vi].RawText ?? "").StartsWith("EN_COM:", StringComparison.Ordinal)) { foundVarEn = true; break; }
                        }
                        // TableTop banner inserts row 1 cleanly, shifting formula row 2 -> row 3 intact!
                        if (varPatched < 2 || varVer.Occurrences.Count < 2 || !foundVarEn ||
                            !VerifyExcelCellFormulaIntact(varDst, 3, 3, "=SUM(10,20)"))
                        {
                            Console.WriteLine("FAIL: Legacy/Macro Excel round-trip or formula check failed for " + Path.GetFileName(varSrc));
                            return 36;
                        }
                    }
                    Console.WriteLine(string.Format("[21] Real Excel COM (.xlsx/.xls/.xlsm) Scan, Formula Keep, Patch & Logo Header PASS ({0} cells patched, zero repair dialog)!", xlComPatched));

                    // 22. Real Excel COM -> PDF Print
                    string xlPdfPath = Path.Combine(tempDir, "excel_printed.pdf");
                    CadPrintOptions xlPrintOpt = new CadPrintOptions();
                    xlPrintOpt.PaperSize = "A4";
                    xlPrintOpt.Orientation = "Landscape";
                    xlPrintOpt.ColorMode = "Color";
                    xlPrintOpt.ExcelScaleMode = "Fit1PageWide";
                    xlPrintOpt.OutputPdfPath = xlPdfPath;
                    CadPrintResult xlPdfRes = OfficeComEngine.PrintExcelToPdfCom(outXlsxCom, xlPrintOpt, null);
                    if (!xlPdfRes.Success || !File.Exists(xlPdfPath) || new FileInfo(xlPdfPath).Length < 512)
                    {
                        Console.WriteLine("FAIL: PrintExcelToPdfCom failed: " + xlPdfRes.Message);
                        return 37;
                    }
                    Console.WriteLine(string.Format("[22] Real Excel COM -> PDF Print PASS ({0:N0} bytes)!", new FileInfo(xlPdfPath).Length));

                    // 23. Real Word COM Scan, Patch + Logo Header + PDF Print
                    if (OfficeComEngine.IsWordAvailable())
                    {
                        OfficeScanResult wdComScan = OfficeComEngine.ScanWordCom(sampleDocx, "F_WD_COM", officeCfg);
                        Dictionary<string, UniqueTranslationItem> wdUniq = new Dictionary<string, UniqueTranslationItem>(StringComparer.OrdinalIgnoreCase);
                        for (int i = 0; i < wdComScan.Occurrences.Count; i++)
                        {
                            ExtractedOccurrence o = wdComScan.Occurrences[i];
                            string uid = "WC" + (i + 1).ToString("D3");
                            o.UniqueItemId = uid;
                            wdUniq[uid] = new UniqueTranslationItem
                            {
                                Id = uid,
                                SourceProtected = o.ProtectedText,
                                TranslatedProtected = "EN_WD: " + o.ProtectedText,
                                Status = "translated"
                            };
                        }
                        string outDocxCom = Path.Combine(tempDir, "com_out.docx");
                        int wdPatched = OfficeComEngine.PatchWordCom(sampleDocx, outDocxCom, wdComScan.Occurrences, wdUniq, officeCfg, comHdr);
                        OfficeScanResult wdVerify = OfficeComEngine.ScanWordCom(outDocxCom, "F_WD_VER", officeCfg);
                        if (wdPatched < 2 || wdVerify.Occurrences.Count < 2 || !wdVerify.Occurrences[0].RawText.StartsWith("EN_WD:"))
                        {
                            Console.WriteLine("FAIL: PatchWordCom verification failed.");
                            return 38;
                        }
                        string wdPdfPath = Path.Combine(tempDir, "word_printed.pdf");
                        CadPrintOptions wdPrintOpt = new CadPrintOptions();
                        wdPrintOpt.PaperSize = "A4";
                        wdPrintOpt.Orientation = "Portrait";
                        wdPrintOpt.OutputPdfPath = wdPdfPath;
                        CadPrintResult wdPdfRes = OfficeComEngine.PrintWordToPdfCom(outDocxCom, wdPrintOpt, null);
                        if (!wdPdfRes.Success || !File.Exists(wdPdfPath) || new FileInfo(wdPdfPath).Length < 512)
                        {
                            Console.WriteLine("FAIL: PrintWordToPdfCom failed: " + wdPdfRes.Message);
                            return 39;
                        }
                        Console.WriteLine(string.Format("[23] Real Word COM Translate, Logo Header & PDF Print PASS ({0} paras, {1:N0} PDF bytes)!", wdPatched, new FileInfo(wdPdfPath).Length));
                    }
                }
                else
                {
                    Console.WriteLine("[21-23] SKIP: Office COM not installed on this machine.");
                }

                // 24. Supported Formats Coverage & Legacy/Macro Excel Extension Routing
                string[] allExcel = new string[] { ".xls", ".xlsx", ".xlsm", ".xlsb", ".xltx", ".xltm" };
                string[] allWord = new string[] { ".doc", ".docx", ".docm", ".rtf" };
                for (int i = 0; i < allExcel.Length; i++)
                {
                    if (!OfficeComEngine.IsExcelExtension(allExcel[i]) || !OfficeComEngine.IsSupportedExtension(allExcel[i]))
                    {
                        Console.WriteLine("FAIL: Excel extension check failed for " + allExcel[i]);
                        return 40;
                    }
                }
                for (int i = 0; i < allWord.Length; i++)
                {
                    if (!OfficeComEngine.IsWordExtension(allWord[i]) || !OfficeComEngine.IsSupportedExtension(allWord[i]))
                    {
                        Console.WriteLine("FAIL: Word extension check failed for " + allWord[i]);
                        return 41;
                    }
                }
                Console.WriteLine("[24] Legacy/Modern/Macro Excel (.xls/.xlsx/.xlsm/.xlsb) & Word (.doc/.docx/.docm/.rtf) Extension Routing PASS!");

                // 25-27. Excel Page Break View Inspection, Table-Top Logo Header & Selective PDF Printing
                if (OfficeComEngine.IsExcelAvailable())
                {
                    string messyXlsx = Path.Combine(tempDir, "messy_print_test.xlsx");
                    BuildMessyExcelWorkbookForPrintTest(messyXlsx);

                    // 25. Smart Bordered Table Detection + Stray Outlier Exclusion + Empty Sheet Skip
                    ExcelWorkbookInspectResult insp = ExcelPrintStudioEngine.InspectExcelForPrintCom(messyXlsx);
                    ExcelSheetInspectData mainSh = null, emptySh = null;
                    for (int si = 0; si < insp.Sheets.Count; si++)
                    {
                        if (string.Equals(insp.Sheets[si].SheetName, "MainTable", StringComparison.OrdinalIgnoreCase)) mainSh = insp.Sheets[si];
                        if (string.Equals(insp.Sheets[si].SheetName, "EmptySheet", StringComparison.OrdinalIgnoreCase)) emptySh = insp.Sheets[si];
                    }
                    if (!insp.Success || insp.Sheets.Count != 2 || mainSh == null || emptySh == null ||
                        mainSh.IsEmpty || !mainSh.Included ||
                        mainSh.AutoLastCol > 7 || mainSh.AutoLastRow > 12 ||
                        !emptySh.IsEmpty || emptySh.Included)
                    {
                        Console.WriteLine("FAIL [25]: InspectExcelForPrintCom failed bounds/empty check: err=" + insp.Error +
                            (mainSh != null ? (" Auto=" + mainSh.AutoFirstCol + ".." + mainSh.AutoLastCol + ",R=" + mainSh.AutoLastRow) : ""));
                        return 42;
                    }
                    Console.WriteLine(string.Format("[25] Page Break View Auto-Table & Empty-Sheet Skip PASS (Table=A{0}:{1}{2}, ignored M25/N26, EmptySheet=Empty)!",
                        mainSh.AutoFirstRow, ExcelPrintStudioEngine.ToColLetters(mainSh.AutoLastCol), mainSh.AutoLastRow));

                    // 26. Idempotent Table-Top Banner Header Insertion (spanning ONLY firstCol..lastCol)
                    string pbLogoPng = Path.Combine(tempDir, "pb_logo.png");
                    ExtractEmbeddedResourceToFile("app.png", pbLogoPng);
                    OfficeHeaderConfig pbHdr = new OfficeHeaderConfig();
                    pbHdr.Enabled = true;
                    pbHdr.HeaderAnchorMode = "TableTop";
                    pbHdr.RepeatBannerOnPages = true;
                    pbHdr.LeftText = "TDS Company";
                    pbHdr.CenterText = "{FILE}";
                    pbHdr.RightText = "{DATE}";
                    pbHdr.LogoPath = pbLogoPng;
                    pbHdr.LogoPosition = "left";
                    pbHdr.LogoHeightMm = 12;

                    CadPrintOptions pbOpt = new CadPrintOptions();
                    pbOpt.PaperSize = "A3";
                    pbOpt.Orientation = "Landscape";
                    pbOpt.ExcelScaleMode = "ManualZoom";
                    pbOpt.ExcelZoomPercent = 85;
                    pbOpt.CenterHorizontally = true;

                    ExcelWorkbookPrintPlan pbPlan = new ExcelWorkbookPrintPlan { FilePath = messyXlsx };
                    pbPlan.Sheets.Add(new ExcelSheetPrintPlan
                    {
                        SheetIndex = mainSh.SheetIndex,
                        SheetName = mainSh.SheetName,
                        Included = true,
                        FirstRow = mainSh.AutoFirstRow,
                        FirstCol = mainSh.AutoFirstCol,
                        LastRow = mainSh.AutoLastRow,
                        LastCol = mainSh.AutoLastCol,
                        HBreaks = new List<int> { 7 },
                        VBreaks = new List<int> { 4 }
                    });
                    pbPlan.Sheets.Add(new ExcelSheetPrintPlan
                    {
                        SheetIndex = emptySh.SheetIndex,
                        SheetName = emptySh.SheetName,
                        Included = false
                    });

                    string tableHdrOut1 = Path.Combine(tempDir, "table_hdr_once.xlsx");
                    string tableHdrOut2 = Path.Combine(tempDir, "table_hdr_twice.xlsx");
                    string applyMsg;
                    if (!ExcelPrintStudioEngine.ApplyPrintSetupAndHeaderToExcelCom(messyXlsx, tableHdrOut1, pbPlan, pbOpt, pbHdr, out applyMsg))
                    {
                        Console.WriteLine("FAIL [26]: ApplyPrintSetupAndHeaderToExcelCom first pass failed: " + applyMsg);
                        return 43;
                    }
                    ExcelWorkbookInspectResult inspAfter1 = ExcelPrintStudioEngine.InspectExcelForPrintCom(tableHdrOut1);
                    ExcelSheetInspectData mainAfter1 = null;
                    for (int si = 0; si < inspAfter1.Sheets.Count; si++)
                        if (string.Equals(inspAfter1.Sheets[si].SheetName, "MainTable", StringComparison.OrdinalIgnoreCase)) mainAfter1 = inspAfter1.Sheets[si];
                    if (!inspAfter1.Success || mainAfter1 == null || !mainAfter1.HasLesHeaderBanner)
                    {
                        Console.WriteLine("FAIL [26]: _LES_HDR_BANNER missing after TableTop apply.");
                        return 43;
                    }
                    pbPlan.Sheets[0].FirstRow = mainAfter1.PrintFirstRow;
                    pbPlan.Sheets[0].LastRow = mainAfter1.PrintLastRow;
                    if (!ExcelPrintStudioEngine.ApplyPrintSetupAndHeaderToExcelCom(tableHdrOut1, tableHdrOut2, pbPlan, pbOpt, pbHdr, out applyMsg))
                    {
                        Console.WriteLine("FAIL [26]: ApplyPrintSetupAndHeaderToExcelCom second pass failed: " + applyMsg);
                        return 43;
                    }
                    ExcelWorkbookInspectResult inspAfter2 = ExcelPrintStudioEngine.InspectExcelForPrintCom(tableHdrOut2);
                    ExcelSheetInspectData mainAfter2 = null;
                    for (int si = 0; si < inspAfter2.Sheets.Count; si++)
                        if (string.Equals(inspAfter2.Sheets[si].SheetName, "MainTable", StringComparison.OrdinalIgnoreCase)) mainAfter2 = inspAfter2.Sheets[si];
                    if (!inspAfter2.Success || mainAfter2 == null || mainAfter2.UsedLastRow != mainAfter1.UsedLastRow)
                    {
                        Console.WriteLine("FAIL [26]: Idempotent second apply shifted rows unexpectedly.");
                        return 43;
                    }
                    Console.WriteLine("[26] Idempotent Table-Top Header Banner (firstCol..lastCol + Logo + RepeatTitleRows) PASS!");

                    // 27. Multi-Sheet Selective PDF Export with Manual H/V Breaks & Table-Top Header
                    string pbPdfOut = Path.Combine(tempDir, "pagebreak_plan_out.pdf");
                    pbOpt.OutputPdfPath = pbPdfOut;
                    pbPlan.Sheets[0].FirstRow = mainSh.AutoFirstRow;
                    pbPlan.Sheets[0].LastRow = mainSh.AutoLastRow;
                    CadPrintResult pbPdfRes = ExcelPrintStudioEngine.PrintExcelWithPlanCom(messyXlsx, pbPlan, pbOpt, pbHdr, true, null);
                    if (!pbPdfRes.Success || !File.Exists(pbPdfOut) || new FileInfo(pbPdfOut).Length < 4096)
                    {
                        Console.WriteLine("FAIL [27]: PrintExcelWithPlanCom failed: " + pbPdfRes.Message);
                        return 44;
                    }
                    Console.WriteLine(string.Format("[27] Selective Excel PDF Print (Custom PrintArea + H/V Breaks + Table-Top Logo) PASS ({0:N0} bytes)!", new FileInfo(pbPdfOut).Length));

                    // 28. Strict Selective Sheet Exclusion (Unticked sheets MUST NEVER be printed!)
                    string threeSheetXlsx = Path.Combine(tempDir, "three_sheets_sel.xlsx");
                    BuildThreeSheetExcelTestWorkbook(threeSheetXlsx);
                    ExcelWorkbookInspectResult insp3 = ExcelPrintStudioEngine.InspectExcelForPrintCom(threeSheetXlsx);
                    if (!insp3.Success || insp3.Sheets.Count != 3)
                    {
                        Console.WriteLine("FAIL [28]: Inspect 3-sheet workbook failed.");
                        return 45;
                    }

                    // 28a: Tick ONLY Sheet 2 ("Bang_B")
                    ExcelWorkbookPrintPlan pOnlyB = new ExcelWorkbookPrintPlan { FilePath = threeSheetXlsx };
                    for (int sIdx = 0; sIdx < insp3.Sheets.Count; sIdx++)
                    {
                        ExcelSheetInspectData sh = insp3.Sheets[sIdx];
                        pOnlyB.Sheets.Add(new ExcelSheetPrintPlan
                        {
                            SheetIndex = sh.SheetIndex,
                            SheetName = sh.SheetName,
                            Included = string.Equals(sh.SheetName, "Bang_B", StringComparison.OrdinalIgnoreCase),
                            FirstRow = sh.AutoFirstRow, FirstCol = sh.AutoFirstCol, LastRow = sh.AutoLastRow, LastCol = sh.AutoLastCol
                        });
                    }
                    string pdfOnlyB = Path.Combine(tempDir, "only_B.pdf");
                    pbOpt.OutputPdfPath = pdfOnlyB;
                    CadPrintResult rOnlyB = ExcelPrintStudioEngine.PrintExcelWithPlanCom(threeSheetXlsx, pOnlyB, pbOpt, pbHdr, false, null);
                    if (!rOnlyB.Success || rOnlyB.Message.IndexOf("(1 sheet)", StringComparison.OrdinalIgnoreCase) < 0 || !File.Exists(pdfOnlyB) || new FileInfo(pdfOnlyB).Length < 2048)
                    {
                        Console.WriteLine("FAIL [28a]: Tick-only Bang_B failed: " + rOnlyB.Message);
                        return 45;
                    }

                    // 28b: Tick ZERO sheets -> MUST refuse export
                    ExcelWorkbookPrintPlan pNone = new ExcelWorkbookPrintPlan { FilePath = threeSheetXlsx };
                    for (int sIdx = 0; sIdx < insp3.Sheets.Count; sIdx++)
                    {
                        ExcelSheetInspectData sh = insp3.Sheets[sIdx];
                        pNone.Sheets.Add(new ExcelSheetPrintPlan { SheetIndex = sh.SheetIndex, SheetName = sh.SheetName, Included = false });
                    }
                    pbOpt.OutputPdfPath = Path.Combine(tempDir, "none_sel.pdf");
                    CadPrintResult rNone = ExcelPrintStudioEngine.PrintExcelWithPlanCom(threeSheetXlsx, pNone, pbOpt, pbHdr, false, null);
                    if (rNone.Success)
                    {
                        Console.WriteLine("FAIL [28b]: Zero ticked sheets should fail instead of exporting!");
                        return 45;
                    }

                    // 28c: Tick A & C (skip middle Sheet B) -> MUST export exactly 2 sheets
                    ExcelWorkbookPrintPlan pAC = new ExcelWorkbookPrintPlan { FilePath = threeSheetXlsx };
                    for (int sIdx = 0; sIdx < insp3.Sheets.Count; sIdx++)
                    {
                        ExcelSheetInspectData sh = insp3.Sheets[sIdx];
                        pAC.Sheets.Add(new ExcelSheetPrintPlan
                        {
                            SheetIndex = sh.SheetIndex,
                            SheetName = sh.SheetName,
                            Included = !string.Equals(sh.SheetName, "Bang_B", StringComparison.OrdinalIgnoreCase),
                            FirstRow = sh.AutoFirstRow, FirstCol = sh.AutoFirstCol, LastRow = sh.AutoLastRow, LastCol = sh.AutoLastCol
                        });
                    }
                    string pdfAC = Path.Combine(tempDir, "only_AC.pdf");
                    pbOpt.OutputPdfPath = pdfAC;
                    CadPrintResult rAC = ExcelPrintStudioEngine.PrintExcelWithPlanCom(threeSheetXlsx, pAC, pbOpt, pbHdr, false, null);
                    if (!rAC.Success || rAC.Message.IndexOf("(2 sheet)", StringComparison.OrdinalIgnoreCase) < 0 || !File.Exists(pdfAC) || new FileInfo(pdfAC).Length < 2048)
                    {
                        Console.WriteLine("FAIL [28c]: Tick A+C failed: " + rAC.Message);
                        return 45;
                    }

                    // 28d: Explicit plan omitting Sheet C -> Sheet C MUST NOT fall back to Included=true
                    ExcelWorkbookPrintPlan pOmit = new ExcelWorkbookPrintPlan { FilePath = threeSheetXlsx };
                    pOmit.Sheets.Add(new ExcelSheetPrintPlan
                    {
                        SheetIndex = insp3.Sheets[0].SheetIndex,
                        SheetName = insp3.Sheets[0].SheetName,
                        Included = true,
                        FirstRow = insp3.Sheets[0].AutoFirstRow, FirstCol = insp3.Sheets[0].AutoFirstCol,
                        LastRow = insp3.Sheets[0].AutoLastRow, LastCol = insp3.Sheets[0].AutoLastCol
                    });
                    pOmit.Sheets.Add(new ExcelSheetPrintPlan
                    {
                        SheetIndex = insp3.Sheets[1].SheetIndex,
                        SheetName = insp3.Sheets[1].SheetName,
                        Included = false
                    });
                    pbOpt.OutputPdfPath = Path.Combine(tempDir, "omit_C.pdf");
                    CadPrintResult rOmit = ExcelPrintStudioEngine.PrintExcelWithPlanCom(threeSheetXlsx, pOmit, pbOpt, pbHdr, false, null);
                    if (!rOmit.Success || rOmit.Message.IndexOf("(1 sheet)", StringComparison.OrdinalIgnoreCase) < 0)
                    {
                        Console.WriteLine("FAIL [28d]: Omitted sheet leaked into export: " + rOmit.Message);
                        return 45;
                    }
                    Console.WriteLine("[28] Strict Selective Sheet Exclusion (1-of-3, 0-of-3 block, 2-of-3, omitted sheet skip) PASS!");

                    // 29. Native Excel Fit 1x1 Inheritance & Auto-Break Filter on 17-Col x 33-Row Sheet
                    string wide1PageXlsx = Path.Combine(tempDir, "wide_17col_1page.xlsx");
                    BuildWideRoadTableWorkbookWithFit1x1(wide1PageXlsx);
                    ExcelWorkbookInspectResult wideInsp = ExcelPrintStudioEngine.InspectExcelForPrintCom(wide1PageXlsx);
                    if (!wideInsp.Success || wideInsp.Sheets.Count != 1)
                    {
                        Console.WriteLine("FAIL [29]: Inspect wide 17-col sheet failed: " + wideInsp.Error);
                        return 46;
                    }
                    ExcelSheetInspectData ws17 = wideInsp.Sheets[0];
                    if (ws17.NativeZoom != 0 || ws17.NativeFitWide != 1 || ws17.NativeFitTall != 1 ||
                        !string.Equals(ws17.NativeOrientation, "Landscape", StringComparison.OrdinalIgnoreCase) ||
                        !string.Equals(ws17.NativePaperSize, "A3", StringComparison.OrdinalIgnoreCase) ||
                        ws17.ExistingHBreaks.Count > 0 || ws17.ExistingVBreaks.Count > 0)
                    {
                        Console.WriteLine(string.Format("FAIL [29]: Native PageSetup mismatch (Zoom={0}, FitW={1}, FitT={2}, Orient={3}, Paper={4}, HBrk={5}, VBrk={6})",
                            ws17.NativeZoom, ws17.NativeFitWide, ws17.NativeFitTall, ws17.NativeOrientation, ws17.NativePaperSize,
                            ws17.ExistingHBreaks.Count, ws17.ExistingVBreaks.Count));
                        return 46;
                    }
                    ExcelWorkbookPrintPlan fit1Plan = new ExcelWorkbookPrintPlan { FilePath = wide1PageXlsx };
                    fit1Plan.Sheets.Add(new ExcelSheetPrintPlan
                    {
                        SheetIndex = ws17.SheetIndex,
                        SheetName = ws17.SheetName,
                        Included = true,
                        FirstRow = ws17.AutoFirstRow,
                        FirstCol = ws17.AutoFirstCol,
                        LastRow = ws17.AutoLastRow,
                        LastCol = ws17.AutoLastCol,
                        PaperSize = "A3",
                        Orientation = "Landscape",
                        ScaleMode = "Fit1Page",
                        FitWide = 1,
                        FitTall = 1
                    });
                    string pdf1Page = Path.Combine(tempDir, "wide_fit1x1.pdf");
                    CadPrintOptions fit1Opt = new CadPrintOptions { OutputPdfPath = pdf1Page, PaperSize = "A3", Orientation = "Landscape", ExcelScaleMode = "FitAll" };
                    CadPrintResult fit1Res = ExcelPrintStudioEngine.PrintExcelWithPlanCom(wide1PageXlsx, fit1Plan, fit1Opt, pbHdr, true, null);
                    if (!fit1Res.Success || !File.Exists(pdf1Page) || new FileInfo(pdf1Page).Length < 2048)
                    {
                        Console.WriteLine("FAIL [29]: Fit 1x1 PDF export failed: " + fit1Res.Message);
                        return 46;
                    }
                    Console.WriteLine(string.Format("[29] Native Excel Fit 1x1 Inheritance & 17x33 Zero-AutoBreak Export PASS ({0:N0} bytes)!", new FileInfo(pdf1Page).Length));

                    // 30. 4-Slot Multiline Table-Top Header & SavedPresets Round-Trip
                    string slot4Xlsx = Path.Combine(tempDir, "slot4_multiline.xlsx");
                    BuildWideRoadTableWorkbookWithFit1x1(slot4Xlsx);
                    OfficeHeaderConfig hdr4Slot = new OfficeHeaderConfig();
                    hdr4Slot.Enabled = true;
                    hdr4Slot.LayoutMode = "4Slot";
                    hdr4Slot.CompanyName = "CONG TY CO PHAN TU VAN XAY DUNG & NANG LUONG TAI TAO\nCHI NHANH MIEN NAM";
                    hdr4Slot.DocCode = "HS-{FILE}";
                    hdr4Slot.SubCode = "{DATE}\n{SHEET}";
                    hdr4Slot.LogoPath = pbLogoPng;
                    hdr4Slot.AllowWrap = true;
                    hdr4Slot.MaxCharsPerLine = 24;
                    hdr4Slot.HeaderAnchorMode = "TableTop";
                    hdr4Slot.RepeatBannerOnPages = true;
                    HeaderPreset preset1 = new HeaderPreset();
                    preset1.Id = "preset_custom_1";
                    preset1.Name = "Custom Preset 1";
                    preset1.LayoutMode = "4Slot";
                    preset1.CompanyName = "Company A";
                    HeaderPreset preset2 = new HeaderPreset();
                    preset2.Id = "preset_custom_2";
                    preset2.Name = "Custom Preset 2";
                    preset2.LayoutMode = "Classic";
                    preset2.CompanyName = "Company B";
                    hdr4Slot.SavedPresets = new List<HeaderPreset>();
                    hdr4Slot.SavedPresets.Add(preset1);
                    hdr4Slot.SavedPresets.Add(preset2);

                    ExcelWorkbookInspectResult slot4Insp = ExcelPrintStudioEngine.InspectExcelForPrintCom(slot4Xlsx);
                    if (!slot4Insp.Success || slot4Insp.Sheets.Count < 1)
                    {
                        Console.WriteLine("FAIL [30]: Inspect 4-slot sheet failed: " + slot4Insp.Error);
                        return 47;
                    }
                    ExcelSheetInspectData s4sh = slot4Insp.Sheets[0];
                    ExcelWorkbookPrintPlan plan4 = new ExcelWorkbookPrintPlan { FilePath = slot4Xlsx };
                    plan4.Sheets.Add(new ExcelSheetPrintPlan
                    {
                        SheetIndex = s4sh.SheetIndex,
                        SheetName = s4sh.SheetName,
                        Included = true,
                        FirstRow = s4sh.AutoFirstRow,
                        FirstCol = s4sh.AutoFirstCol,
                        LastRow = s4sh.AutoLastRow,
                        LastCol = s4sh.AutoLastCol,
                        PaperSize = "A3",
                        Orientation = "Landscape",
                        ScaleMode = "Fit1Page",
                        FitWide = 1,
                        FitTall = 1
                    });
                    string pdf4Slot = Path.Combine(tempDir, "slot4_multiline.pdf");
                    string slot4OutXlsx = Path.Combine(tempDir, "slot4_out.xlsx");
                    CadPrintOptions opt4 = new CadPrintOptions { OutputPdfPath = pdf4Slot, PaperSize = "A3", Orientation = "Landscape", ExcelScaleMode = "FitAll" };
                    string applyMsg4;
                    if (!ExcelPrintStudioEngine.ApplyPrintSetupAndHeaderToExcelCom(slot4Xlsx, slot4OutXlsx, plan4, opt4, hdr4Slot, out applyMsg4))
                    {
                        Console.WriteLine("FAIL [30]: Apply 4-slot header failed: " + applyMsg4);
                        return 47;
                    }

                    // Inspect Row 1 RowHeight via pure IDispatch COM on slot4OutXlsx
                    object xlApp2 = null, wbs2 = null, wb2 = null, sheets2 = null, sht2 = null, rows2 = null, row1 = null;
                    try
                    {
                        Type xlType2 = Type.GetTypeFromProgID("Excel.Application");
                        xlApp2 = Activator.CreateInstance(xlType2);
                        xlType2.InvokeMember("Visible", BindingFlags.SetProperty, null, xlApp2, new object[] { false });
                        xlType2.InvokeMember("DisplayAlerts", BindingFlags.SetProperty, null, xlApp2, new object[] { false });
                        wbs2 = xlType2.InvokeMember("Workbooks", BindingFlags.GetProperty, null, xlApp2, null);
                        wb2 = wbs2.GetType().InvokeMember("Open", BindingFlags.InvokeMethod, null, wbs2, new object[] { slot4OutXlsx, 0, true });
                        sheets2 = wb2.GetType().InvokeMember("Worksheets", BindingFlags.GetProperty, null, wb2, null);
                        sht2 = sheets2.GetType().InvokeMember("Item", BindingFlags.GetProperty, null, sheets2, new object[] { 1 });
                        rows2 = sht2.GetType().InvokeMember("Rows", BindingFlags.GetProperty, null, sht2, null);
                        row1 = rows2.GetType().InvokeMember("Item", BindingFlags.GetProperty, null, rows2, new object[] { 1 });
                        double rowHeight = Convert.ToDouble(row1.GetType().InvokeMember("RowHeight", BindingFlags.GetProperty, null, row1, null));
                        wb2.GetType().InvokeMember("Close", BindingFlags.InvokeMethod, null, wb2, new object[] { false });
                        xlType2.InvokeMember("Quit", BindingFlags.InvokeMethod, null, xlApp2, null);
                        if (rowHeight < 36.0)
                        {
                            Console.WriteLine(string.Format("FAIL [30]: Row 1 RowHeight {0:F1} < 36.0", rowHeight));
                            return 47;
                        }
                    }
                    catch (Exception exCom)
                    {
                        Console.WriteLine("FAIL [30]: COM RowHeight check failed: " + exCom.Message);
                        return 47;
                    }
                    finally
                    {
                        if (row1 != null) { try { Marshal.FinalReleaseComObject(row1); } catch { } }
                        if (rows2 != null) { try { Marshal.FinalReleaseComObject(rows2); } catch { } }
                        if (sht2 != null) { try { Marshal.FinalReleaseComObject(sht2); } catch { } }
                        if (sheets2 != null) { try { Marshal.FinalReleaseComObject(sheets2); } catch { } }
                        if (wb2 != null) { try { Marshal.FinalReleaseComObject(wb2); } catch { } }
                        if (wbs2 != null) { try { Marshal.FinalReleaseComObject(wbs2); } catch { } }
                        if (xlApp2 != null) { try { Marshal.FinalReleaseComObject(xlApp2); } catch { } }
                    }

                    // Print to PDF and verify > 4096 bytes
                    CadPrintResult res4 = ExcelPrintStudioEngine.PrintExcelWithPlanCom(slot4Xlsx, plan4, opt4, hdr4Slot, true, null);
                    if (!res4.Success || !File.Exists(pdf4Slot) || new FileInfo(pdf4Slot).Length < 4096)
                    {
                        Console.WriteLine(string.Format("FAIL [30]: 4-Slot PDF export failed or too small ({0})", res4.Message));
                        return 47;
                    }

                    // Verify JavaScriptSerializer round-trip preserves SavedPresets
                    System.Web.Script.Serialization.JavaScriptSerializer jsRt = new System.Web.Script.Serialization.JavaScriptSerializer();
                    string hdrJson = jsRt.Serialize(hdr4Slot);
                    OfficeHeaderConfig hdrRt = jsRt.Deserialize<OfficeHeaderConfig>(hdrJson);
                    if (hdrRt.SavedPresets == null || hdrRt.SavedPresets.Count != 2 ||
                        hdrRt.SavedPresets[0].Id != "preset_custom_1" || hdrRt.SavedPresets[1].Id != "preset_custom_2")
                    {
                        Console.WriteLine("FAIL [30]: SavedPresets round-trip mismatch");
                        return 47;
                    }

                    Console.WriteLine(string.Format("[30] 4-Slot Multiline Table-Top Header & SavedPresets Round-Trip PASS ({0:N0} bytes)!", new FileInfo(pdf4Slot).Length));
                }

                Console.WriteLine("=== ALL 30 SELF-TESTS PASSED ===");
                return 0;
            }
            catch (Exception ex)
            {
                Console.WriteLine("FAIL EXCEPTION: " + ex.ToString());
                return 99;
            }
            finally
            {
                try { Directory.Delete(tempDir, true); } catch { }
            }
        }

        private static string BuildUnicodeFontTestDxfFromRoundtrip(string baseDxfPath, string tempDir)
        {
            List<DxfPair> pairs = DxfEngine.ParseDxf(baseDxfPath);
            List<DxfPair> outPairs = new List<DxfPair>(pairs.Count + 40);
            bool inStyleTable = false;
            bool injectedExtraStyles = false;
            int i = 0;
            while (i < pairs.Count)
            {
                DxfPair p = pairs[i];
                if (p.Code == 0 && p.Value == "TABLE" && i + 1 < pairs.Count && pairs[i + 1].Code == 2 && pairs[i + 1].Value.Trim().ToUpperInvariant() == "STYLE")
                {
                    inStyleTable = true;
                    outPairs.Add(p);
                    outPairs.Add(pairs[i + 1]);
                    i += 2;
                    continue;
                }
                if (inStyleTable && p.Code == 0 && p.Value == "STYLE" && !injectedExtraStyles)
                {
                    // Rewrite first STYLE (Standard) to mimic empty code 3 + 1001 ACAD SimSun (34306)
                    outPairs.Add(p);
                    i++;
                    while (i < pairs.Count && pairs[i].Code != 0)
                    {
                        if (pairs[i].Code == 3) outPairs.Add(new DxfPair(3, ""));
                        else if (pairs[i].Code == 1001) { i++; while (i < pairs.Count && pairs[i].Code >= 1000) i++; continue; }
                        else outPairs.Add(pairs[i]);
                        i++;
                    }
                    outPairs.Add(new DxfPair(1001, "ACAD"));
                    outPairs.Add(new DxfPair(1000, "SimSun"));
                    outPairs.Add(new DxfPair(1071, "34306"));

                    // Also add a Style-Vnarial (bold flag 0x02000000 | 34 = 33554466) and a shape STYLE (70=1, ltypeshp.shx)
                    outPairs.Add(new DxfPair(0, "STYLE"));
                    outPairs.Add(new DxfPair(5, "9E01"));
                    outPairs.Add(new DxfPair(330, "3"));
                    outPairs.Add(new DxfPair(100, "AcDbSymbolTableRecord"));
                    outPairs.Add(new DxfPair(100, "AcDbTextStyleTableRecord"));
                    outPairs.Add(new DxfPair(2, "Style-Vnarial"));
                    outPairs.Add(new DxfPair(70, "0"));
                    outPairs.Add(new DxfPair(40, "0.0"));
                    outPairs.Add(new DxfPair(41, "1.0"));
                    outPairs.Add(new DxfPair(50, "0.0"));
                    outPairs.Add(new DxfPair(71, "0"));
                    outPairs.Add(new DxfPair(42, "0.2"));
                    outPairs.Add(new DxfPair(3, ""));
                    outPairs.Add(new DxfPair(4, ""));
                    outPairs.Add(new DxfPair(1001, "ACAD"));
                    outPairs.Add(new DxfPair(1000, ".VnArial"));
                    outPairs.Add(new DxfPair(1071, "33554466"));

                    outPairs.Add(new DxfPair(0, "STYLE"));
                    outPairs.Add(new DxfPair(5, "9E02"));
                    outPairs.Add(new DxfPair(330, "3"));
                    outPairs.Add(new DxfPair(100, "AcDbSymbolTableRecord"));
                    outPairs.Add(new DxfPair(100, "AcDbTextStyleTableRecord"));
                    outPairs.Add(new DxfPair(2, ""));
                    outPairs.Add(new DxfPair(70, "1"));
                    outPairs.Add(new DxfPair(40, "0.0"));
                    outPairs.Add(new DxfPair(41, "1.0"));
                    outPairs.Add(new DxfPair(50, "0.0"));
                    outPairs.Add(new DxfPair(71, "0"));
                    outPairs.Add(new DxfPair(42, "0.2"));
                    outPairs.Add(new DxfPair(3, "ltypeshp.shx"));
                    outPairs.Add(new DxfPair(4, ""));

                    injectedExtraStyles = true;
                    continue;
                }
                if (inStyleTable && p.Code == 0 && p.Value == "ENDTAB")
                {
                    inStyleTable = false;
                }
                if (p.Code == 1 && p.Value.Contains("SimSun|b0|i0;"))
                {
                    outPairs.Add(new DxfPair(1, p.Value.Replace("SimSun|b0|i0;", "SimSun|b1|i0|c134|p2;")));
                    i++;
                    continue;
                }
                outPairs.Add(p);
                i++;
            }

            DxfEngine.UpdateHandseedPublic(outPairs, 0xA000);
            string path = Path.Combine(tempDir, "font_test.dxf");
            DxfEngine.WriteDxf(path, outPairs);
            return path;
        }

        private static bool CreateSampleDwgWithAcCore(string seedDxf, string outDwg, string accorePath)
        {
            string scrPath = Path.Combine(Path.GetDirectoryName(outDwg), "seed.scr");
            string lispOut = outDwg.Replace("\\", "/");
            StringBuilder scr = new StringBuilder();
            scr.AppendLine("FILEDIA 0");
            scr.AppendLine("CMDDIA 0");
            scr.AppendLine("(entmake (list '(0 . \"MTEXT\") '(100 . \"AcDbEntity\") '(8 . \"STRUCT_TEXT\") '(100 . \"AcDbMText\") '(10 0.0 0.0 0.0) '(40 . 200.0) '(41 . 2000.0) '(1 . \"{\\\\fSimSun|b0|i0;General Structural Note\\\\PUse HRB400 steel}\")))");
            scr.AppendLine(string.Format("(command \"_.SAVEAS\" \"2018\" \"{0}\")", lispOut));
            scr.AppendLine("_.QUIT _Y");
            File.WriteAllText(scrPath, scr.ToString(), new UTF8Encoding(false));

            System.Diagnostics.ProcessStartInfo psi = new System.Diagnostics.ProcessStartInfo();
            psi.FileName = accorePath;
            psi.Arguments = string.Format("/i \"{0}\" /s \"{1}\" /l en-US", seedDxf, scrPath);
            psi.UseShellExecute = false;
            psi.CreateNoWindow = true;
            using (System.Diagnostics.Process p = System.Diagnostics.Process.Start(psi))
            {
                if (!p.WaitForExit(30000)) { try { p.Kill(); } catch { } return false; }
            }
            return File.Exists(outDwg) && new FileInfo(outDwg).Length > 0;
        }

        private static void ExtractEmbeddedResourceToFile(string endsWithName, string destPath)
        {
            ExtractResourceToFile(endsWithName, destPath);
        }

        private static object TestComGet(object t, string n, params object[] a)
        {
            return t.GetType().InvokeMember(n, BindingFlags.GetProperty, null, t, a != null && a.Length > 0 ? a : null);
        }

        private static void TestComSet(object t, string n, object v)
        {
            t.GetType().InvokeMember(n, BindingFlags.SetProperty, null, t, new object[] { v });
        }

        private static object TestComCall(object t, string n, params object[] a)
        {
            return t.GetType().InvokeMember(n, BindingFlags.InvokeMethod, null, t, a != null && a.Length > 0 ? a : null);
        }

        private static void PrepareLegacyAndMacroExcelSamples(string srcXlsx, string dstXlsLegacy, string dstXlsmMacro)
        {
            Type xlType = Type.GetTypeFromProgID("Excel.Application", true);
            string tmpSrc = Path.Combine(Path.GetDirectoryName(dstXlsLegacy), "tmp_xl_seed_" + Guid.NewGuid().ToString("N") + ".xlsx");
            File.Copy(srcXlsx, tmpSrc, true);
            object app = null, books = null, wb = null, ws = null, cell = null;
            try
            {
                app = Activator.CreateInstance(xlType);
                TestComSet(app, "Visible", false);
                TestComSet(app, "DisplayAlerts", false);
                books = TestComGet(app, "Workbooks");
                wb = TestComCall(books, "Open", Path.GetFullPath(tmpSrc), 0, false);
                object sheets = TestComGet(wb, "Worksheets");
                ws = TestComGet(sheets, "Item", 1);
                Marshal.FinalReleaseComObject(sheets);
                cell = TestComGet(ws, "Cells", 2, 3);
                TestComSet(cell, "Formula", "=SUM(10,20)");
                if (File.Exists(dstXlsLegacy)) File.Delete(dstXlsLegacy);
                if (File.Exists(dstXlsmMacro)) File.Delete(dstXlsmMacro);
                TestComCall(wb, "SaveAs", Path.GetFullPath(dstXlsLegacy), 56);
                TestComCall(wb, "SaveAs", Path.GetFullPath(dstXlsmMacro), 52);
                TestComCall(wb, "Close", false);
            }
            finally
            {
                if (cell != null) try { Marshal.FinalReleaseComObject(cell); } catch { }
                if (ws != null) try { Marshal.FinalReleaseComObject(ws); } catch { }
                if (wb != null) try { Marshal.FinalReleaseComObject(wb); } catch { }
                if (books != null) try { Marshal.FinalReleaseComObject(books); } catch { }
                if (app != null) { try { TestComCall(app, "Quit"); } catch { } try { Marshal.FinalReleaseComObject(app); } catch { } }
                try { if (File.Exists(tmpSrc)) File.Delete(tmpSrc); } catch { }
            }
        }

        private static bool VerifyExcelCellFormulaIntact(string path, int row, int col, string expectedFormula)
        {
            Type xlType = Type.GetTypeFromProgID("Excel.Application", true);
            object app = null, books = null, wb = null, ws = null, cell = null;
            try
            {
                app = Activator.CreateInstance(xlType);
                TestComSet(app, "Visible", false);
                TestComSet(app, "DisplayAlerts", false);
                books = TestComGet(app, "Workbooks");
                wb = TestComCall(books, "Open", Path.GetFullPath(path), 0, true);
                object sheets = TestComGet(wb, "Worksheets");
                ws = TestComGet(sheets, "Item", 1);
                Marshal.FinalReleaseComObject(sheets);
                cell = TestComGet(ws, "Cells", row, col);
                string f = Convert.ToString(TestComGet(cell, "Formula"));
                TestComCall(wb, "Close", false);
                return string.Equals((f ?? "").Trim(), expectedFormula, StringComparison.OrdinalIgnoreCase);
            }
            finally
            {
                if (cell != null) try { Marshal.FinalReleaseComObject(cell); } catch { }
                if (ws != null) try { Marshal.FinalReleaseComObject(ws); } catch { }
                if (wb != null) try { Marshal.FinalReleaseComObject(wb); } catch { }
                if (books != null) try { Marshal.FinalReleaseComObject(books); } catch { }
                if (app != null) { try { TestComCall(app, "Quit"); } catch { } try { Marshal.FinalReleaseComObject(app); } catch { } }
            }
        }

        private static void BuildMessyExcelWorkbookForPrintTest(string dstPath)
        {
            Type xlType = Type.GetTypeFromProgID("Excel.Application", true);
            object app = null, books = null, wb = null, sheets = null, ws1 = null, ws2 = null;
            try
            {
                app = Activator.CreateInstance(xlType);
                TestComSet(app, "Visible", false);
                TestComSet(app, "DisplayAlerts", false);
                books = TestComGet(app, "Workbooks");
                wb = TestComCall(books, "Add");
                sheets = TestComGet(wb, "Worksheets");
                ws1 = TestComGet(sheets, "Item", 1);
                TestComSet(ws1, "Name", "MainTable");

                object titleCell = TestComGet(ws1, "Cells", 2, 1);
                TestComSet(titleCell, "Value2", "Bang Khoi Luong Du An");
                Marshal.FinalReleaseComObject(titleCell);

                for (int r = 3; r <= 10; r++)
                {
                    for (int c = 1; c <= 6; c++)
                    {
                        object cell = TestComGet(ws1, "Cells", r, c);
                        TestComSet(cell, "Value2", r == 3 ? ("Col_" + c) : (c == 1 ? ("Hang_muc_" + r) : (object)(r * c * 10)));
                        object bdrs = TestComGet(cell, "Borders");
                        TestComSet(bdrs, "LineStyle", 1);
                        Marshal.FinalReleaseComObject(bdrs);
                        Marshal.FinalReleaseComObject(cell);
                    }
                }

                // Stray scratchpad notes far outside bordered table (M25, N26)
                object s1 = TestComGet(ws1, "Cells", 25, 13);
                TestComSet(s1, "Value2", 99999);
                Marshal.FinalReleaseComObject(s1);
                object s2 = TestComGet(ws1, "Cells", 26, 14);
                TestComSet(s2, "Value2", "Stray Scratchpad Note");
                Marshal.FinalReleaseComObject(s2);

                ws2 = TestComCall(sheets, "Add");
                TestComSet(ws2, "Name", "EmptySheet");

                if (File.Exists(dstPath)) File.Delete(dstPath);
                TestComCall(wb, "SaveAs", Path.GetFullPath(dstPath), 51);
                TestComCall(wb, "Close", false);
            }
            finally
            {
                if (ws2 != null) try { Marshal.FinalReleaseComObject(ws2); } catch { }
                if (ws1 != null) try { Marshal.FinalReleaseComObject(ws1); } catch { }
                if (sheets != null) try { Marshal.FinalReleaseComObject(sheets); } catch { }
                if (wb != null) try { Marshal.FinalReleaseComObject(wb); } catch { }
                if (books != null) try { Marshal.FinalReleaseComObject(books); } catch { }
                if (app != null) { try { TestComCall(app, "Quit"); } catch { } try { Marshal.FinalReleaseComObject(app); } catch { } }
            }
        }

        private static string ReadZipEntryText(string zipPath, string entryName)
        {
            if (!File.Exists(zipPath)) return "";
            using (System.IO.Compression.ZipArchive zip = System.IO.Compression.ZipFile.OpenRead(zipPath))
            {
                for (int i = 0; i < zip.Entries.Count; i++)
                {
                    if (string.Equals(zip.Entries[i].FullName.Replace('\\', '/'), entryName, StringComparison.OrdinalIgnoreCase))
                    {
                        using (Stream s = zip.Entries[i].Open())
                        using (StreamReader sr = new StreamReader(s, Encoding.UTF8))
                        {
                            return sr.ReadToEnd();
                        }
                    }
                }
            }
            return "";
        }

        private static void BuildThreeSheetExcelTestWorkbook(string dstPath)
        {
            Type xlType = Type.GetTypeFromProgID("Excel.Application", true);
            object app = null, books = null, wb = null, sheets = null;
            try
            {
                app = Activator.CreateInstance(xlType);
                TestComSet(app, "Visible", false);
                TestComSet(app, "DisplayAlerts", false);
                books = TestComGet(app, "Workbooks");
                wb = TestComCall(books, "Add");
                sheets = TestComGet(wb, "Worksheets");

                object ws1 = TestComGet(sheets, "Item", 1);
                TestComSet(ws1, "Name", "Bang_A");
                object ws2 = TestComCall(sheets, "Add", Type.Missing, ws1);
                TestComSet(ws2, "Name", "Bang_B");
                object ws3 = TestComCall(sheets, "Add", Type.Missing, ws2);
                TestComSet(ws3, "Name", "Bang_C");

                object[] arr = new object[] { ws1, ws2, ws3 };
                string[] labels = new string[] { "Sheet A Data", "Sheet B Data", "Sheet C Data" };
                for (int idx = 0; idx < 3; idx++)
                {
                    object ws = arr[idx];
                    for (int r = 1; r <= 5; r++)
                    {
                        for (int c = 1; c <= 4; c++)
                        {
                            object cell = TestComGet(ws, "Cells", r, c);
                            TestComSet(cell, "Value2", r == 1 ? labels[idx] : (object)(r * 10 + c));
                            object bdrs = TestComGet(cell, "Borders");
                            TestComSet(bdrs, "LineStyle", 1);
                            Marshal.FinalReleaseComObject(bdrs);
                            Marshal.FinalReleaseComObject(cell);
                        }
                    }
                    Marshal.FinalReleaseComObject(ws);
                }

                if (File.Exists(dstPath)) File.Delete(dstPath);
                TestComCall(wb, "SaveAs", Path.GetFullPath(dstPath), 51);
                TestComCall(wb, "Close", false);
            }
            finally
            {
                if (sheets != null) try { Marshal.FinalReleaseComObject(sheets); } catch { }
                if (wb != null) try { Marshal.FinalReleaseComObject(wb); } catch { }
                if (books != null) try { Marshal.FinalReleaseComObject(books); } catch { }
                if (app != null) { try { TestComCall(app, "Quit"); } catch { } try { Marshal.FinalReleaseComObject(app); } catch { } }
            }
        }

        private static void BuildWideRoadTableWorkbookWithFit1x1(string dstPath)
        {
            Type xlType = Type.GetTypeFromProgID("Excel.Application", true);
            object app = null, books = null, wb = null, sheets = null, ws = null, ps = null;
            try
            {
                app = Activator.CreateInstance(xlType);
                TestComSet(app, "Visible", false);
                TestComSet(app, "DisplayAlerts", false);
                books = TestComGet(app, "Workbooks");
                wb = TestComCall(books, "Add");
                sheets = TestComGet(wb, "Worksheets");
                ws = TestComGet(sheets, "Item", 1);
                TestComSet(ws, "Name", "RoadVolumes");

                for (int r = 1; r <= 33; r++)
                {
                    for (int c = 1; c <= 17; c++)
                    {
                        object cell = TestComGet(ws, "Cells", r, c);
                        TestComSet(cell, "Value2", r == 1 ? ("Header_" + c) : (object)(r * 100 + c));
                        if (r >= 3 && r <= 32)
                        {
                            object bdrs = TestComGet(cell, "Borders");
                            TestComSet(bdrs, "LineStyle", 1);
                            Marshal.FinalReleaseComObject(bdrs);
                        }
                        Marshal.FinalReleaseComObject(cell);
                    }
                }

                ps = TestComGet(ws, "PageSetup");
                TestComSet(ps, "PaperSize", 8);      // A3
                TestComSet(ps, "Orientation", 2);    // Landscape
                TestComSet(ps, "Zoom", false);
                TestComSet(ps, "FitToPagesWide", 1);
                TestComSet(ps, "FitToPagesTall", 1);

                if (File.Exists(dstPath)) File.Delete(dstPath);
                TestComCall(wb, "SaveAs", Path.GetFullPath(dstPath), 51);
                TestComCall(wb, "Close", false);
            }
            finally
            {
                if (ps != null) try { Marshal.FinalReleaseComObject(ps); } catch { }
                if (ws != null) try { Marshal.FinalReleaseComObject(ws); } catch { }
                if (sheets != null) try { Marshal.FinalReleaseComObject(sheets); } catch { }
                if (wb != null) try { Marshal.FinalReleaseComObject(wb); } catch { }
                if (books != null) try { Marshal.FinalReleaseComObject(books); } catch { }
                if (app != null) { try { TestComCall(app, "Quit"); } catch { } try { Marshal.FinalReleaseComObject(app); } catch { } }
            }
        }

        private static string BuildSampleDxf()
        {
            // Minimal valid AC1009 (R12) DXF readable by AutoCAD 2021 without APPID/OBJECTS boilerplate
            return string.Join("\r\n", new string[]
            {
                "  0", "SECTION",
                "  2", "HEADER",
                "  9", "$ACADVER",
                "  1", "AC1009",
                "  0", "ENDSEC",
                "  0", "SECTION",
                "  2", "TABLES",
                "  0", "TABLE",
                "  2", "LAYER",
                " 70", "3",
                "  0", "LAYER",
                "  2", "0",
                " 70", "0",
                " 62", "7",
                "  6", "CONTINUOUS",
                "  0", "LAYER",
                "  2", "STRUCT_TEXT",
                " 70", "0",
                " 62", "3",
                "  6", "CONTINUOUS",
                "  0", "LAYER",
                "  2", "GRID",
                " 70", "0",
                " 62", "1",
                "  6", "CONTINUOUS",
                "  0", "ENDTAB",
                "  0", "TABLE",
                "  2", "STYLE",
                " 70", "1",
                "  0", "STYLE",
                "  2", "STANDARD",
                " 70", "0",
                " 40", "0.0",
                " 41", "1.0",
                " 50", "0.0",
                " 71", "0",
                " 42", "250.0",
                "  3", "txt.shx",
                "  4", "",
                "  0", "ENDTAB",
                "  0", "ENDSEC",
                "  0", "SECTION",
                "  2", "ENTITIES",
                "  0", "TEXT",
                "  8", "STRUCT_TEXT",
                " 10", "0.0",
                " 20", "1000.0",
                " 30", "0.0",
                " 40", "250.0",
                "  1", "Concrete Beam C30 Rebar %%c12@200",
                "  7", "STANDARD",
                "  0", "TEXT",
                "  8", "GRID",
                " 10", "5000.0",
                " 20", "5000.0",
                " 30", "0.0",
                " 40", "250.0",
                "  1", "Axis Line Should Be Excluded",
                "  7", "STANDARD",
                "  0", "ENDSEC",
                "  0", "EOF"
            }) + "\r\n";
        }
    }
}
