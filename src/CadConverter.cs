using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Text;

namespace LeonardoEngineerStudio
{
    public class ConverterInfo
    {
        public string Kind { get; set; } // "accore", "oda", "none"
        public string ExecutablePath { get; set; }
        public string DisplayName { get; set; }
    }

    public static class CadConverter
    {
        public static ConverterInfo DetectConverter(string preferredMode, string customPath)
        {
            if (!string.IsNullOrWhiteSpace(customPath) && File.Exists(customPath))
            {
                string lower = customPath.ToLowerInvariant();
                if (lower.Contains("accoreconsole"))
                {
                    return new ConverterInfo { Kind = "accore", ExecutablePath = customPath, DisplayName = "AutoCAD Core Console (Custom)" };
                }
                if (lower.Contains("odafileconverter"))
                {
                    return new ConverterInfo { Kind = "oda", ExecutablePath = customPath, DisplayName = "ODA File Converter (Custom)" };
                }
            }

            ConverterInfo accore = FindAutoCadCoreConsole();
            ConverterInfo oda = FindOdaConverter();

            if (string.Equals(preferredMode, "oda", StringComparison.OrdinalIgnoreCase) && oda != null)
            {
                return oda;
            }
            if (string.Equals(preferredMode, "accore", StringComparison.OrdinalIgnoreCase) && accore != null)
            {
                return accore;
            }

            if (accore != null) return accore;
            if (oda != null) return oda;

            return new ConverterInfo
            {
                Kind = "none",
                ExecutablePath = "",
                DisplayName = "Not found (DXF-only mode; install AutoCAD or ODA)"
            };
        }

        private static ConverterInfo FindAutoCadCoreConsole()
        {
            try
            {
                string autodeskDir = @"C:\Program Files\Autodesk";
                if (!Directory.Exists(autodeskDir)) return null;
                string[] dirs = Directory.GetDirectories(autodeskDir, "AutoCAD*");
                Array.Sort(dirs, StringComparer.OrdinalIgnoreCase);
                for (int i = dirs.Length - 1; i >= 0; i--)
                {
                    string exe = Path.Combine(dirs[i], "accoreconsole.exe");
                    if (File.Exists(exe))
                    {
                        string folderName = Path.GetFileName(dirs[i]);
                        return new ConverterInfo
                        {
                            Kind = "accore",
                            ExecutablePath = exe,
                            DisplayName = folderName + " Core Console"
                        };
                    }
                }
            }
            catch
            {
            }
            return null;
        }

        private static ConverterInfo FindOdaConverter()
        {
            string[] roots = new string[] { @"C:\Program Files\ODA", @"C:\Program Files (x86)\ODA" };
            for (int r = 0; r < roots.Length; r++)
            {
                try
                {
                    if (!Directory.Exists(roots[r])) continue;
                    string[] exes = Directory.GetFiles(roots[r], "ODAFileConverter.exe", SearchOption.AllDirectories);
                    if (exes.Length > 0)
                    {
                        return new ConverterInfo
                        {
                            Kind = "oda",
                            ExecutablePath = exes[0],
                            DisplayName = "ODA File Converter"
                        };
                    }
                }
                catch
                {
                }
            }
            return null;
        }

        public static bool ConvertDwgToDxf(string dwgPath, string outDxfPath, ConverterInfo converter, Action<string> log)
        {
            if (converter == null || converter.Kind == "none")
            {
                if (log != null) log("No DWG converter found.");
                return false;
            }
            if (converter.Kind == "accore")
            {
                return RunAcCoreConvert(dwgPath, outDxfPath, true, converter.ExecutablePath, log);
            }
            return RunOdaConvert(dwgPath, outDxfPath, "DXF", converter.ExecutablePath, log);
        }

        public static bool ConvertDxfToDwg(string dxfPath, string outDwgPath, ConverterInfo converter, Action<string> log)
        {
            if (converter == null || converter.Kind == "none")
            {
                if (log != null) log("No DWG converter found.");
                return false;
            }
            if (converter.Kind == "accore")
            {
                return RunAcCoreConvert(dxfPath, outDwgPath, false, converter.ExecutablePath, log);
            }
            return RunOdaConvert(dxfPath, outDwgPath, "DWG", converter.ExecutablePath, log);
        }

        private static bool RunAcCoreConvert(string sourcePath, string targetPath, bool toDxf, string accorePath, Action<string> log)
        {
            string workDir = Path.Combine(Path.GetTempPath(), "LES_conv_" + Guid.NewGuid().ToString("N").Substring(0, 10));
            Directory.CreateDirectory(workDir);
            try
            {
                string srcExt = Path.GetExtension(sourcePath);
                string dstExt = toDxf ? ".dxf" : ".dwg";
                string safeIn = Path.Combine(workDir, "input" + srcExt);
                string safeOut = Path.Combine(workDir, "output" + dstExt);
                string scriptPath = Path.Combine(workDir, "convert.scr");

                File.Copy(sourcePath, safeIn, true);
                if (File.Exists(safeOut)) File.Delete(safeOut);

                string lispOut = safeOut.Replace("\\", "/");
                StringBuilder scr = new StringBuilder();
                scr.AppendLine("FILEDIA 0");
                scr.AppendLine("CMDDIA 0");
                if (toDxf)
                {
                    scr.AppendLine(string.Format("(command \"_.DXFOUT\" \"{0}\" \"V\" \"2018\" \"16\")", lispOut));
                }
                else
                {
                    scr.AppendLine(string.Format("(command \"_.SAVEAS\" \"2018\" \"{0}\")", lispOut));
                }
                scr.AppendLine("_.QUIT _Y");

                // Write ANSI/UTF-8 without BOM so AutoCAD script parser never chokes on BOM
                File.WriteAllText(scriptPath, scr.ToString(), new UTF8Encoding(false));

                ProcessStartInfo psi = new ProcessStartInfo();
                psi.FileName = accorePath;
                psi.Arguments = string.Format("/i \"{0}\" /s \"{1}\" /l en-US", safeIn, scriptPath);
                psi.UseShellExecute = false;
                psi.CreateNoWindow = true;
                psi.RedirectStandardOutput = true;
                psi.RedirectStandardError = true;
                psi.WorkingDirectory = workDir;

                using (Process proc = Process.Start(psi))
                {
                    StringBuilder stdout = new StringBuilder();
                    StringBuilder stderr = new StringBuilder();
                    proc.OutputDataReceived += delegate(object s, DataReceivedEventArgs e)
                    {
                        if (e.Data != null) stdout.AppendLine(e.Data);
                    };
                    proc.ErrorDataReceived += delegate(object s, DataReceivedEventArgs e)
                    {
                        if (e.Data != null) stderr.AppendLine(e.Data);
                    };
                    proc.BeginOutputReadLine();
                    proc.BeginErrorReadLine();

                    if (!proc.WaitForExit(90000))
                    {
                        try { proc.Kill(); } catch { }
                        if (log != null) log("accoreconsole timeout converting " + Path.GetFileName(sourcePath));
                        return false;
                    }
                    proc.WaitForExit();

                    if (!File.Exists(safeOut) || new FileInfo(safeOut).Length == 0)
                    {
                        if (log != null)
                        {
                            string tail = stdout.ToString();
                            if (tail.Length > 500) tail = tail.Substring(tail.Length - 500);
                            log("accoreconsole failed for " + Path.GetFileName(sourcePath) + ": " + tail.Replace("\r", " ").Replace("\n", " | "));
                        }
                        return false;
                    }

                    string outParent = Path.GetDirectoryName(targetPath);
                    if (!string.IsNullOrEmpty(outParent) && !Directory.Exists(outParent))
                    {
                        Directory.CreateDirectory(outParent);
                    }
                    File.Copy(safeOut, targetPath, true);
                    return true;
                }
            }
            catch (Exception ex)
            {
                if (log != null) log("Converter error: " + ex.Message);
                return false;
            }
            finally
            {
                try { Directory.Delete(workDir, true); } catch { }
            }
        }

        private static bool RunOdaConvert(string sourcePath, string targetPath, string targetFormat, string odaPath, Action<string> log)
        {
            string workDir = Path.Combine(Path.GetTempPath(), "LES_oda_" + Guid.NewGuid().ToString("N").Substring(0, 10));
            string inDir = Path.Combine(workDir, "in");
            string outDir = Path.Combine(workDir, "out");
            Directory.CreateDirectory(inDir);
            Directory.CreateDirectory(outDir);
            try
            {
                string srcName = "doc" + Path.GetExtension(sourcePath);
                string safeIn = Path.Combine(inDir, srcName);
                string expectedOut = Path.Combine(outDir, "doc." + targetFormat.ToLowerInvariant());
                File.Copy(sourcePath, safeIn, true);

                ProcessStartInfo psi = new ProcessStartInfo();
                psi.FileName = odaPath;
                // ODA syntax: <inDir> <outDir> <version> <type> <recurse:0> <audit:1> [filter]
                psi.Arguments = string.Format("\"{0}\" \"{1}\" ACAD2018 {2} 0 1 \"{3}\"", inDir, outDir, targetFormat, srcName);
                psi.UseShellExecute = false;
                psi.CreateNoWindow = true;

                using (Process proc = Process.Start(psi))
                {
                    if (!proc.WaitForExit(90000))
                    {
                        try { proc.Kill(); } catch { }
                        if (log != null) log("ODA File Converter timeout.");
                        return false;
                    }
                }

                if (!File.Exists(expectedOut) || new FileInfo(expectedOut).Length == 0)
                {
                    if (log != null) log("ODA File Converter produced no output for " + Path.GetFileName(sourcePath));
                    return false;
                }

                string outParent = Path.GetDirectoryName(targetPath);
                if (!string.IsNullOrEmpty(outParent) && !Directory.Exists(outParent))
                {
                    Directory.CreateDirectory(outParent);
                }
                File.Copy(expectedOut, targetPath, true);
                return true;
            }
            catch (Exception ex)
            {
                if (log != null) log("ODA error: " + ex.Message);
                return false;
            }
            finally
            {
                try { Directory.Delete(workDir, true); } catch { }
            }
        }

        public static bool PatchDwgDirectlyWithAcCore(
            string sourceDwgPath,
            string outDwgPath,
            List<DirectDwgPatchItem> patches,
            StudioSettings settings,
            ConverterInfo converter,
            Action<string> log)
        {
            if (converter == null || converter.Kind != "accore" || string.IsNullOrEmpty(converter.ExecutablePath))
            {
                return false;
            }

            string workDir = Path.Combine(Path.GetTempPath(), "LES_patch_" + Guid.NewGuid().ToString("N").Substring(0, 10));
            Directory.CreateDirectory(workDir);
            try
            {
                string safeIn = Path.Combine(workDir, "input.dwg");
                string safeOut = Path.Combine(workDir, "output.dwg");
                string lspPath = Path.Combine(workDir, "patch.lsp");
                string scrPath = Path.Combine(workDir, "run.scr");

                File.Copy(sourceDwgPath, safeIn, true);
                if (File.Exists(safeOut)) File.Delete(safeOut);

                string lispContent = BuildDirectPatchLisp(patches, settings);
                // UTF-8 WITH BOM so AutoCAD 2021 parses Vietnamese UTF-8 strings natively
                File.WriteAllText(lspPath, lispContent, new UTF8Encoding(true));

                StringBuilder scr = new StringBuilder();
                scr.AppendLine("FILEDIA 0");
                scr.AppendLine("CMDDIA 0");
                scr.AppendLine("SECURELOAD 0");
                scr.AppendLine(string.Format("(load \"{0}\")", lspPath.Replace("\\", "/")));
                scr.AppendLine(string.Format("(command \"_.SAVEAS\" \"2018\" \"{0}\")", safeOut.Replace("\\", "/")));
                scr.AppendLine("_.QUIT _Y");
                File.WriteAllText(scrPath, scr.ToString(), new UTF8Encoding(false));

                ProcessStartInfo psi = new ProcessStartInfo();
                psi.FileName = converter.ExecutablePath;
                psi.Arguments = string.Format("/i \"{0}\" /s \"{1}\" /l en-US", safeIn, scrPath);
                psi.UseShellExecute = false;
                psi.CreateNoWindow = true;
                psi.RedirectStandardOutput = true;
                psi.RedirectStandardError = true;
                psi.WorkingDirectory = workDir;

                using (Process proc = Process.Start(psi))
                {
                    StringBuilder stdout = new StringBuilder();
                    proc.OutputDataReceived += delegate(object s, DataReceivedEventArgs e)
                    {
                        if (e.Data != null) stdout.AppendLine(e.Data);
                    };
                    proc.ErrorDataReceived += delegate(object s, DataReceivedEventArgs e) { };
                    proc.BeginOutputReadLine();
                    proc.BeginErrorReadLine();

                    if (!proc.WaitForExit(180000))
                    {
                        try { proc.Kill(); } catch { }
                        if (log != null) log("accoreconsole timeout patching " + Path.GetFileName(sourceDwgPath));
                        return false;
                    }
                    proc.WaitForExit();

                    if (!File.Exists(safeOut) || new FileInfo(safeOut).Length == 0)
                    {
                        if (log != null)
                        {
                            string tail = stdout.ToString();
                            if (tail.Length > 500) tail = tail.Substring(tail.Length - 500);
                            log("accoreconsole direct DWG patch failed: " + tail.Replace("\r", " ").Replace("\n", " | "));
                        }
                        return false;
                    }

                    string outParent = Path.GetDirectoryName(outDwgPath);
                    if (!string.IsNullOrEmpty(outParent) && !Directory.Exists(outParent))
                    {
                        Directory.CreateDirectory(outParent);
                    }
                    File.Copy(safeOut, outDwgPath, true);
                    return true;
                }
            }
            catch (Exception ex)
            {
                if (log != null) log("Direct DWG patch error: " + ex.Message);
                return false;
            }
            finally
            {
                try { Directory.Delete(workDir, true); } catch { }
            }
        }

        private static string BuildDirectPatchLisp(List<DirectDwgPatchItem> patches, StudioSettings settings)
        {
            StringBuilder sb = new StringBuilder();
            sb.AppendLine("(vl-load-com)");
            sb.AppendLine("(defun les-is-safe-font (fn / up base)");
            sb.AppendLine("  (if (or (null fn) (= fn \"\")) nil");
            sb.AppendLine("    (progn");
            sb.AppendLine("      (setq up (strcase fn))");
            sb.AppendLine("      (if (or (wcmatch up \"*.TTF\") (wcmatch up \"*.TTC\") (wcmatch up \"*.OTF\"))");
            sb.AppendLine("        (setq base (vl-filename-base up))");
            sb.AppendLine("        (setq base up)");
            sb.AppendLine("      )");
            sb.AppendLine("      (if (or (wcmatch base \"*.SHX\") (wcmatch base \".VN*\") (wcmatch base \"VNI*\"))");
            sb.AppendLine("        nil");
            sb.AppendLine("        (member base '(\"ARIAL\" \"ARIAL NARROW\" \"ARIAL UNICODE MS\" \"TAHOMA\" \"TIMES NEW ROMAN\" \"SEGOE UI\" \"CALIBRI\" \"CAMBRIA\" \"VERDANA\" \"CONSOLAS\" \"COURIER NEW\" \"NOTO SANS\" \"ROBOTO\" \"GEORGIA\" \"TREBUCHET MS\"))");
            sb.AppendLine("      )");
            sb.AppendLine("    )");
            sb.AppendLine("  )");
            sb.AppendLine(")");

            sb.AppendLine("(defun les-fix-styles (/ st nm flg ename ed f3 xd acadList fam fflags charset checkName cleanFlags newXd)");
            sb.AppendLine("  (regapp \"ACAD\")");
            sb.AppendLine("  (setq st (tblnext \"STYLE\" T))");
            sb.AppendLine("  (while st");
            sb.AppendLine("    (setq nm (cdr (assoc 2 st)))");
            sb.AppendLine("    (setq flg (cdr (assoc 70 st)))");
            sb.AppendLine("    (if (and nm (/= nm \"\") (= (logand (if flg flg 0) 1) 0))");
            sb.AppendLine("      (progn");
            sb.AppendLine("        (setq ename (tblobjname \"STYLE\" nm))");
            sb.AppendLine("        (if ename");
            sb.AppendLine("          (progn");
            sb.AppendLine("            (setq ed (entget ename '(\"ACAD\")))");
            sb.AppendLine("            (setq f3 (cdr (assoc 3 ed)))");
            sb.AppendLine("            (setq fam nil fflags 34)");
            sb.AppendLine("            (setq xd (assoc -3 ed))");
            sb.AppendLine("            (if xd");
            sb.AppendLine("              (progn");
            sb.AppendLine("                (setq acadList (cdr (assoc \"ACAD\" (cdr xd))))");
            sb.AppendLine("                (foreach pair acadList");
            sb.AppendLine("                  (if (= (car pair) 1000) (setq fam (cdr pair)))");
            sb.AppendLine("                  (if (= (car pair) 1071) (setq fflags (cdr pair)))");
            sb.AppendLine("                )");
            sb.AppendLine("              )");
            sb.AppendLine("            )");
            sb.AppendLine("            (setq charset (logand (lsh (logand fflags 65535) -8) 255))");
            sb.AppendLine("            (setq checkName (if (and fam (/= fam \"\")) fam f3))");
            sb.AppendLine("            (if (not (and (= charset 0) (les-is-safe-font checkName)))");
            sb.AppendLine("              (progn");
            sb.AppendLine("                (if (assoc 3 ed) (setq ed (subst (cons 3 \"arial.ttf\") (assoc 3 ed) ed)) (setq ed (append ed (list (cons 3 \"arial.ttf\")))))");
            sb.AppendLine("                (if (assoc 4 ed) (setq ed (subst (cons 4 \"\") (assoc 4 ed) ed)) (setq ed (append ed (list (cons 4 \"\")))))");
            sb.AppendLine("                (setq cleanFlags (logior (logand fflags 50331648) 34))");
            sb.AppendLine("                (setq newXd (list -3 (list \"ACAD\" (cons 1000 \"Arial\") (cons 1071 cleanFlags))))");
            sb.AppendLine("                (if (assoc -3 ed) (setq ed (subst newXd (assoc -3 ed) ed)) (setq ed (append ed (list newXd))))");
            sb.AppendLine("                (vl-catch-all-apply 'entmod (list ed))");
            sb.AppendLine("              )");
            sb.AppendLine("            )");
            sb.AppendLine("          )");
            sb.AppendLine("        )");
            sb.AppendLine("      )");
            sb.AppendLine("    )");
            sb.AppendLine("    (setq st (tblnext \"STYLE\"))");
            sb.AppendLine("  )");
            sb.AppendLine(")");

            sb.AppendLine("(defun les-ensure-layer ()");
            sb.AppendLine("  (if (not (tblsearch \"LAYER\" \"LES_TRANSLATION\"))");
            sb.AppendLine("    (vl-catch-all-apply 'entmake (list '((0 . \"LAYER\") (100 . \"AcDbSymbolTableRecord\") (100 . \"AcDbLayerTableRecord\") (2 . \"LES_TRANSLATION\") (70 . 0) (62 . 4) (6 . \"Continuous\"))))");
            sb.AppendLine("  )");
            sb.AppendLine(")");

            sb.AppendLine("(defun les-strip-clone-meta (ed / out skipBraces code val)");
            sb.AppendLine("  (setq out nil skipBraces nil)");
            sb.AppendLine("  (foreach p ed");
            sb.AppendLine("    (setq code (car p) val (cdr p))");
            sb.AppendLine("    (cond");
            sb.AppendLine("      ((and (= code 102) (= val \"}\")) (setq skipBraces nil))");
            sb.AppendLine("      (skipBraces nil)");
            sb.AppendLine("      ((and (= code 102) (wcmatch val \"{*\")) (setq skipBraces T))");
            sb.AppendLine("      ((member code '(-1 5 330 360)) nil)");
            sb.AppendLine("      (T (setq out (append out (list p))))");
            sb.AppendLine("    )");
            sb.AppendLine("  )");
            sb.AppendLine("  out");
            sb.AppendLine(")");

            sb.AppendLine("(defun les-offset-pt (pt dy)");
            sb.AppendLine("  (if (= (length pt) 3) (list (car pt) (- (cadr pt) dy) (caddr pt)) (list (car pt) (- (cadr pt) dy)))");
            sb.AppendLine(")");

            sb.AppendLine("(defun les-replace-mtext-chunks (ed chunks / out inserted len idx)");
            sb.AppendLine("  (setq out nil inserted nil len (length chunks))");
            sb.AppendLine("  (foreach p ed");
            sb.AppendLine("    (cond");
            sb.AppendLine("      ((or (= (car p) 3) (= (car p) 1))");
            sb.AppendLine("        (if (not inserted)");
            sb.AppendLine("          (progn");
            sb.AppendLine("            (setq idx 0)");
            sb.AppendLine("            (foreach c chunks");
            sb.AppendLine("              (if (< idx (- len 1))");
            sb.AppendLine("                (setq out (append out (list (cons 3 c))))");
            sb.AppendLine("                (setq out (append out (list (cons 1 c))))");
            sb.AppendLine("              )");
            sb.AppendLine("              (setq idx (1+ idx))");
            sb.AppendLine("            )");
            sb.AppendLine("            (setq inserted T)");
            sb.AppendLine("          )");
            sb.AppendLine("        )");
            sb.AppendLine("      )");
            sb.AppendLine("      (T (setq out (append out (list p))))");
            sb.AppendLine("    )");
            sb.AppendLine("  )");
            sb.AppendLine("  out");
            sb.AppendLine(")");

            sb.AppendLine("(defun les-apply-width (ed scaleRatio / cur41 new41)");
            sb.AppendLine("  (if (< scaleRatio 0.999)");
            sb.AppendLine("    (progn");
            sb.AppendLine("      (setq cur41 (cdr (assoc 41 ed)))");
            sb.AppendLine("      (setq new41 (* (if (and cur41 (> cur41 0.0)) cur41 1.0) scaleRatio))");
            sb.AppendLine("      (if (assoc 41 ed) (subst (cons 41 new41) (assoc 41 ed) ed) (append ed (list (cons 41 new41))))");
            sb.AppendLine("    )");
            sb.AppendLine("    ed");
            sb.AppendLine("  )");
            sb.AppendLine(")");

            sb.AppendLine("(defun les-patch-single (h txt scaleRatio mode isEnt / en ed etype clone h40 dy p10 p11)");
            sb.AppendLine("  (setq en (handent h))");
            sb.AppendLine("  (if en");
            sb.AppendLine("    (progn");
            sb.AppendLine("      (setq ed (entget en))");
            sb.AppendLine("      (setq etype (cdr (assoc 0 ed)))");
            sb.AppendLine("      (if (and (= mode \"bilingual_layer\") isEnt (= etype \"TEXT\"))");
            sb.AppendLine("        (progn");
            sb.AppendLine("          (setq clone (les-strip-clone-meta ed))");
            sb.AppendLine("          (setq h40 (cdr (assoc 40 clone)))");
            sb.AppendLine("          (setq dy (if (and h40 (> h40 0.0)) (* h40 1.5) 300.0))");
            sb.AppendLine("          (if (assoc 8 clone) (setq clone (subst (cons 8 \"LES_TRANSLATION\") (assoc 8 clone) clone)))");
            sb.AppendLine("          (setq p10 (cdr (assoc 10 clone)))");
            sb.AppendLine("          (if p10 (setq clone (subst (cons 10 (les-offset-pt p10 dy)) (assoc 10 clone) clone)))");
            sb.AppendLine("          (setq p11 (cdr (assoc 11 clone)))");
            sb.AppendLine("          (if p11 (setq clone (subst (cons 11 (les-offset-pt p11 dy)) (assoc 11 clone) clone)))");
            sb.AppendLine("          (if (assoc 1 clone) (setq clone (subst (cons 1 txt) (assoc 1 clone) clone)))");
            sb.AppendLine("          (setq clone (les-apply-width clone scaleRatio))");
            sb.AppendLine("          (vl-catch-all-apply 'entmake (list clone))");
            sb.AppendLine("        )");
            sb.AppendLine("        (progn");
            sb.AppendLine("          (if (or (= etype \"MULTILEADER\") (= etype \"MLEADER\"))");
            sb.AppendLine("            (if (assoc 304 ed) (setq ed (subst (cons 304 txt) (assoc 304 ed) ed)))");
            sb.AppendLine("            (progn");
            sb.AppendLine("              (if (assoc 1 ed) (setq ed (subst (cons 1 txt) (assoc 1 ed) ed)))");
            sb.AppendLine("              (if (or (= etype \"TEXT\") (= etype \"ATTRIB\") (= etype \"ATTDEF\")) (setq ed (les-apply-width ed scaleRatio)))");
            sb.AppendLine("            )");
            sb.AppendLine("          )");
            sb.AppendLine("          (vl-catch-all-apply 'entmod (list ed))");
            sb.AppendLine("          (if (= etype \"ATTRIB\") (vl-catch-all-apply 'entupd (list en)))");
            sb.AppendLine("        )");
            sb.AppendLine("      )");
            sb.AppendLine("    )");
            sb.AppendLine("  )");
            sb.AppendLine(")");

            sb.AppendLine("(defun les-patch-mtext (h chunks mode isEnt / en ed etype clone h40 dy p10)");
            sb.AppendLine("  (setq en (handent h))");
            sb.AppendLine("  (if en");
            sb.AppendLine("    (progn");
            sb.AppendLine("      (setq ed (entget en))");
            sb.AppendLine("      (setq etype (cdr (assoc 0 ed)))");
            sb.AppendLine("      (if (and (= mode \"bilingual_layer\") isEnt (= etype \"MTEXT\"))");
            sb.AppendLine("        (progn");
            sb.AppendLine("          (setq clone (les-strip-clone-meta ed))");
            sb.AppendLine("          (setq h40 (cdr (assoc 40 clone)))");
            sb.AppendLine("          (setq dy (if (and h40 (> h40 0.0)) (* h40 1.5) 300.0))");
            sb.AppendLine("          (if (assoc 8 clone) (setq clone (subst (cons 8 \"LES_TRANSLATION\") (assoc 8 clone) clone)))");
            sb.AppendLine("          (setq p10 (cdr (assoc 10 clone)))");
            sb.AppendLine("          (if p10 (setq clone (subst (cons 10 (les-offset-pt p10 dy)) (assoc 10 clone) clone)))");
            sb.AppendLine("          (setq clone (les-replace-mtext-chunks clone chunks))");
            sb.AppendLine("          (vl-catch-all-apply 'entmake (list clone))");
            sb.AppendLine("        )");
            sb.AppendLine("        (progn");
            sb.AppendLine("          (setq ed (les-replace-mtext-chunks ed chunks))");
            sb.AppendLine("          (vl-catch-all-apply 'entmod (list ed))");
            sb.AppendLine("        )");
            sb.AppendLine("      )");
            sb.AppendLine("    )");
            sb.AppendLine("  )");
            sb.AppendLine(")");

            if (settings != null && settings.FixUnicodeFont)
            {
                sb.AppendLine("(les-fix-styles)");
            }
            if (settings != null && string.Equals(settings.OutputMode, "bilingual_layer", StringComparison.OrdinalIgnoreCase))
            {
                sb.AppendLine("(les-ensure-layer)");
            }

            if (patches != null)
            {
                string mode = (settings != null && !string.IsNullOrEmpty(settings.OutputMode)) ? settings.OutputMode.ToLowerInvariant() : "replace";
                bool autoScale = settings != null && settings.AutoScaleWidth;
                bool isBilingualLayer = mode == "bilingual_layer";
                bool isBilingualInline = mode == "bilingual_inline";

                for (int i = 0; i < patches.Count; i++)
                {
                    DirectDwgPatchItem item = patches[i];
                    if (string.IsNullOrWhiteSpace(item.Handle) || string.IsNullOrWhiteSpace(item.TranslatedText)) continue;

                    string entType = (item.EntityType ?? "").Trim().ToUpperInvariant();
                    bool isEnt = string.Equals(item.Section, "ENTITIES", StringComparison.OrdinalIgnoreCase);
                    bool canClone = isBilingualLayer && isEnt && (entType == "TEXT" || entType == "MTEXT");

                    string sanitized = DxfEngine.SanitizeTranslatedDxfText(item.TranslatedText, entType, settings);
                    string orig = item.OriginalText ?? "";
                    string finalText = sanitized;
                    if (isBilingualInline || (isBilingualLayer && !canClone))
                    {
                        string sep = (entType == "MTEXT" || entType == "MULTILEADER" || entType == "MLEADER") ? "\\P" : " / ";
                        finalText = orig + sep + sanitized;
                    }

                    double scaleRatio = 1.0;
                    if (item.WidthFactorOverride > 0.10 && item.WidthFactorOverride < 0.99)
                    {
                        scaleRatio = item.WidthFactorOverride;
                    }
                    else if (autoScale && (entType == "TEXT" || entType == "ATTRIB" || entType == "ATTDEF"))
                    {
                        int origLen = Math.Max(1, orig.Length);
                        int newLen = finalText.Length;
                        if (newLen > origLen * 1.3)
                        {
                            scaleRatio = Math.Max(0.65, Math.Min(0.88, (double)origLen * 1.2 / (double)newLen));
                        }
                    }

                    string isEntFlag = isEnt ? "T" : "nil";
                    if (entType == "MTEXT")
                    {
                        if (scaleRatio < 0.97 && finalText.IndexOf("\\W", StringComparison.OrdinalIgnoreCase) < 0)
                        {
                            finalText = "{\\W" + scaleRatio.ToString("0.00", CultureInfo.InvariantCulture) + ";" + finalText + "}";
                        }
                        List<string> chunks = DxfEngine.SplitUtf8ByMaxBytes(finalText, 220);
                        StringBuilder listExpr = new StringBuilder("(list");
                        for (int c = 0; c < chunks.Count; c++)
                        {
                            listExpr.Append(" \"");
                            listExpr.Append(EscapeLispString(chunks[c]));
                            listExpr.Append("\"");
                        }
                        listExpr.Append(")");
                        sb.AppendLine(string.Format("(les-patch-mtext \"{0}\" {1} \"{2}\" {3})",
                            EscapeLispString(item.Handle), listExpr.ToString(), EscapeLispString(mode), isEntFlag));
                    }
                    else
                    {
                        List<string> trunc = DxfEngine.SplitUtf8ByMaxBytes(finalText, 240);
                        string singleVal = trunc.Count > 0 ? trunc[0] : "";
                        sb.AppendLine(string.Format("(les-patch-single \"{0}\" \"{1}\" {2} \"{3}\" {4})",
                            EscapeLispString(item.Handle),
                            EscapeLispString(singleVal),
                            scaleRatio.ToString("0.###", CultureInfo.InvariantCulture),
                            EscapeLispString(mode),
                            isEntFlag));
                    }
                }
            }

            return sb.ToString();
        }

        private static string EscapeLispString(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            return s
                .Replace("\\", "\\\\")
                .Replace("\"", "\\\"")
                .Replace("\r\n", "\\\\P")
                .Replace("\n", "\\\\P")
                .Replace("\r", "");
        }
    }
}
