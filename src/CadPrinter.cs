using System;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Text;
using System.Threading.Tasks;

namespace LeonardoEngineerStudio
{
    public class CadPrintOptions
    {
        public string PaperSize { get; set; }
        public string Orientation { get; set; }
        public string Quality { get; set; }
        public string ColorMode { get; set; }
        public string PlotArea { get; set; }
        public string ExcelScaleMode { get; set; }
        public int ExcelZoomPercent { get; set; }
        public double MarginTopMm { get; set; }
        public double MarginBottomMm { get; set; }
        public double MarginLeftMm { get; set; }
        public double MarginRightMm { get; set; }
        public bool CenterHorizontally { get; set; }
        public bool FitToPaper { get; set; }
        public bool CenterPlot { get; set; }
        public string OutputPdfPath { get; set; }

        public CadPrintOptions()
        {
            PaperSize = "A3";
            Orientation = "Landscape";
            Quality = "High";
            ColorMode = "Color";
            PlotArea = "Extents";
            ExcelScaleMode = "Fit1PageWide";
            ExcelZoomPercent = 100;
            MarginTopMm = 12.0;
            MarginBottomMm = 12.0;
            MarginLeftMm = 10.0;
            MarginRightMm = 10.0;
            CenterHorizontally = true;
            FitToPaper = true;
            CenterPlot = true;
            OutputPdfPath = "";
        }
    }

    public class CadPrintResult
    {
        public bool Success { get; set; }
        public string PdfPath { get; set; }
        public string Message { get; set; }
        public string ConsoleOutput { get; set; }
    }

    public static class CadPrinter
    {
        private const int ProcessTimeoutMilliseconds = 120000;
        private const int OutputDrainTimeoutMilliseconds = 5000;

        public static string ResolveMediaName(string paperSize, string orientation)
        {
            string size = (paperSize ?? "").Trim().ToUpperInvariant();
            int longEdge;
            int shortEdge;

            switch (size)
            {
                case "A0":
                    longEdge = 1189;
                    shortEdge = 841;
                    break;
                case "A1":
                    longEdge = 841;
                    shortEdge = 594;
                    break;
                case "A2":
                    longEdge = 594;
                    shortEdge = 420;
                    break;
                case "A4":
                    longEdge = 297;
                    shortEdge = 210;
                    break;
                default:
                    size = "A3";
                    longEdge = 420;
                    shortEdge = 297;
                    break;
            }

            bool portrait = ResolveOrientation(orientation) == "Portrait";
            return string.Format(
                CultureInfo.InvariantCulture,
                "ISO full bleed {0} ({1}.00 x {2}.00 MM)",
                size,
                portrait ? shortEdge : longEdge,
                portrait ? longEdge : shortEdge);
        }

        public static string ResolveCtbName(string colorMode)
        {
            switch ((colorMode ?? "").Trim().ToUpperInvariant())
            {
                case "MONOCHROME":
                    return "monochrome.ctb";
                case "GRAYSCALE":
                    return "grayscale.ctb";
                default:
                    return "acad.ctb";
            }
        }

        public static CadPrintResult PrintDwgToPdf(
            string dwgPath, CadPrintOptions opt, ConverterInfo converter, Action<string> log)
        {
            string tempDirectory = null;
            CadPrintResult result = new CadPrintResult { PdfPath = "", ConsoleOutput = "" };

            try
            {
                if (!File.Exists(dwgPath))
                {
                    result.Message = "The drawing file could not be found.";
                    return result;
                }

                string sourcePath = Path.GetFullPath(dwgPath);
                string extension = Path.GetExtension(sourcePath).ToLowerInvariant();
                if (extension != ".dwg" && extension != ".dxf")
                {
                    result.Message = "The drawing must be a DWG or DXF file.";
                    return result;
                }

                if (converter == null ||
                    !string.Equals(converter.Kind, "accore", StringComparison.OrdinalIgnoreCase) ||
                    !File.Exists(converter.ExecutablePath) ||
                    !string.Equals(Path.GetFileName(converter.ExecutablePath),
                        "accoreconsole.exe", StringComparison.OrdinalIgnoreCase))
                {
                    result.Message = "A valid AutoCAD Core Console executable is required.";
                    return result;
                }

                string executablePath = Path.GetFullPath(converter.ExecutablePath);
                opt = opt ?? new CadPrintOptions();
                string pdfPath = string.IsNullOrWhiteSpace(opt.OutputPdfPath)
                    ? Path.ChangeExtension(sourcePath, ".pdf")
                    : Path.GetFullPath(opt.OutputPdfPath);

                if (string.Equals(pdfPath, sourcePath, StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(pdfPath, executablePath, StringComparison.OrdinalIgnoreCase))
                {
                    result.Message = "The PDF destination conflicts with an input file.";
                    return result;
                }

                string outputDirectory = Path.GetDirectoryName(pdfPath);
                if (string.IsNullOrEmpty(outputDirectory) || Directory.Exists(pdfPath))
                {
                    result.Message = "The PDF destination must be a file path.";
                    return result;
                }

                tempDirectory = Path.Combine(Path.GetTempPath(), "LES_print_" + Guid.NewGuid().ToString("N"));
                Directory.CreateDirectory(tempDirectory);
                string workFile = Path.Combine(tempDirectory, "work" + extension);
                string lispPath = Path.Combine(tempDirectory, "plot.lsp");
                string scriptPath = Path.Combine(tempDirectory, "plot.scr");
                string stagedPdf = Path.Combine(tempDirectory, "plot.pdf");
                File.Copy(sourcePath, workFile);

                Directory.CreateDirectory(outputDirectory);
                if (File.Exists(pdfPath)) File.Delete(pdfPath);

                UTF8Encoding utf8WithBom = new UTF8Encoding(true);
                File.WriteAllText(lispPath, BuildPlotLisp(opt, stagedPdf), utf8WithBom);
                File.WriteAllText(scriptPath,
                    "(load " + LispString(lispPath.Replace('\\', '/')) + ")\r\n_.QUIT _N\r\n",
                    utf8WithBom);

                WriteLog(log, "Plotting " + Path.GetFileName(sourcePath) + " [" + (opt.PaperSize ?? "A3") + " " + (opt.ColorMode ?? "Color") + " " + (opt.Quality ?? "High") + "]...");

                string consoleOutput;
                int exitCode;
                bool exited = RunCoreConsole(executablePath, tempDirectory, workFile, scriptPath,
                    out consoleOutput, out exitCode);
                result.ConsoleOutput = consoleOutput;

                if (!exited)
                {
                    result.Message = "AutoCAD Core Console timed out after 120 seconds.";
                    return result;
                }

                if (!IsValidPdf(stagedPdf))
                {
                    result.Message = string.Format(
                        CultureInfo.InvariantCulture,
                        "AutoCAD Core Console did not produce a valid PDF (exit code {0}).",
                        exitCode);
                    return result;
                }

                File.Copy(stagedPdf, pdfPath, true);
                result.Success = true;
                result.PdfPath = pdfPath;
                result.Message = "PDF created successfully.";
                return result;
            }
            catch (Exception ex)
            {
                result.Message = "Unable to plot the drawing. " + ex.Message;
                return result;
            }
            finally
            {
                if (tempDirectory != null)
                {
                    try
                    {
                        Directory.Delete(tempDirectory, true);
                    }
                    catch
                    {
                    }
                }

                WriteLog(log, result.Message);
            }
        }

        private static string ResolveOrientation(string orientation)
        {
            return string.Equals((orientation ?? "").Trim(), "Portrait", StringComparison.OrdinalIgnoreCase)
                ? "Portrait"
                : "Landscape";
        }

        private static string ResolvePlotArea(string plotArea)
        {
            switch ((plotArea ?? "").Trim().ToUpperInvariant())
            {
                case "LAYOUT":
                    return "Layout";
                case "DISPLAY":
                    return "Display";
                case "LIMITS":
                    return "Limits";
                default:
                    return "Extents";
            }
        }

        private static string BuildPlotLisp(CadPrintOptions options, string stagedPdf)
        {
            StringBuilder lisp = new StringBuilder();
            lisp.AppendLine("(defun les-plot (/ layouts media orient area scale center ctb outPdf)");
            lisp.AppendLine("  (setvar \"FILEDIA\" 0)");
            lisp.AppendLine("  (setvar \"CMDDIA\" 0)");
            lisp.AppendLine("  (setvar \"BACKGROUNDPLOT\" 0)");
            lisp.AppendLine("  (if (getvar \"PDFSHX\") (setvar \"PDFSHX\" 1))");
            lisp.AppendLine("  (setq media " + LispString(ResolveMediaName(options.PaperSize, options.Orientation)));
            lisp.AppendLine("        orient " + LispString(ResolveOrientation(options.Orientation)));
            lisp.AppendLine("        area " + LispString(ResolvePlotArea(options.PlotArea)));
            lisp.AppendLine("        scale " + LispString(options.FitToPaper ? "Fit" : "1=1"));
            lisp.AppendLine("        center " + LispString(options.CenterPlot ? "Center" : "0,0"));
            lisp.AppendLine("        ctb " + LispString(ResolveCtbName(options.ColorMode)));
            lisp.AppendLine("        outPdf " + LispString(stagedPdf.Replace('\\', '/')) + ")");
            lisp.AppendLine("  (if (= area \"Layout\")");
            lisp.AppendLine("    (progn");
            lisp.AppendLine("      (setq layouts (layoutlist))");
            lisp.AppendLine("      (if layouts (setvar \"CTAB\" (car layouts)))))");
            lisp.AppendLine("  (if (= (getvar \"TILEMODE\") 1)");
            lisp.AppendLine("    (progn");
            lisp.AppendLine("      (command \"_.ZOOM\" \"_Extents\")");
            lisp.AppendLine("      (if (= area \"Layout\") (setq area \"Extents\"))");
            lisp.AppendLine("      (command \"_.-PLOT\" \"Y\" \"\" \"DWG To PDF.pc3\"");
            lisp.AppendLine("               media \"Millimeters\" orient \"No\" area scale center");
            lisp.AppendLine("               \"Yes\" ctb \"Yes\" \"As displayed\" outPdf \"No\" \"Yes\"))");
            lisp.AppendLine("    (progn");
            lisp.AppendLine("      (if (= area \"Limits\") (setq area \"Layout\"))");
            lisp.AppendLine("      (if (= area \"Layout\") (setq scale \"1=1\" center \"0,0\"))");
            lisp.AppendLine("      (command \"_.-PLOT\" \"Y\" \"\" \"DWG To PDF.pc3\"");
            lisp.AppendLine("               media \"Millimeters\" orient \"No\" area scale center");
            lisp.AppendLine("               \"Yes\" ctb \"Yes\" \"Yes\" \"No\" \"No\" outPdf \"No\" \"Yes\")))");
            lisp.AppendLine("  (princ))");
            lisp.AppendLine("(les-plot)");
            return lisp.ToString();
        }

        private static string LispString(string value)
        {
            return "\"" + value.Replace("\\", "\\\\").Replace("\"", "\\\"") + "\"";
        }

        private static bool RunCoreConsole(string executablePath, string workingDirectory,
            string workFile, string scriptPath, out string consoleOutput, out int exitCode)
        {
            ProcessStartInfo startInfo = new ProcessStartInfo
            {
                FileName = executablePath,
                Arguments = "/i \"" + workFile + "\" /s \"" + scriptPath + "\" /l en-US",
                WorkingDirectory = workingDirectory,
                UseShellExecute = false,
                CreateNoWindow = true,
                RedirectStandardOutput = true,
                RedirectStandardError = true
            };

            using (Process process = new Process { StartInfo = startInfo })
            using (MemoryStream stdout = new MemoryStream())
            using (MemoryStream stderr = new MemoryStream())
            {
                process.Start();
                using (StreamReader outputReader = process.StandardOutput)
                using (StreamReader errorReader = process.StandardError)
                {
                    Task outputTask = outputReader.BaseStream.CopyToAsync(stdout);
                    Task errorTask = errorReader.BaseStream.CopyToAsync(stderr);
                    bool exited = process.WaitForExit(ProcessTimeoutMilliseconds);

                    if (!exited)
                    {
                        try
                        {
                            process.Kill();
                        }
                        catch (InvalidOperationException)
                        {
                        }
                    }

                    Task.WaitAll(new Task[] { outputTask, errorTask }, OutputDrainTimeoutMilliseconds);

                    string output = outputTask.Status == TaskStatus.RanToCompletion
                        ? DecodeConsoleOutput(stdout)
                        : "";
                    string errors = errorTask.Status == TaskStatus.RanToCompletion
                        ? DecodeConsoleOutput(stderr)
                        : "";

                    consoleOutput = output;
                    if (errors.Length > 0)
                    {
                        consoleOutput = output.Length == 0
                            ? errors
                            : output.TrimEnd('\r', '\n') + Environment.NewLine + errors;
                    }

                    exitCode = exited ? process.ExitCode : -1;
                    return exited;
                }
            }
        }

        private static string DecodeConsoleOutput(MemoryStream stream)
        {
            Encoding encoding = Encoding.Default;
            if (stream.Length >= 4)
            {
                byte[] buffer = stream.GetBuffer();
                if (buffer[1] == 0 && buffer[3] == 0)
                {
                    encoding = Encoding.Unicode;
                }
                else if (buffer[0] == 0 && buffer[2] == 0)
                {
                    encoding = Encoding.BigEndianUnicode;
                }
            }

            stream.Position = 0;
            using (StreamReader reader = new StreamReader(stream, encoding, true, 1024, true))
            {
                return reader.ReadToEnd();
            }
        }

        private static bool IsValidPdf(string path)
        {
            if (!File.Exists(path))
            {
                return false;
            }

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

        private static void WriteLog(Action<string> log, string message)
        {
            if (log == null || string.IsNullOrEmpty(message))
            {
                return;
            }

            try
            {
                log(message);
            }
            catch
            {
            }
        }
    }
}
