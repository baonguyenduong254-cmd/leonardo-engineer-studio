using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Text;

namespace LeonardoEngineerStudio
{
    public class ExcelSheetInspectData
    {
        public int SheetIndex { get; set; }
        public string SheetName { get; set; }
        public bool IsEmpty { get; set; }
        public bool Included { get; set; }
        public int UsedFirstRow { get; set; }
        public int UsedFirstCol { get; set; }
        public int UsedLastRow { get; set; }
        public int UsedLastCol { get; set; }
        public int DisplayRows { get; set; }
        public int DisplayCols { get; set; }
        public int AutoFirstRow { get; set; }
        public int AutoFirstCol { get; set; }
        public int AutoLastRow { get; set; }
        public int AutoLastCol { get; set; }
        public int PrintFirstRow { get; set; }
        public int PrintFirstCol { get; set; }
        public int PrintLastRow { get; set; }
        public int PrintLastCol { get; set; }
        public double[] ColWidthsPt { get; set; }
        public double[] RowHeightsPt { get; set; }
        public List<string[]> Cells { get; set; }
        public List<int[]> BorderMask { get; set; }
        public List<int> ExistingHBreaks { get; set; }
        public List<int> ExistingVBreaks { get; set; }
        public bool HasLesHeaderBanner { get; set; }
        public string NativePaperSize { get; set; }
        public string NativeOrientation { get; set; }
        public int NativeZoom { get; set; }
        public int NativeFitWide { get; set; }
        public int NativeFitTall { get; set; }
        public double NativeMarginTopMm { get; set; }
        public double NativeMarginBottomMm { get; set; }
        public double NativeMarginLeftMm { get; set; }
        public double NativeMarginRightMm { get; set; }

        public ExcelSheetInspectData()
        {
            SheetName = "";
            NativePaperSize = "";
            NativeOrientation = "";
            ColWidthsPt = new double[0];
            RowHeightsPt = new double[0];
            Cells = new List<string[]>();
            BorderMask = new List<int[]>();
            ExistingHBreaks = new List<int>();
            ExistingVBreaks = new List<int>();
        }
    }

    public class ExcelWorkbookInspectResult
    {
        public string FilePath { get; set; }
        public string FileName { get; set; }
        public bool Success { get; set; }
        public string Error { get; set; }
        public List<ExcelSheetInspectData> Sheets { get; set; }

        public ExcelWorkbookInspectResult()
        {
            FilePath = "";
            FileName = "";
            Error = "";
            Sheets = new List<ExcelSheetInspectData>();
        }
    }

    public class ExcelSheetPrintPlan
    {
        public int SheetIndex { get; set; }
        public string SheetName { get; set; }
        public bool Included { get; set; }
        public int FirstRow { get; set; }
        public int FirstCol { get; set; }
        public int LastRow { get; set; }
        public int LastCol { get; set; }
        public List<int> HBreaks { get; set; }
        public List<int> VBreaks { get; set; }
        public int RepeatTitleRows { get; set; }
        public string PaperSize { get; set; }
        public string Orientation { get; set; }
        public string ScaleMode { get; set; }
        public int FitWide { get; set; }
        public int FitTall { get; set; }
        public int ZoomPercent { get; set; }

        public ExcelSheetPrintPlan()
        {
            SheetName = "";
            PaperSize = "";
            Orientation = "";
            ScaleMode = "";
            Included = true;
            HBreaks = new List<int>();
            VBreaks = new List<int>();
        }
    }

    public class ExcelWorkbookPrintPlan
    {
        public string FilePath { get; set; }
        public List<ExcelSheetPrintPlan> Sheets { get; set; }

        public ExcelWorkbookPrintPlan()
        {
            FilePath = "";
            Sheets = new List<ExcelSheetPrintPlan>();
        }
    }

    public static class ExcelPrintStudioEngine
    {
        private const int MaxDisplayRows = 120;
        private const int MaxDisplayCols = 36;
        private const int XlShiftDown = -4121;
        private const int XlLineStyleNone = -4142;
        private const int XlAlignLeft = -4131;
        private const int XlAlignCenter = -4108;
        private const int XlAlignRight = -4152;
        private const double PointsPerMm = 2.83464567;
        private const string BannerNameConst = "_LES_HDR_BANNER";
        private const string LogoShapeName = "LES_HEADER_LOGO";

        public static ExcelWorkbookInspectResult InspectExcelForPrintCom(string excelPath)
        {
            ExcelWorkbookInspectResult result = new ExcelWorkbookInspectResult
            {
                FilePath = excelPath ?? "",
                FileName = string.IsNullOrEmpty(excelPath) ? "" : Path.GetFileName(excelPath)
            };
            if (string.IsNullOrWhiteSpace(excelPath) || !File.Exists(excelPath))
            {
                result.Error = "Excel file not found.";
                return result;
            }

            OfficeComEngine.RunInSta(delegate
            {
                try
                {
                    InspectExcelCore(excelPath, result);
                    result.Success = true;
                }
                catch (Exception ex)
                {
                    result.Success = false;
                    result.Error = ex.Message;
                }
            });
            return result;
        }

        private static void InspectExcelCore(string excelPath, ExcelWorkbookInspectResult result)
        {
            Type xlType = Type.GetTypeFromProgID("Excel.Application", true);
            object app = null;
            object books = null;
            object wb = null;
            uint ownedPid = 0;

            try
            {
                app = Activator.CreateInstance(xlType);
                ownedPid = OfficeComEngine.TryGetHwndPid(app);
                OfficeComEngine.ComSet(app, "Visible", false);
                OfficeComEngine.ComSet(app, "DisplayAlerts", false);
                try { OfficeComEngine.ComSet(app, "AutomationSecurity", 3); } catch { }

                books = OfficeComEngine.ComGet(app, "Workbooks");
                wb = OfficeComEngine.ComCall(books, "Open", Path.GetFullPath(excelPath), 0, true);
                object sheets = OfficeComEngine.ComGet(wb, "Worksheets");
                int cnt = Convert.ToInt32(OfficeComEngine.ComGet(sheets, "Count"));

                for (int s = 1; s <= cnt; s++)
                {
                    object ws = OfficeComEngine.ComGet(sheets, "Item", s);
                    try
                    {
                        ExcelSheetInspectData data = InspectSingleWorksheet(ws, s);
                        result.Sheets.Add(data);
                    }
                    finally
                    {
                        OfficeComEngine.ReleaseCom(ws);
                    }
                }
                OfficeComEngine.ReleaseCom(sheets);
            }
            finally
            {
                OfficeComEngine.CloseExcelQuietly(app, books, wb, ownedPid);
            }
        }

        private static ExcelSheetInspectData InspectSingleWorksheet(object ws, int sheetIndex)
        {
            ExcelSheetInspectData d = new ExcelSheetInspectData();
            d.SheetIndex = sheetIndex;
            d.SheetName = Convert.ToString(OfficeComEngine.ComGet(ws, "Name")) ?? ("Sheet" + sheetIndex);

            int visibleState = -1;
            try { visibleState = Convert.ToInt32(OfficeComEngine.ComGet(ws, "Visible")); } catch { }
            bool wsVisible = (visibleState == -1);

            object ur = null;
            object urRows = null;
            object urCols = null;
            try
            {
                ur = OfficeComEngine.ComGet(ws, "UsedRange");
                urRows = OfficeComEngine.ComGet(ur, "Rows");
                urCols = OfficeComEngine.ComGet(ur, "Columns");
                int uFirstR = Convert.ToInt32(OfficeComEngine.ComGet(ur, "Row"));
                int uFirstC = Convert.ToInt32(OfficeComEngine.ComGet(ur, "Column"));
                int rCount = Math.Max(1, Convert.ToInt32(OfficeComEngine.ComGet(urRows, "Count")));
                int cCount = Math.Max(1, Convert.ToInt32(OfficeComEngine.ComGet(urCols, "Count")));

                d.UsedFirstRow = uFirstR;
                d.UsedFirstCol = uFirstC;
                d.UsedLastRow = uFirstR + rCount - 1;
                d.UsedLastCol = uFirstC + cCount - 1;

                object rawVal = OfficeComEngine.ComGet(ur, "Value2");
                int nonEmptyCount;
                string[,] valGrid = NormalizeValue2Grid(rawVal, rCount, cCount, out nonEmptyCount);

                if (nonEmptyCount == 0 || !wsVisible)
                {
                    d.IsEmpty = (nonEmptyCount == 0);
                    d.Included = false;
                    d.DisplayRows = 0;
                    d.DisplayCols = 0;
                    return d;
                }

                d.IsEmpty = false;
                d.Included = true;

                int dispRows = Math.Min(rCount, MaxDisplayRows);
                int dispCols = Math.Min(cCount, MaxDisplayCols);
                d.DisplayRows = dispRows;
                d.DisplayCols = dispCols;

                double[] colWidths = new double[dispCols];
                for (int c = 0; c < dispCols; c++)
                {
                    colWidths[c] = ReadColumnWidthPt(ws, uFirstC + c);
                }
                d.ColWidthsPt = colWidths;

                double[] rowHeights = new double[dispRows];
                for (int r = 0; r < dispRows; r++)
                {
                    rowHeights[r] = ReadRowHeightPt(ws, uFirstR + r);
                }
                d.RowHeightsPt = rowHeights;

                int[,] bMask = ReadBorderMasksFast(ws, uFirstR, uFirstC, dispRows, dispCols);

                for (int r = 0; r < dispRows; r++)
                {
                    string[] rowTxt = new string[dispCols];
                    int[] rowBdr = new int[dispCols];
                    for (int c = 0; c < dispCols; c++)
                    {
                        string v = valGrid[r, c] ?? "";
                        if (v.Length > 48) v = v.Substring(0, 46) + "..";
                        rowTxt[c] = v;
                        rowBdr[c] = bMask[r, c];
                    }
                    d.Cells.Add(rowTxt);
                    d.BorderMask.Add(rowBdr);
                }

                int ar1, ac1, ar2, ac2;
                DetectMainTableBounds(valGrid, bMask, uFirstR, uFirstC, rCount, cCount, dispRows, dispCols,
                    out ar1, out ac1, out ar2, out ac2);
                d.AutoFirstRow = ar1;
                d.AutoFirstCol = ac1;
                d.AutoLastRow = ar2;
                d.AutoLastCol = ac2;

                int pr1 = ar1, pc1 = ac1, pr2 = ar2, pc2 = ac2;
                object ps = null;
                try
                {
                    ps = OfficeComEngine.ComGet(ws, "PageSetup");
                    string pa = Convert.ToString(OfficeComEngine.ComGet(ps, "PrintArea")) ?? "";
                    int tr1, tc1, tr2, tc2;
                    if (TryParseA1Range(pa, out tr1, out tc1, out tr2, out tc2))
                    {
                        pr1 = tr1; pc1 = tc1; pr2 = tr2; pc2 = tc2;
                    }

                    try
                    {
                        int pSz = Convert.ToInt32(OfficeComEngine.ComGet(ps, "PaperSize"));
                        if (pSz == 8) d.NativePaperSize = "A3";
                        else if (pSz == 9) d.NativePaperSize = "A4";
                    }
                    catch { }
                    try
                    {
                        int ori = Convert.ToInt32(OfficeComEngine.ComGet(ps, "Orientation"));
                        d.NativeOrientation = (ori == 1) ? "Portrait" : "Landscape";
                    }
                    catch { }
                    d.NativeZoom = ReadPageSetupIntOrFalseZero(ps, "Zoom", 100);
                    d.NativeFitWide = ReadPageSetupIntOrFalseZero(ps, "FitToPagesWide", 0);
                    d.NativeFitTall = ReadPageSetupIntOrFalseZero(ps, "FitToPagesTall", 0);
                    try { d.NativeMarginTopMm = Math.Round(Convert.ToDouble(OfficeComEngine.ComGet(ps, "TopMargin")) / PointsPerMm, 1); } catch { }
                    try { d.NativeMarginBottomMm = Math.Round(Convert.ToDouble(OfficeComEngine.ComGet(ps, "BottomMargin")) / PointsPerMm, 1); } catch { }
                    try { d.NativeMarginLeftMm = Math.Round(Convert.ToDouble(OfficeComEngine.ComGet(ps, "LeftMargin")) / PointsPerMm, 1); } catch { }
                    try { d.NativeMarginRightMm = Math.Round(Convert.ToDouble(OfficeComEngine.ComGet(ps, "RightMargin")) / PointsPerMm, 1); } catch { }
                }
                catch { }
                finally
                {
                    OfficeComEngine.ReleaseCom(ps);
                }

                d.PrintFirstRow = pr1;
                d.PrintFirstCol = pc1;
                d.PrintLastRow = pr2;
                d.PrintLastCol = pc2;

                int existingBannerRow;
                d.HasLesHeaderBanner = TryGetLesBannerRow(ws, out existingBannerRow);
                ReadPageBreaks(ws, d.ExistingHBreaks, d.ExistingVBreaks);
            }
            finally
            {
                OfficeComEngine.ReleaseCom(urCols);
                OfficeComEngine.ReleaseCom(urRows);
                OfficeComEngine.ReleaseCom(ur);
            }
            return d;
        }

        private static string[,] NormalizeValue2Grid(object rawVal, int rCount, int cCount, out int nonEmptyCount)
        {
            string[,] grid = new string[rCount, cCount];
            nonEmptyCount = 0;

            if (rawVal == null) return grid;

            if (rawVal is Array)
            {
                Array arr = (Array)rawVal;
                int lb0 = arr.GetLowerBound(0);
                int ub0 = arr.GetUpperBound(0);
                int lb1 = arr.GetLowerBound(1);
                int ub1 = arr.GetUpperBound(1);
                int maxR = Math.Min(rCount, ub0 - lb0 + 1);
                int maxC = Math.Min(cCount, ub1 - lb1 + 1);

                for (int r = 0; r < maxR; r++)
                {
                    for (int c = 0; c < maxC; c++)
                    {
                        object v = arr.GetValue(lb0 + r, lb1 + c);
                        if (v != null && !(v is DBNull))
                        {
                            string s = Convert.ToString(v, CultureInfo.InvariantCulture);
                            if (!string.IsNullOrWhiteSpace(s))
                            {
                                grid[r, c] = s.Replace("\r", " ").Replace("\n", " ").Trim();
                                nonEmptyCount++;
                            }
                        }
                    }
                }
            }
            else
            {
                string s = Convert.ToString(rawVal, CultureInfo.InvariantCulture);
                if (!string.IsNullOrWhiteSpace(s))
                {
                    grid[0, 0] = s.Replace("\r", " ").Replace("\n", " ").Trim();
                    nonEmptyCount = 1;
                }
            }

            return grid;
        }

        private static int ReadPageSetupIntOrFalseZero(object ps, string propName, int defaultOnError)
        {
            try
            {
                object v = OfficeComEngine.ComGet(ps, propName);
                if (v == null || v is DBNull) return defaultOnError;
                if (v is bool) return ((bool)v) ? 1 : 0;
                return Convert.ToInt32(v, CultureInfo.InvariantCulture);
            }
            catch
            {
                return defaultOnError;
            }
        }

        private static double ReadColumnWidthPt(object ws, int colIndex)
        {
            object cols = null;
            object col = null;
            try
            {
                cols = OfficeComEngine.ComGet(ws, "Columns");
                col = OfficeComEngine.ComGet(cols, "Item", colIndex);
                double w = Convert.ToDouble(OfficeComEngine.ComGet(col, "Width"));
                return w >= 0.0 ? w : 48.0;
            }
            catch { return 48.0; }
            finally
            {
                OfficeComEngine.ReleaseCom(col);
                OfficeComEngine.ReleaseCom(cols);
            }
        }

        private static double ReadRowHeightPt(object ws, int rowIndex)
        {
            object rows = null;
            object row = null;
            try
            {
                rows = OfficeComEngine.ComGet(ws, "Rows");
                row = OfficeComEngine.ComGet(rows, "Item", rowIndex);
                double h = Convert.ToDouble(OfficeComEngine.ComGet(row, "RowHeight"));
                return h >= 0.0 ? h : 15.0;
            }
            catch { return 15.0; }
            finally
            {
                OfficeComEngine.ReleaseCom(row);
                OfficeComEngine.ReleaseCom(rows);
            }
        }

        private static bool RangeHasAnyBorder(object rng)
        {
            object bdrs = null;
            try
            {
                bdrs = OfficeComEngine.ComGet(rng, "Borders");
                object ls = OfficeComEngine.ComGet(bdrs, "LineStyle");
                if (ls == null || ls is DBNull) return true; // Mixed edges => some border present
                return Convert.ToInt32(ls) != XlLineStyleNone;
            }
            catch
            {
                return false;
            }
            finally
            {
                OfficeComEngine.ReleaseCom(bdrs);
            }
        }

        private static int ReadCellBorderMask(object ws, int row, int col)
        {
            object cell = null;
            object bdrs = null;
            try
            {
                cell = OfficeComEngine.ComGet(ws, "Cells", row, col);
                bdrs = OfficeComEngine.ComGet(cell, "Borders");
                object ls = OfficeComEngine.ComGet(bdrs, "LineStyle");
                if (ls != null && !(ls is DBNull))
                {
                    int style = Convert.ToInt32(ls);
                    return style == XlLineStyleNone ? 0 : 15; // All 4 edges identical
                }

                // Mixed edges: query Left(7), Top(8), Right(10), Bottom(9)
                int mask = 0;
                int[] edgeIds = new int[] { 7, 8, 10, 9 };
                int[] bits = new int[] { 1, 2, 4, 8 };
                for (int e = 0; e < 4; e++)
                {
                    object edge = null;
                    try
                    {
                        edge = OfficeComEngine.ComGet(bdrs, "Item", edgeIds[e]);
                        object els = OfficeComEngine.ComGet(edge, "LineStyle");
                        if (els != null && !(els is DBNull) && Convert.ToInt32(els) != XlLineStyleNone)
                        {
                            mask |= bits[e];
                        }
                    }
                    catch { }
                    finally { OfficeComEngine.ReleaseCom(edge); }
                }
                return mask;
            }
            catch
            {
                return 0;
            }
            finally
            {
                OfficeComEngine.ReleaseCom(bdrs);
                OfficeComEngine.ReleaseCom(cell);
            }
        }

        private static int[,] ReadBorderMasksFast(object ws, int uFirstR, int uFirstC, int dispRows, int dispCols)
        {
            int[,] masks = new int[dispRows, dispCols];
            Stopwatch sw = Stopwatch.StartNew();

            bool[] rowHasBorder = new bool[dispRows];
            for (int r = 0; r < dispRows; r++)
            {
                object c1 = null, c2 = null, rowRng = null;
                try
                {
                    c1 = OfficeComEngine.ComGet(ws, "Cells", uFirstR + r, uFirstC);
                    c2 = OfficeComEngine.ComGet(ws, "Cells", uFirstR + r, uFirstC + dispCols - 1);
                    rowRng = OfficeComEngine.ComGet(ws, "Range", c1, c2);
                    rowHasBorder[r] = RangeHasAnyBorder(rowRng);
                }
                catch { rowHasBorder[r] = true; }
                finally
                {
                    OfficeComEngine.ReleaseCom(rowRng);
                    OfficeComEngine.ReleaseCom(c2);
                    OfficeComEngine.ReleaseCom(c1);
                }
            }

            bool[] colHasBorder = new bool[dispCols];
            for (int c = 0; c < dispCols; c++)
            {
                object c1 = null, c2 = null, colRng = null;
                try
                {
                    c1 = OfficeComEngine.ComGet(ws, "Cells", uFirstR, uFirstC + c);
                    c2 = OfficeComEngine.ComGet(ws, "Cells", uFirstR + dispRows - 1, uFirstC + c);
                    colRng = OfficeComEngine.ComGet(ws, "Range", c1, c2);
                    colHasBorder[c] = RangeHasAnyBorder(colRng);
                }
                catch { colHasBorder[c] = true; }
                finally
                {
                    OfficeComEngine.ReleaseCom(colRng);
                    OfficeComEngine.ReleaseCom(c2);
                    OfficeComEngine.ReleaseCom(c1);
                }
            }

            for (int r = 0; r < dispRows; r++)
            {
                if (!rowHasBorder[r]) continue;
                for (int c = 0; c < dispCols; c++)
                {
                    if (!colHasBorder[c]) continue;
                    if (sw.ElapsedMilliseconds > 2800)
                    {
                        masks[r, c] = 15;
                        continue;
                    }
                    masks[r, c] = ReadCellBorderMask(ws, uFirstR + r, uFirstC + c);
                }
            }
            return masks;
        }

        private static void DetectMainTableBounds(
            string[,] valGrid,
            int[,] bMask,
            int uFirstR,
            int uFirstC,
            int fullRows,
            int fullCols,
            int dispRows,
            int dispCols,
            out int outFirstRow,
            out int outFirstCol,
            out int outLastRow,
            out int outLastCol)
        {
            outFirstRow = uFirstR;
            outFirstCol = uFirstC;
            outLastRow = uFirstR + fullRows - 1;
            outLastCol = uFirstC + fullCols - 1;

            // 1. Find connected components of bordered cells inside display window
            bool[,] visited = new bool[dispRows, dispCols];
            int bestScore = -1;
            int bestR1 = 0, bestC1 = 0, bestR2 = -1, bestC2 = -1;
            int[] dr = new int[] { -1, 1, 0, 0 };
            int[] dc = new int[] { 0, 0, -1, 1 };

            for (int r = 0; r < dispRows; r++)
            {
                for (int c = 0; c < dispCols; c++)
                {
                    if (visited[r, c] || bMask[r, c] == 0) continue;

                    Queue<int> qr = new Queue<int>();
                    Queue<int> qc = new Queue<int>();
                    qr.Enqueue(r);
                    qc.Enqueue(c);
                    visited[r, c] = true;

                    int minR = r, maxR = r, minC = c, maxC = c;
                    int cellCnt = 0, nonEmptyCnt = 0;

                    while (qr.Count > 0)
                    {
                        int cr = qr.Dequeue();
                        int cc = qc.Dequeue();
                        cellCnt++;
                        if (!string.IsNullOrEmpty(valGrid[cr, cc])) nonEmptyCnt++;
                        if (cr < minR) minR = cr;
                        if (cr > maxR) maxR = cr;
                        if (cc < minC) minC = cc;
                        if (cc > maxC) maxC = cc;

                        for (int k = 0; k < 4; k++)
                        {
                            int nr = cr + dr[k];
                            int nc = cc + dc[k];
                            if (nr >= 0 && nr < dispRows && nc >= 0 && nc < dispCols &&
                                !visited[nr, nc] && bMask[nr, nc] != 0)
                            {
                                visited[nr, nc] = true;
                                qr.Enqueue(nr);
                                qc.Enqueue(nc);
                            }
                        }
                    }

                    int score = cellCnt * 3 + nonEmptyCnt * 2;
                    if (cellCnt >= 4 && score > bestScore)
                    {
                        bestScore = score;
                        bestR1 = minR; bestC1 = minC;
                        bestR2 = maxR; bestC2 = maxC;
                    }
                }
            }

            if (bestScore >= 4)
            {
                // Expand upward up to 3 contiguous rows within table columns for Table Title / Subtitle
                int gapUp = 0;
                for (int r = bestR1 - 1; r >= 0 && r >= bestR1 - 3; r--)
                {
                    if (RowHasTextInColSpan(valGrid, r, Math.Max(0, bestC1), Math.Min(dispCols - 1, bestC2)))
                    {
                        bestR1 = r;
                        gapUp = 0;
                    }
                    else
                    {
                        gapUp++;
                        if (gapUp >= 2) break;
                    }
                }

                // Expand downward up to 4 rows within table columns for Total / Signatory lines, and extend if sheet > dispRows
                if (bestR2 >= dispRows - 2 && fullRows > dispRows)
                {
                    for (int r = dispRows; r < fullRows; r++)
                    {
                        if (RowHasTextInColSpan(valGrid, r, Math.Max(0, bestC1), Math.Min(fullCols - 1, bestC2)))
                        {
                            bestR2 = r;
                        }
                    }
                }
                else
                {
                    int gapDown = 0;
                    for (int r = bestR2 + 1; r < fullRows && r <= bestR2 + 4; r++)
                    {
                        if (RowHasTextInColSpan(valGrid, r, Math.Max(0, bestC1), Math.Min(fullCols - 1, bestC2)))
                        {
                            bestR2 = r;
                            gapDown = 0;
                        }
                        else
                        {
                            gapDown++;
                            if (gapDown >= 2) break;
                        }
                    }
                }

                outFirstRow = uFirstR + bestR1;
                outFirstCol = uFirstC + bestC1;
                outLastRow = uFirstR + bestR2;
                outLastCol = uFirstC + bestC2;
                return;
            }

            // 2. Fallback when no bordered table exists: find densest non-empty block and trim stray outliers
            int[] rowCounts = new int[fullRows];
            int[] colCounts = new int[fullCols];
            for (int r = 0; r < fullRows; r++)
            {
                for (int c = 0; c < fullCols; c++)
                {
                    if (!string.IsNullOrEmpty(valGrid[r, c]))
                    {
                        rowCounts[r]++;
                        colCounts[c]++;
                    }
                }
            }

            int rStart = 0, rEnd = fullRows - 1;
            while (rStart < rEnd && rowCounts[rStart] == 0) rStart++;
            while (rEnd > rStart && rowCounts[rEnd] == 0) rEnd--;

            // Trim trailing isolated single-cell scratchpad rows separated by >=2 empty rows
            while (rEnd > rStart + 2 && rowCounts[rEnd] <= 1 && rowCounts[rEnd - 1] == 0 && rowCounts[rEnd - 2] == 0)
            {
                rEnd--;
                while (rEnd > rStart && rowCounts[rEnd] == 0) rEnd--;
            }

            int cStart = 0, cEnd = fullCols - 1;
            while (cStart < cEnd && colCounts[cStart] == 0) cStart++;
            while (cEnd > cStart && colCounts[cEnd] == 0) cEnd--;
            while (cEnd > cStart + 2 && colCounts[cEnd] <= 1 && colCounts[cEnd - 1] == 0 && colCounts[cEnd - 2] == 0)
            {
                cEnd--;
                while (cEnd > cStart && colCounts[cEnd] == 0) cEnd--;
            }

            outFirstRow = uFirstR + rStart;
            outFirstCol = uFirstC + cStart;
            outLastRow = uFirstR + rEnd;
            outLastCol = uFirstC + cEnd;
        }

        private static bool RowHasTextInColSpan(string[,] valGrid, int r, int c1, int c2)
        {
            for (int c = c1; c <= c2; c++)
            {
                if (!string.IsNullOrEmpty(valGrid[r, c])) return true;
            }
            return false;
        }

        private static void ReadPageBreaks(object ws, List<int> hBreaks, List<int> vBreaks)
        {
            object hb = null, vb = null;
            try
            {
                hb = OfficeComEngine.ComGet(ws, "HPageBreaks");
                int hc = Convert.ToInt32(OfficeComEngine.ComGet(hb, "Count"));
                for (int i = 1; i <= hc; i++)
                {
                    object brk = null, loc = null;
                    try
                    {
                        brk = OfficeComEngine.ComGet(hb, "Item", i);
                        int bType = -4105;
                        try { bType = Convert.ToInt32(OfficeComEngine.ComGet(brk, "Type")); } catch { }
                        if (bType != -4135) continue; // Only import manual breaks (xlPageBreakManual)
                        loc = OfficeComEngine.ComGet(brk, "Location");
                        int row = Convert.ToInt32(OfficeComEngine.ComGet(loc, "Row"));
                        if (row > 1 && !hBreaks.Contains(row)) hBreaks.Add(row);
                    }
                    catch { }
                    finally { OfficeComEngine.ReleaseCom(loc); OfficeComEngine.ReleaseCom(brk); }
                }
            }
            catch { }
            finally { OfficeComEngine.ReleaseCom(hb); }

            try
            {
                vb = OfficeComEngine.ComGet(ws, "VPageBreaks");
                int vc = Convert.ToInt32(OfficeComEngine.ComGet(vb, "Count"));
                for (int i = 1; i <= vc; i++)
                {
                    object brk = null, loc = null;
                    try
                    {
                        brk = OfficeComEngine.ComGet(vb, "Item", i);
                        int bType = -4105;
                        try { bType = Convert.ToInt32(OfficeComEngine.ComGet(brk, "Type")); } catch { }
                        if (bType != -4135) continue; // Only import manual breaks (xlPageBreakManual)
                        loc = OfficeComEngine.ComGet(brk, "Location");
                        int col = Convert.ToInt32(OfficeComEngine.ComGet(loc, "Column"));
                        if (col > 1 && !vBreaks.Contains(col)) vBreaks.Add(col);
                    }
                    catch { }
                    finally { OfficeComEngine.ReleaseCom(loc); OfficeComEngine.ReleaseCom(brk); }
                }
            }
            catch { }
            finally { OfficeComEngine.ReleaseCom(vb); }
        }

        private static bool TryGetLesBannerRow(object ws, out int bannerRow)
        {
            bannerRow = 0;
            object names = null;
            try
            {
                names = OfficeComEngine.ComGet(ws, "Names");
                int nCnt = Convert.ToInt32(OfficeComEngine.ComGet(names, "Count"));
                for (int i = 1; i <= nCnt; i++)
                {
                    object nm = null, refRng = null;
                    try
                    {
                        nm = OfficeComEngine.ComCall(names, "Item", i);
                        string nmStr = Convert.ToString(OfficeComEngine.ComGet(nm, "Name")) ?? "";
                        if (nmStr.EndsWith(BannerNameConst, StringComparison.OrdinalIgnoreCase))
                        {
                            refRng = OfficeComEngine.ComGet(nm, "RefersToRange");
                            bannerRow = Convert.ToInt32(OfficeComEngine.ComGet(refRng, "Row"));
                            return bannerRow >= 1;
                        }
                    }
                    catch { }
                    finally
                    {
                        OfficeComEngine.ReleaseCom(refRng);
                        OfficeComEngine.ReleaseCom(nm);
                    }
                }
            }
            catch { }
            finally { OfficeComEngine.ReleaseCom(names); }
            return false;
        }

        public static bool TryParseA1Range(string a1, out int r1, out int c1, out int r2, out int c2)
        {
            r1 = c1 = r2 = c2 = 0;
            if (string.IsNullOrWhiteSpace(a1)) return false;
            string part = a1.Split(',')[0].Trim();
            int bang = part.LastIndexOf('!');
            if (bang >= 0) part = part.Substring(bang + 1);
            string[] ends = part.Split(':');
            if (ends.Length == 1)
            {
                if (!TryParseSingleCellRef(ends[0], out r1, out c1)) return false;
                r2 = r1; c2 = c1;
                return true;
            }
            if (ends.Length == 2)
            {
                if (!TryParseSingleCellRef(ends[0], out r1, out c1)) return false;
                if (!TryParseSingleCellRef(ends[1], out r2, out c2)) return false;
                if (r2 < r1) { int t = r1; r1 = r2; r2 = t; }
                if (c2 < c1) { int t = c1; c1 = c2; c2 = t; }
                return true;
            }
            return false;
        }

        private static bool TryParseSingleCellRef(string cellRef, out int row, out int col)
        {
            row = 0; col = 0;
            if (string.IsNullOrWhiteSpace(cellRef)) return false;
            string s = cellRef.Replace("$", "").Trim().ToUpperInvariant();
            int i = 0;
            while (i < s.Length && s[i] >= 'A' && s[i] <= 'Z')
            {
                col = col * 26 + (s[i] - 'A' + 1);
                i++;
            }
            if (col <= 0 || i >= s.Length) return false;
            return int.TryParse(s.Substring(i), out row) && row > 0;
        }

        public static string ToColLetters(int col)
        {
            if (col < 1) col = 1;
            StringBuilder sb = new StringBuilder();
            while (col > 0)
            {
                col--;
                sb.Insert(0, (char)('A' + (col % 26)));
                col /= 26;
            }
            return sb.ToString();
        }

        public static string ToA1Range(int r1, int c1, int r2, int c2)
        {
            return "$" + ToColLetters(c1) + "$" + r1.ToString(CultureInfo.InvariantCulture) +
                   ":$" + ToColLetters(c2) + "$" + r2.ToString(CultureInfo.InvariantCulture);
        }

        // =========================================================================
        // TABLE-ANCHORED HEADER BANNER (TableTop Mode)
        // =========================================================================

        public static void ApplyTableAnchoredHeaderAutoOnSheet(object ws, OfficeHeaderConfig cfg, string fileBase, string logoPng)
        {
            object ur = null, urRows = null, urCols = null;
            int r1 = 1, c1 = 1, r2 = 1, c2 = 1;
            bool okBounds = false;
            try
            {
                ur = OfficeComEngine.ComGet(ws, "UsedRange");
                urRows = OfficeComEngine.ComGet(ur, "Rows");
                urCols = OfficeComEngine.ComGet(ur, "Columns");
                int uFirstR = Convert.ToInt32(OfficeComEngine.ComGet(ur, "Row"));
                int uFirstC = Convert.ToInt32(OfficeComEngine.ComGet(ur, "Column"));
                int rc = Math.Max(1, Convert.ToInt32(OfficeComEngine.ComGet(urRows, "Count")));
                int cc = Math.Max(1, Convert.ToInt32(OfficeComEngine.ComGet(urCols, "Count")));
                int nonEmpty;
                string[,] valGrid = NormalizeValue2Grid(OfficeComEngine.ComGet(ur, "Value2"), rc, cc, out nonEmpty);
                if (nonEmpty > 0)
                {
                    int dispR = Math.Min(rc, MaxDisplayRows);
                    int dispC = Math.Min(cc, MaxDisplayCols);
                    int[,] masks = ReadBorderMasksFast(ws, uFirstR, uFirstC, dispR, dispC);
                    DetectMainTableBounds(valGrid, masks, uFirstR, uFirstC, rc, cc, dispR, dispC, out r1, out c1, out r2, out c2);
                    okBounds = true;
                }
            }
            catch { }
            finally
            {
                OfficeComEngine.ReleaseCom(urCols);
                OfficeComEngine.ReleaseCom(urRows);
                OfficeComEngine.ReleaseCom(ur);
            }

            if (!okBounds) return;
            int outR1, outR2;
            bool insertedNew;
            ApplyTableAnchoredHeaderCom(ws, r1, c1, r2, c2, cfg, fileBase, logoPng, out outR1, out outR2, out insertedNew);
        }

        public static void ApplyTableAnchoredHeaderCom(
            object ws,
            int firstRow,
            int firstCol,
            int lastRow,
            int lastCol,
            OfficeHeaderConfig cfg,
            string fileBase,
            string logoPng,
            out int outFirstRow,
            out int outLastRow,
            out bool insertedNewRow)
        {
            if (firstRow < 1) firstRow = 1;
            if (firstCol < 1) firstCol = 1;
            if (lastRow < firstRow) lastRow = firstRow;
            if (lastCol < firstCol) lastCol = firstCol;

            int existingBannerRow;
            bool hasExisting = TryGetLesBannerRow(ws, out existingBannerRow);
            int bannerRow;
            if (hasExisting && existingBannerRow >= firstRow - 1 && existingBannerRow <= firstRow + 1)
            {
                bannerRow = existingBannerRow;
                insertedNewRow = false;
                outFirstRow = Math.Min(firstRow, bannerRow);
                outLastRow = lastRow;
            }
            else
            {
                object rows = null, insRow = null;
                try
                {
                    rows = OfficeComEngine.ComGet(ws, "Rows");
                    insRow = OfficeComEngine.ComGet(rows, "Item", firstRow);
                    OfficeComEngine.ComCall(insRow, "Insert", XlShiftDown);
                }
                finally
                {
                    OfficeComEngine.ReleaseCom(insRow);
                    OfficeComEngine.ReleaseCom(rows);
                }
                bannerRow = firstRow;
                insertedNewRow = true;
                outFirstRow = firstRow;
                outLastRow = lastRow + 1;
            }

            bool hasLogo = !string.IsNullOrEmpty(logoPng) && File.Exists(logoPng);
            int mm = cfg != null && cfg.LogoHeightMm >= 4 && cfg.LogoHeightMm <= 50 ? cfg.LogoHeightMm : 14;
            double logoH = hasLogo ? (mm * PointsPerMm) : 0.0;
            int fontSize = cfg != null && cfg.FontSize > 4 && cfg.FontSize < 72 ? cfg.FontSize : 9;

            // Get sheet name for {SHEET} placeholder
            string sheetName = "";
            try { sheetName = Convert.ToString(OfficeComEngine.ComGet(ws, "Name")) ?? ""; } catch { }

            // Determine wrap and maxChars settings
            bool allowWrap = cfg != null && cfg.AllowWrap;
            int maxCharsPerLine = (cfg != null && cfg.MaxCharsPerLine > 8) ? cfg.MaxCharsPerLine : 36;

            // Determine layout mode: 4Slot (default) or 3Slot
            bool is4Slot = cfg == null || string.IsNullOrWhiteSpace(cfg.LayoutMode) || string.Equals(cfg.LayoutMode, "4Slot", StringComparison.OrdinalIgnoreCase);

            // Prepare text for all zones with line counting
            int companyLines = 1, docCodeLines = 1, subCodeLines = 1;
            int leftLines = 1, centerLines = 1, rightLines = 1;
            string companyTxt = "", docCodeTxt = "", subCodeTxt = "";
            string leftTxt = "", centerTxt = "", rightTxt = "";

            if (is4Slot)
            {
                companyTxt = ExpandAndWrapBannerText(cfg != null ? cfg.CompanyName : "", fileBase, sheetName, maxCharsPerLine, allowWrap, out companyLines);
                docCodeTxt = ExpandAndWrapBannerText(cfg != null ? cfg.DocCode : "", fileBase, sheetName, maxCharsPerLine, allowWrap, out docCodeLines);
                subCodeTxt = ExpandAndWrapBannerText(cfg != null ? cfg.SubCode : "", fileBase, sheetName, maxCharsPerLine, allowWrap, out subCodeLines);
            }
            else
            {
                leftTxt = ExpandAndWrapBannerText(cfg != null ? cfg.LeftText : "", fileBase, sheetName, maxCharsPerLine, allowWrap, out leftLines);
                centerTxt = ExpandAndWrapBannerText(cfg != null ? cfg.CenterText : "", fileBase, sheetName, maxCharsPerLine, allowWrap, out centerLines);
                rightTxt = ExpandAndWrapBannerText(cfg != null ? cfg.RightText : "", fileBase, sheetName, maxCharsPerLine, allowWrap, out rightLines);
            }

            // Compute maxLines across zones
            int maxLines = 1;
            if (is4Slot)
            {
                maxLines = Math.Max(companyLines, Math.Max(docCodeLines, subCodeLines));
            }
            else
            {
                maxLines = Math.Max(leftLines, Math.Max(centerLines, rightLines));
            }

            // Dynamically set row height
            double rowH = Math.Max(28.0, Math.Min(140.0, Math.Max(logoH + 10.0, maxLines * (fontSize * 1.48) + 14.0)));

            object rowsColl = null, bRowObj = null, cStart = null, cEnd = null, fullBanRng = null;
            try
            {
                rowsColl = OfficeComEngine.ComGet(ws, "Rows");
                bRowObj = OfficeComEngine.ComGet(rowsColl, "Item", bannerRow);
                try { OfficeComEngine.ComSet(bRowObj, "RowHeight", rowH); } catch { }

                cStart = OfficeComEngine.ComGet(ws, "Cells", bannerRow, firstCol);
                cEnd = OfficeComEngine.ComGet(ws, "Cells", bannerRow, lastCol);
                fullBanRng = OfficeComEngine.ComGet(ws, "Range", cStart, cEnd);
                try { OfficeComEngine.ComCall(fullBanRng, "UnMerge"); } catch { }
                try { OfficeComEngine.ComSet(fullBanRng, "Value2", ""); } catch { }
                try { object inter = OfficeComEngine.ComGet(fullBanRng, "Interior"); OfficeComEngine.ComSet(inter, "ColorIndex", XlLineStyleNone); OfficeComEngine.ReleaseCom(inter); } catch { }
                try { object bdrAll = OfficeComEngine.ComGet(fullBanRng, "Borders"); OfficeComEngine.ComSet(bdrAll, "LineStyle", XlLineStyleNone); OfficeComEngine.ReleaseCom(bdrAll); } catch { }
            }
            finally
            {
                OfficeComEngine.ReleaseCom(fullBanRng);
                OfficeComEngine.ReleaseCom(cEnd);
                OfficeComEngine.ReleaseCom(cStart);
                OfficeComEngine.ReleaseCom(bRowObj);
                OfficeComEngine.ReleaseCom(rowsColl);
            }

            // Delete previous LES logo shape if present
            DeleteShapeByName(ws, LogoShapeName);

            // Clear legacy PageSetup headers so there is no duplicate PageMargin header
            object psClear = null;
            try
            {
                psClear = OfficeComEngine.ComGet(ws, "PageSetup");
                try { OfficeComEngine.ComSet(psClear, "LeftHeader", ""); } catch { }
                try { OfficeComEngine.ComSet(psClear, "CenterHeader", ""); } catch { }
                try { OfficeComEngine.ComSet(psClear, "RightHeader", ""); } catch { }
                // Check all text fields for {PAGE} and put page numbers in footer
                string allTexts = (cfg != null) ? ((cfg.RightText ?? "") + (cfg.SubCode ?? "")) : "";
                if (allTexts.IndexOf("{PAGE}", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    try { OfficeComEngine.ComSet(psClear, "RightFooter", "&\"Arial,Regular\"&8&P / &N"); } catch { }
                }
            }
            catch { }
            finally { OfficeComEngine.ReleaseCom(psClear); }

            string fontName = cfg != null && !string.IsNullOrWhiteSpace(cfg.FontName) ? cfg.FontName.Trim() : "Arial";
            bool bold = cfg != null && cfg.Bold;
            int oleColor = OfficeComEngine.ParseHexColorToOleRgb(cfg != null ? cfg.ColorHex : "#555555");
            string logoPos = cfg != null && !string.IsNullOrWhiteSpace(cfg.LogoPosition) ? cfg.LogoPosition.Trim().ToLowerInvariant() : "left";

            int span = lastCol - firstCol + 1;

            if (is4Slot)
            {
                // 4Slot Layout: Zone 1 (Logo) | Zone 2 (CompanyName) | Zone 3 (DocCode) | Zone 4 (SubCode)
                if (span >= 4)
                {
                    int logoCols = span >= 10 ? 2 : 1;
                    int remaining = span - logoCols;
                    int zone2Cols = Math.Max(1, (int)Math.Round(remaining * 0.35));
                    int zone3Cols = Math.Max(1, (int)Math.Round(remaining * 0.28));
                    int zone4Cols = Math.Max(1, remaining - zone2Cols - zone3Cols);

                    int z1Start = firstCol;
                    int z1End = firstCol + logoCols - 1;
                    int z2Start = z1End + 1;
                    int z2End = z2Start + zone2Cols - 1;
                    int z3Start = z2End + 1;
                    int z3End = z3Start + zone3Cols - 1;
                    int z4Start = z3End + 1;
                    int z4End = lastCol;

                    FormatBannerZone(ws, bannerRow, z1Start, z1End, "", XlAlignCenter, fontName, fontSize, bold, oleColor,
                        hasLogo ? logoPng : "", logoH, rowH);
                    FormatBannerZone(ws, bannerRow, z2Start, z2End, companyTxt, XlAlignLeft, fontName, fontSize, bold, oleColor,
                        "", 0, rowH);
                    FormatBannerZone(ws, bannerRow, z3Start, z3End, docCodeTxt, XlAlignCenter, fontName, fontSize, bold, oleColor,
                        "", 0, rowH);
                    FormatBannerZone(ws, bannerRow, z4Start, z4End, subCodeTxt, XlAlignRight, fontName, fontSize, bold, oleColor,
                        "", 0, rowH);
                }
                else if (span == 3)
                {
                    // Col 1 = Logo, Col 2 = CompanyName, Col 3 = DocCode + "\n" + SubCode
                    string combined34 = JoinNonEmpty("\n", docCodeTxt, subCodeTxt);
                    FormatBannerZone(ws, bannerRow, firstCol, firstCol, "", XlAlignCenter, fontName, fontSize, bold, oleColor,
                        hasLogo ? logoPng : "", logoH, rowH);
                    FormatBannerZone(ws, bannerRow, firstCol + 1, firstCol + 1, companyTxt, XlAlignLeft, fontName, fontSize, bold, oleColor,
                        "", 0, rowH);
                    FormatBannerZone(ws, bannerRow, lastCol, lastCol, combined34, XlAlignRight, fontName, fontSize, bold, oleColor,
                        "", 0, rowH);
                }
                else if (span == 2)
                {
                    // Col 1 = Logo + CompanyName, Col 2 = DocCode + "\n" + SubCode
                    string combined34 = JoinNonEmpty("\n", docCodeTxt, subCodeTxt);
                    FormatBannerZone(ws, bannerRow, firstCol, firstCol, companyTxt, XlAlignLeft, fontName, fontSize, bold, oleColor,
                        hasLogo ? logoPng : "", logoH, rowH);
                    FormatBannerZone(ws, bannerRow, lastCol, lastCol, combined34, XlAlignRight, fontName, fontSize, bold, oleColor,
                        "", 0, rowH);
                }
                else
                {
                    // span == 1: single zone with logo + joined multiline text
                    string combined = JoinNonEmpty("  |  ", companyTxt, docCodeTxt, subCodeTxt);
                    FormatBannerZone(ws, bannerRow, firstCol, firstCol, combined, XlAlignLeft, fontName, fontSize, bold, oleColor,
                        hasLogo ? logoPng : "", logoH, rowH);
                }
            }
            else
            {
                // 3Slot Layout: LeftText | CenterText | RightText + LogoPosition
                if (span == 1)
                {
                    string combined = JoinNonEmpty("  |  ", leftTxt, centerTxt, rightTxt);
                    FormatBannerZone(ws, bannerRow, firstCol, firstCol, combined, XlAlignLeft, fontName, fontSize, bold, oleColor,
                        hasLogo ? logoPng : "", logoH, rowH);
                }
                else if (span == 2)
                {
                    string lJoined = JoinNonEmpty(" — ", leftTxt, centerTxt);
                    FormatBannerZone(ws, bannerRow, firstCol, firstCol, lJoined, XlAlignLeft, fontName, fontSize, bold, oleColor,
                        (hasLogo && (logoPos == "left" || logoPos == "center")) ? logoPng : "", logoH, rowH);
                    FormatBannerZone(ws, bannerRow, lastCol, lastCol, rightTxt, XlAlignRight, fontName, fontSize, bold, oleColor,
                        (hasLogo && logoPos == "right") ? logoPng : "", logoH, rowH);
                }
                else
                {
                    int sideSpan = Math.Max(1, span / 3);
                    int leftEnd = firstCol + sideSpan - 1;
                    int rightStart = lastCol - sideSpan + 1;
                    int centerStart = leftEnd + 1;
                    int centerEnd = rightStart - 1;
                    if (centerStart > centerEnd)
                    {
                        leftEnd = firstCol;
                        centerStart = firstCol + 1;
                        centerEnd = lastCol - 1;
                        rightStart = lastCol;
                    }

                    FormatBannerZone(ws, bannerRow, firstCol, leftEnd, leftTxt, XlAlignLeft, fontName, fontSize, bold, oleColor,
                        (hasLogo && logoPos == "left") ? logoPng : "", logoH, rowH);
                    FormatBannerZone(ws, bannerRow, centerStart, centerEnd, centerTxt, XlAlignCenter, fontName, fontSize, bold, oleColor,
                        (hasLogo && logoPos == "center") ? logoPng : "", logoH, rowH);
                    FormatBannerZone(ws, bannerRow, rightStart, lastCol, rightTxt, XlAlignRight, fontName, fontSize, bold, oleColor,
                        (hasLogo && logoPos == "right") ? logoPng : "", logoH, rowH);
                }
            }

            // Accent bottom border with configurable AccentHex color
            int accentOle = OfficeComEngine.ParseHexColorToOleRgb(cfg != null ? cfg.AccentHex : "#D5B477");
            object bs = null, be = null, bRng = null, bdrs = null, edge = null, names = null;
            try
            {
                bs = OfficeComEngine.ComGet(ws, "Cells", bannerRow, firstCol);
                be = OfficeComEngine.ComGet(ws, "Cells", bannerRow, lastCol);
                bRng = OfficeComEngine.ComGet(ws, "Range", bs, be);
                bdrs = OfficeComEngine.ComGet(bRng, "Borders");
                edge = OfficeComEngine.ComGet(bdrs, "Item", 9); // xlEdgeBottom
                OfficeComEngine.ComSet(edge, "LineStyle", 1);
                OfficeComEngine.ComSet(edge, "Weight", 2);
                OfficeComEngine.ComSet(edge, "Color", accentOle);

                names = OfficeComEngine.ComGet(ws, "Names");
                string wsNameEsc = (sheetName ?? "Sheet1").Replace("'", "''");
                string refersFormula = "='" + wsNameEsc + "'!" + ToA1Range(bannerRow, firstCol, bannerRow, lastCol);
                try { OfficeComEngine.ComCall(names, "Add", BannerNameConst, refersFormula); } catch { }
            }
            catch { }
            finally
            {
                OfficeComEngine.ReleaseCom(names);
                OfficeComEngine.ReleaseCom(edge);
                OfficeComEngine.ReleaseCom(bdrs);
                OfficeComEngine.ReleaseCom(bRng);
                OfficeComEngine.ReleaseCom(be);
                OfficeComEngine.ReleaseCom(bs);
            }
        }

        private static string ExpandBannerCellText(string raw, string fileBase)
        {
            if (string.IsNullOrWhiteSpace(raw)) return "";
            string s = raw
                .Replace("{FILE}", fileBase ?? "")
                .Replace("{DATE}", DateTime.Now.ToString("yyyy-MM-dd"));
            // Page tokens cannot evaluate dynamically inside worksheet cells; strip Page {PAGE}/{PAGES} cleanly
            s = System.Text.RegularExpressions.Regex.Replace(s, @"(?i)[·\|\-\s]*page\s*\{page\}\s*/\s*\{pages\}", "");
            s = System.Text.RegularExpressions.Regex.Replace(s, @"(?i)\{page\}\s*/\s*\{pages\}", "");
            s = System.Text.RegularExpressions.Regex.Replace(s, @"(?i)\{page\}|\{pages\}", "");
            return s.Trim().Trim('·', '|', '-').Trim();
        }

        private static string ExpandAndWrapBannerText(string raw, string fileBase, string sheetName, int maxChars, bool allowWrap, out int lineCount)
        {
            lineCount = 1;
            if (string.IsNullOrWhiteSpace(raw)) return "";

            // Expand placeholders
            string s = raw
                .Replace("{FILE}", fileBase ?? "")
                .Replace("{DATE}", DateTime.Now.ToString("yyyy-MM-dd"))
                .Replace("{SHEET}", sheetName ?? "");

            // Strip {PAGE}/{PAGES} cleanly for in-cell banner (page numbers go to RightFooter)
            s = System.Text.RegularExpressions.Regex.Replace(s, @"(?i)[·\|\-\s]*page\s*\{page\}\s*/\s*\{pages\}", "");
            s = System.Text.RegularExpressions.Regex.Replace(s, @"(?i)\{page\}\s*/\s*\{pages\}", "");
            s = System.Text.RegularExpressions.Regex.Replace(s, @"(?i)\{page\}|\{pages\}", "");
            s = s.Trim().Trim('·', '|', '-').Trim();

            if (string.IsNullOrEmpty(s)) return "";

            // Preserve explicit \n line breaks
            string[] explicitLines = s.Split(new string[] { "\\n", "\n" }, StringSplitOptions.None);
            List<string> resultLines = new List<string>();
            int effectiveMax = maxChars > 8 ? maxChars : 36;

            for (int i = 0; i < explicitLines.Length; i++)
            {
                string line = explicitLines[i].Trim();
                if (string.IsNullOrEmpty(line))
                {
                    resultLines.Add("");
                    continue;
                }

                // Word-wrap if allowWrap and line > maxChars
                if (allowWrap && line.Length > effectiveMax)
                {
                    string[] words = line.Split(new char[] { ' ' }, StringSplitOptions.RemoveEmptyEntries);
                    StringBuilder curLine = new StringBuilder();
                    for (int w = 0; w < words.Length; w++)
                    {
                        if (curLine.Length == 0)
                        {
                            curLine.Append(words[w]);
                        }
                        else if (curLine.Length + 1 + words[w].Length <= effectiveMax)
                        {
                            curLine.Append(" ");
                            curLine.Append(words[w]);
                        }
                        else
                        {
                            resultLines.Add(curLine.ToString());
                            curLine.Clear();
                            curLine.Append(words[w]);
                        }
                    }
                    if (curLine.Length > 0)
                    {
                        resultLines.Add(curLine.ToString());
                    }
                }
                else
                {
                    resultLines.Add(line);
                }
            }

            lineCount = resultLines.Count;
            return string.Join("\n", resultLines.ToArray());
        }

        private static string JoinNonEmpty(string sep, params string[] parts)
        {
            List<string> list = new List<string>();
            for (int i = 0; i < parts.Length; i++)
            {
                if (!string.IsNullOrWhiteSpace(parts[i])) list.Add(parts[i].Trim());
            }
            return string.Join(sep, list.ToArray());
        }

        private static void FormatBannerZone(
            object ws, int row, int c1, int c2, string text, int align,
            string fontName, int fontSize, bool bold, int oleColor,
            string logoPng, double logoH, double rowH)
        {
            object cell1 = null, cell2 = null, rng = null, font = null;
            try
            {
                cell1 = OfficeComEngine.ComGet(ws, "Cells", row, c1);
                cell2 = OfficeComEngine.ComGet(ws, "Cells", row, c2);
                rng = OfficeComEngine.ComGet(ws, "Range", cell1, cell2);
                if (c2 > c1) OfficeComEngine.ComCall(rng, "Merge");

                OfficeComEngine.ComSet(rng, "Value2", text ?? "");
                try { OfficeComEngine.ComSet(rng, "HorizontalAlignment", align); } catch { }
                try { OfficeComEngine.ComSet(rng, "VerticalAlignment", XlAlignCenter); } catch { }
                try { OfficeComEngine.ComSet(rng, "WrapText", true); } catch { }

                font = OfficeComEngine.ComGet(rng, "Font");
                try { OfficeComEngine.ComSet(font, "Name", fontName); } catch { }
                try { OfficeComEngine.ComSet(font, "Size", fontSize); } catch { }
                try { OfficeComEngine.ComSet(font, "Bold", bold); } catch { }
                try { OfficeComEngine.ComSet(font, "Color", oleColor); } catch { }

                if (!string.IsNullOrEmpty(logoPng) && File.Exists(logoPng))
                {
                    PlaceLogoInsideZone(ws, rng, align, text, logoPng, logoH, rowH);
                }
            }
            finally
            {
                OfficeComEngine.ReleaseCom(font);
                OfficeComEngine.ReleaseCom(rng);
                OfficeComEngine.ReleaseCom(cell2);
                OfficeComEngine.ReleaseCom(cell1);
            }
        }

        private static void PlaceLogoInsideZone(object ws, object zoneRng, int align, string text, string logoPng, double targetH, double rowH)
        {
            object shapes = null, pic = null;
            try
            {
                double zLeft = Convert.ToDouble(OfficeComEngine.ComGet(zoneRng, "Left"));
                double zTop = Convert.ToDouble(OfficeComEngine.ComGet(zoneRng, "Top"));
                double zWidth = Convert.ToDouble(OfficeComEngine.ComGet(zoneRng, "Width"));
                double maxH = Math.Max(12.0, rowH - 6.0);
                double desiredH = Math.Min(targetH > 4.0 ? targetH : maxH, maxH);

                shapes = OfficeComEngine.ComGet(ws, "Shapes");
                pic = OfficeComEngine.ComCall(shapes, "AddPicture", logoPng, 0, -1, (float)zLeft, (float)zTop, -1f, -1f);
                try { OfficeComEngine.ComSet(pic, "Name", LogoShapeName); } catch { }
                try { OfficeComEngine.ComSet(pic, "LockAspectRatio", -1); } catch { }
                OfficeComEngine.ComSet(pic, "Height", (float)desiredH);

                double actualW = Convert.ToDouble(OfficeComEngine.ComGet(pic, "Width"));
                double actualH = Convert.ToDouble(OfficeComEngine.ComGet(pic, "Height"));
                double maxAllowedW = string.IsNullOrWhiteSpace(text) ? Math.Max(16.0, zWidth - 8.0) : Math.Max(16.0, zWidth * 0.44);
                if (actualW > maxAllowedW && maxAllowedW > 8.0)
                {
                    OfficeComEngine.ComSet(pic, "Width", (float)maxAllowedW);
                    actualW = Convert.ToDouble(OfficeComEngine.ComGet(pic, "Width"));
                    actualH = Convert.ToDouble(OfficeComEngine.ComGet(pic, "Height"));
                }

                double picTop = zTop + Math.Max(1.0, (rowH - actualH) / 2.0);
                double picLeft = zLeft + 4.0;
                if (align == XlAlignRight)
                {
                    picLeft = zLeft + Math.Max(2.0, zWidth - actualW - 4.0);
                }
                else if (align == XlAlignCenter && string.IsNullOrWhiteSpace(text))
                {
                    picLeft = zLeft + Math.Max(2.0, (zWidth - actualW) / 2.0);
                }

                OfficeComEngine.ComSet(pic, "Left", (float)picLeft);
                OfficeComEngine.ComSet(pic, "Top", (float)picTop);

                if (!string.IsNullOrWhiteSpace(text) && align == XlAlignLeft)
                {
                    int indent = Math.Min(15, Math.Max(1, (int)Math.Ceiling((actualW + 10.0) / 8.0)));
                    try { OfficeComEngine.ComSet(zoneRng, "IndentLevel", indent); } catch { }
                }
            }
            catch { }
            finally
            {
                OfficeComEngine.ReleaseCom(pic);
                OfficeComEngine.ReleaseCom(shapes);
            }
        }

        private static void DeleteShapeByName(object ws, string shapeName)
        {
            object shapes = null;
            try
            {
                shapes = OfficeComEngine.ComGet(ws, "Shapes");
                int cnt = Convert.ToInt32(OfficeComEngine.ComGet(shapes, "Count"));
                for (int i = cnt; i >= 1; i--)
                {
                    object sh = null;
                    try
                    {
                        sh = OfficeComEngine.ComCall(shapes, "Item", i);
                        string nm = Convert.ToString(OfficeComEngine.ComGet(sh, "Name")) ?? "";
                        if (string.Equals(nm, shapeName, StringComparison.OrdinalIgnoreCase))
                        {
                            OfficeComEngine.ComCall(sh, "Delete");
                        }
                    }
                    catch { }
                    finally { OfficeComEngine.ReleaseCom(sh); }
                }
            }
            catch { }
            finally { OfficeComEngine.ReleaseCom(shapes); }
        }

        // =========================================================================
        // SELECTIVE MULTI-SHEET PDF PRINT & EXCEL SETUP SAVE
        // =========================================================================

        public static CadPrintResult PrintExcelWithPlanCom(
            string excelPath,
            ExcelWorkbookPrintPlan plan,
            CadPrintOptions opt,
            OfficeHeaderConfig headerCfg,
            bool applyHeaderOnPrint,
            Action<string> log)
        {
            CadPrintResult res = new CadPrintResult { PdfPath = "", ConsoleOutput = "" };
            OfficeComEngine.RunInSta(delegate
            {
                try { res = PrintExcelWithPlanCore(excelPath, plan, opt, headerCfg, applyHeaderOnPrint, log); }
                catch (Exception ex) { res.Success = false; res.Message = "Excel PDF failed: " + ex.Message; }
            });
            return res;
        }

        private static CadPrintResult PrintExcelWithPlanCore(
            string excelPath,
            ExcelWorkbookPrintPlan plan,
            CadPrintOptions opt,
            OfficeHeaderConfig headerCfg,
            bool applyHeaderOnPrint,
            Action<string> log)
        {
            CadPrintResult res = new CadPrintResult { PdfPath = "", ConsoleOutput = "" };
            if (!File.Exists(excelPath)) { res.Message = "Excel file not found."; return res; }

            opt = opt ?? new CadPrintOptions();
            string outPdf = string.IsNullOrWhiteSpace(opt.OutputPdfPath) ? Path.ChangeExtension(excelPath, ".pdf") : Path.GetFullPath(opt.OutputPdfPath);
            Directory.CreateDirectory(Path.GetDirectoryName(outPdf));
            if (File.Exists(outPdf)) File.Delete(outPdf);

            string ext = Path.GetExtension(excelPath);
            string workCopy = Path.Combine(Path.GetTempPath(), "les_xlprint_work_" + Guid.NewGuid().ToString("N") + ext);
            string stagedPdf = Path.Combine(Path.GetTempPath(), "les_xlprint_" + Guid.NewGuid().ToString("N") + ".pdf");
            File.Copy(excelPath, workCopy, true);

            string logoPng = "";
            if (applyHeaderOnPrint && headerCfg != null && headerCfg.Enabled && headerCfg.ApplyExcel && !string.IsNullOrWhiteSpace(headerCfg.LogoPath))
            {
                string logoErr;
                OfficeComEngine.NormalizeLogoToPng(headerCfg.LogoPath, out logoPng, out logoErr);
            }

            Type xlType = Type.GetTypeFromProgID("Excel.Application", true);
            object app = null, books = null, wb = null;
            uint ownedPid = 0;

            try
            {
                app = Activator.CreateInstance(xlType);
                ownedPid = OfficeComEngine.TryGetHwndPid(app);
                OfficeComEngine.ComSet(app, "Visible", false);
                OfficeComEngine.ComSet(app, "DisplayAlerts", false);
                try { OfficeComEngine.ComSet(app, "AutomationSecurity", 3); } catch { }

                books = OfficeComEngine.ComGet(app, "Workbooks");
                wb = OfficeComEngine.ComCall(books, "Open", workCopy, 0, false);

                string fileBase = Path.GetFileNameWithoutExtension(excelPath);
                int singleSheetIdx;
                int includedSheets = ApplyPlanAndHeaderToWorkbook(app, wb, plan, opt, headerCfg, applyHeaderOnPrint, fileBase, logoPng, true, out singleSheetIdx);
                if (includedSheets <= 0)
                {
                    res.Message = "Chua tick chon Sheet nao de in (hoac tat ca Sheet da chon deu trong)!";
                    return res;
                }

                int xlQuality = string.Equals(opt.Quality, "Draft", StringComparison.OrdinalIgnoreCase) ? 1 : 0;
                if (includedSheets == 1 && singleSheetIdx > 0)
                {
                    object sheetsColl = null;
                    object singleWs = null;
                    try
                    {
                        sheetsColl = OfficeComEngine.ComGet(wb, "Worksheets");
                        singleWs = OfficeComEngine.ComGet(sheetsColl, "Item", singleSheetIdx);
                        try { OfficeComEngine.ComSet(singleWs, "Visible", -1); } catch { }
                        try { OfficeComEngine.ComCall(singleWs, "Select", true); } catch { }
                        OfficeComEngine.ComCall(singleWs, "ExportAsFixedFormat", 0, stagedPdf, xlQuality, true, false);
                    }
                    finally
                    {
                        OfficeComEngine.ReleaseCom(singleWs);
                        OfficeComEngine.ReleaseCom(sheetsColl);
                    }
                }
                else
                {
                    OfficeComEngine.ComCall(wb, "ExportAsFixedFormat", 0, stagedPdf, xlQuality, true, false);
                }

                if (OfficeComEngine.IsValidPdf(stagedPdf))
                {
                    File.Copy(stagedPdf, outPdf, true);
                    res.Success = true;
                    res.PdfPath = outPdf;
                    res.Message = string.Format("Excel PDF created ({0} sheet).", includedSheets);
                    if (log != null) log(res.Message);
                }
                else
                {
                    res.Message = "Excel did not produce a valid PDF.";
                }
            }
            finally
            {
                OfficeComEngine.CloseExcelQuietly(app, books, wb, ownedPid);
                try { if (File.Exists(workCopy)) File.Delete(workCopy); } catch { }
                try { if (File.Exists(stagedPdf)) File.Delete(stagedPdf); } catch { }
            }
            return res;
        }

        public static bool ApplyPrintSetupAndHeaderToExcelCom(
            string srcPath,
            string dstPath,
            ExcelWorkbookPrintPlan plan,
            CadPrintOptions opt,
            OfficeHeaderConfig headerCfg,
            out string message)
        {
            bool ok = false;
            string outMsg = "";
            OfficeComEngine.RunInSta(delegate
            {
                try
                {
                    ok = ApplyPrintSetupAndHeaderCore(srcPath, dstPath, plan, opt, headerCfg, out outMsg);
                }
                catch (Exception ex)
                {
                    ok = false;
                    outMsg = ex.Message;
                }
            });
            message = outMsg;
            return ok;
        }

        private static bool ApplyPrintSetupAndHeaderCore(
            string srcPath,
            string dstPath,
            ExcelWorkbookPrintPlan plan,
            CadPrintOptions opt,
            OfficeHeaderConfig headerCfg,
            out string message)
        {
            message = "";
            if (!File.Exists(srcPath)) { message = "Excel file not found."; return false; }

            opt = opt ?? new CadPrintOptions();
            string ext = Path.GetExtension(srcPath);
            string workCopy = Path.Combine(Path.GetTempPath(), "les_xlsave_work_" + Guid.NewGuid().ToString("N") + ext);
            string outStage = Path.Combine(Path.GetTempPath(), "les_xlsave_out_" + Guid.NewGuid().ToString("N") + ext);
            File.Copy(srcPath, workCopy, true);

            string logoPng = "";
            if (headerCfg != null && headerCfg.Enabled && headerCfg.ApplyExcel && !string.IsNullOrWhiteSpace(headerCfg.LogoPath))
            {
                string logoErr;
                OfficeComEngine.NormalizeLogoToPng(headerCfg.LogoPath, out logoPng, out logoErr);
            }

            Type xlType = Type.GetTypeFromProgID("Excel.Application", true);
            object app = null, books = null, wb = null;
            uint ownedPid = 0;

            try
            {
                app = Activator.CreateInstance(xlType);
                ownedPid = OfficeComEngine.TryGetHwndPid(app);
                OfficeComEngine.ComSet(app, "Visible", false);
                OfficeComEngine.ComSet(app, "DisplayAlerts", false);
                try { OfficeComEngine.ComSet(app, "AutomationSecurity", 3); } catch { }

                books = OfficeComEngine.ComGet(app, "Workbooks");
                wb = OfficeComEngine.ComCall(books, "Open", workCopy, 0, false);
                int origFormat = Convert.ToInt32(OfficeComEngine.ComGet(wb, "FileFormat"));

                // Do not hide excluded sheets permanently when saving back to user workbook
                int dummySingleIdx;
                int cnt = ApplyPlanAndHeaderToWorkbook(app, wb, plan, opt, headerCfg, true, Path.GetFileNameWithoutExtension(srcPath), logoPng, false, out dummySingleIdx);

                if (File.Exists(outStage)) File.Delete(outStage);
                OfficeComEngine.ComCall(wb, "SaveAs", outStage, origFormat);
                OfficeComEngine.ComCall(wb, "Close", false);
                OfficeComEngine.ReleaseCom(wb);
                wb = null;

                string dstDir = Path.GetDirectoryName(dstPath);
                if (!string.IsNullOrEmpty(dstDir) && !Directory.Exists(dstDir)) Directory.CreateDirectory(dstDir);
                File.Copy(outStage, dstPath, true);
                message = string.Format("Saved Print Setup & Header ({0} sheet).", cnt);
                return true;
            }
            finally
            {
                OfficeComEngine.CloseExcelQuietly(app, books, wb, ownedPid);
                try { if (File.Exists(workCopy)) File.Delete(workCopy); } catch { }
                try { if (File.Exists(outStage)) File.Delete(outStage); } catch { }
            }
        }

        private static int ApplyPlanAndHeaderToWorkbook(
            object app,
            object wb,
            ExcelWorkbookPrintPlan plan,
            CadPrintOptions opt,
            OfficeHeaderConfig headerCfg,
            bool applyHeader,
            string fileBase,
            string logoPng,
            bool hideExcludedSheets,
            out int singleIncludedSheetIndex)
        {
            singleIncludedSheetIndex = 0;
            object sheets = OfficeComEngine.ComGet(wb, "Worksheets");
            int cnt = Convert.ToInt32(OfficeComEngine.ComGet(sheets, "Count"));
            bool hasExplicitPlan = plan != null && plan.Sheets != null && plan.Sheets.Count > 0;

            // Resolve per-sheet inspect/plan map
            List<ExcelSheetPrintPlan> resolved = new List<ExcelSheetPrintPlan>();
            int includedCount = 0;

            for (int s = 1; s <= cnt; s++)
            {
                object ws = OfficeComEngine.ComGet(sheets, "Item", s);
                try
                {
                    string sName = Convert.ToString(OfficeComEngine.ComGet(ws, "Name")) ?? ("Sheet" + s);
                    ExcelSheetPrintPlan sp = FindPlanForSheet(plan, s, sName);
                    if (sp == null)
                    {
                        if (hasExplicitPlan)
                        {
                            // Explicit sheet selection active: any omitted sheet MUST be excluded!
                            sp = new ExcelSheetPrintPlan
                            {
                                SheetIndex = s,
                                SheetName = sName,
                                Included = false
                            };
                        }
                        else
                        {
                            ExcelSheetInspectData insp = InspectSingleWorksheet(ws, s);
                            sp = new ExcelSheetPrintPlan
                            {
                                SheetIndex = s,
                                SheetName = sName,
                                Included = !insp.IsEmpty && insp.Included,
                                FirstRow = insp.PrintFirstRow > 0 ? insp.PrintFirstRow : insp.AutoFirstRow,
                                FirstCol = insp.PrintFirstCol > 0 ? insp.PrintFirstCol : insp.AutoFirstCol,
                                LastRow = insp.PrintLastRow > 0 ? insp.PrintLastRow : insp.AutoLastRow,
                                LastCol = insp.PrintLastCol > 0 ? insp.PrintLastCol : insp.AutoLastCol
                            };
                        }
                    }
                    resolved.Add(sp);
                    if (sp.Included)
                    {
                        includedCount++;
                        singleIncludedSheetIndex = s;
                    }
                }
                finally
                {
                    OfficeComEngine.ReleaseCom(ws);
                }
            }

            if (includedCount == 0)
            {
                OfficeComEngine.ReleaseCom(sheets);
                return 0;
            }
            if (includedCount != 1) singleIncludedSheetIndex = 0;

            // Pass 1: Ensure every ticked sheet is visible BEFORE hiding unticked sheets
            HashSet<string> includedNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            for (int s = 1; s <= cnt; s++)
            {
                if (!resolved[s - 1].Included) continue;
                object ws = OfficeComEngine.ComGet(sheets, "Item", s);
                try
                {
                    string nm = Convert.ToString(OfficeComEngine.ComGet(ws, "Name")) ?? ("Sheet" + s);
                    includedNames.Add(nm.Trim().Normalize(NormalizationForm.FormC));
                    try { OfficeComEngine.ComSet(ws, "Visible", -1); } catch { }
                }
                finally { OfficeComEngine.ReleaseCom(ws); }
            }

            // Pass 2: Hide (or delete on temp copy if protected) unticked sheets including chart sheets
            if (hideExcludedSheets && includedCount >= 2)
            {
                object allSheets = null;
                try
                {
                    allSheets = OfficeComEngine.ComGet(wb, "Sheets");
                    int allCnt = Convert.ToInt32(OfficeComEngine.ComGet(allSheets, "Count"));
                    for (int i = allCnt; i >= 1; i--)
                    {
                        object sh = OfficeComEngine.ComGet(allSheets, "Item", i);
                        try
                        {
                            string nm = (Convert.ToString(OfficeComEngine.ComGet(sh, "Name")) ?? "").Trim().Normalize(NormalizationForm.FormC);
                            if (includedNames.Contains(nm)) continue;
                            try { OfficeComEngine.ComSet(sh, "Visible", 0); } catch { }
                            try
                            {
                                int curVis = Convert.ToInt32(OfficeComEngine.ComGet(sh, "Visible"));
                                if (curVis == -1)
                                {
                                    OfficeComEngine.ComCall(sh, "Delete");
                                }
                            }
                            catch { }
                        }
                        finally { OfficeComEngine.ReleaseCom(sh); }
                    }
                }
                finally { OfficeComEngine.ReleaseCom(allSheets); }
            }

            bool isLandscape = !string.Equals(opt.Orientation, "Portrait", StringComparison.OrdinalIgnoreCase);
            bool isBw = string.Equals(opt.ColorMode, "Monochrome", StringComparison.OrdinalIgnoreCase) ||
                        string.Equals(opt.ColorMode, "Grayscale", StringComparison.OrdinalIgnoreCase);
            int xlPaper = string.Equals(opt.PaperSize, "A3", StringComparison.OrdinalIgnoreCase) ? 8 : 9;
            string scaleMode = (opt.ExcelScaleMode ?? "Fit1PageWide").Trim();
            int zoomPct = opt.ExcelZoomPercent >= 20 && opt.ExcelZoomPercent <= 200 ? opt.ExcelZoomPercent : 100;
            double mTop = (opt.MarginTopMm > 0 ? opt.MarginTopMm : 12.0) * PointsPerMm;
            double mBot = (opt.MarginBottomMm > 0 ? opt.MarginBottomMm : 12.0) * PointsPerMm;
            double mLeft = (opt.MarginLeftMm > 0 ? opt.MarginLeftMm : 10.0) * PointsPerMm;
            double mRight = (opt.MarginRightMm > 0 ? opt.MarginRightMm : 10.0) * PointsPerMm;

            try { OfficeComEngine.ComSet(app, "PrintCommunication", false); } catch { }

            for (int i = 0; i < resolved.Count; i++)
            {
                ExcelSheetPrintPlan sp = resolved[i];
                if (!sp.Included) continue;
                object ws = null;
                object ps = null;
                try
                {
                    ws = !string.IsNullOrEmpty(sp.SheetName)
                        ? OfficeComEngine.ComGet(sheets, "Item", sp.SheetName)
                        : OfficeComEngine.ComGet(sheets, "Item", sp.SheetIndex);

                    int r1 = Math.Max(1, sp.FirstRow);
                    int c1 = Math.Max(1, sp.FirstCol);
                    int r2 = Math.Max(r1, sp.LastRow);
                    int c2 = Math.Max(c1, sp.LastCol);
                    bool bannerInsertedNew = false;

                    bool useTableTop = applyHeader && headerCfg != null && headerCfg.Enabled && headerCfg.ApplyExcel &&
                        !string.Equals(headerCfg.HeaderAnchorMode, "PageMargin", StringComparison.OrdinalIgnoreCase);
                    bool usePageMargin = applyHeader && headerCfg != null && headerCfg.Enabled && headerCfg.ApplyExcel &&
                        string.Equals(headerCfg.HeaderAnchorMode, "PageMargin", StringComparison.OrdinalIgnoreCase);

                    if (useTableTop)
                    {
                        int outR1, outR2;
                        ApplyTableAnchoredHeaderCom(ws, r1, c1, r2, c2, headerCfg, fileBase, logoPng, out outR1, out outR2, out bannerInsertedNew);
                        r1 = outR1;
                        r2 = outR2;
                    }

                    string sheetPaper = !string.IsNullOrWhiteSpace(sp.PaperSize) ? sp.PaperSize.Trim() : opt.PaperSize;
                    string sheetOrient = !string.IsNullOrWhiteSpace(sp.Orientation) ? sp.Orientation.Trim() : opt.Orientation;
                    bool shLand = !string.Equals(sheetOrient, "Portrait", StringComparison.OrdinalIgnoreCase);
                    int shPaper = string.Equals(sheetPaper, "A3", StringComparison.OrdinalIgnoreCase) ? 8 : 9;

                    ps = OfficeComEngine.ComGet(ws, "PageSetup");
                    try { OfficeComEngine.ComSet(ps, "Orientation", shLand ? 2 : 1); } catch { }
                    try { OfficeComEngine.ComSet(ps, "BlackAndWhite", isBw); } catch { }
                    try { OfficeComEngine.ComSet(ps, "PaperSize", shPaper); } catch { }
                    try { OfficeComEngine.ComSet(ps, "CenterHorizontally", opt.CenterHorizontally); } catch { }
                    try { OfficeComEngine.ComSet(ps, "LeftMargin", mLeft); } catch { }
                    try { OfficeComEngine.ComSet(ps, "RightMargin", mRight); } catch { }
                    try { OfficeComEngine.ComSet(ps, "TopMargin", mTop); } catch { }
                    try { OfficeComEngine.ComSet(ps, "BottomMargin", mBot); } catch { }

                    if (usePageMargin)
                    {
                        OfficeComEngine.ApplyExcelComHeader(ws, headerCfg, fileBase, logoPng);
                    }

                    try { OfficeComEngine.ComSet(ps, "PrintArea", ToA1Range(r1, c1, r2, c2)); } catch { }

                    if (useTableTop && headerCfg.RepeatBannerOnPages)
                    {
                        int extraRows = Math.Max(0, sp.RepeatTitleRows);
                        string titleRows = "$" + r1.ToString(CultureInfo.InvariantCulture) + ":$" + (r1 + extraRows).ToString(CultureInfo.InvariantCulture);
                        try { OfficeComEngine.ComSet(ps, "PrintTitleRows", titleRows); } catch { }
                    }
                    else
                    {
                        try { OfficeComEngine.ComSet(ps, "PrintTitleRows", ""); } catch { }
                    }

                    try { OfficeComEngine.ComCall(ws, "ResetAllPageBreaks"); } catch { }

                    string effScale = !string.IsNullOrWhiteSpace(sp.ScaleMode) ? sp.ScaleMode.Trim() : scaleMode;
                    int effZoom = (sp.ZoomPercent >= 10 && sp.ZoomPercent <= 400) ? sp.ZoomPercent : zoomPct;
                    int fitW = sp.FitWide;
                    int fitT = sp.FitTall;
                    bool hasVBreaks = sp.VBreaks != null && sp.VBreaks.Count > 0;
                    bool hasHBreaks = sp.HBreaks != null && sp.HBreaks.Count > 0;

                    if (string.Equals(effScale, "Fit1Page", StringComparison.OrdinalIgnoreCase) ||
                        string.Equals(effScale, "FitAll", StringComparison.OrdinalIgnoreCase) ||
                        (string.Equals(effScale, "FitPages", StringComparison.OrdinalIgnoreCase) && fitW == 1 && fitT == 1))
                    {
                        try { OfficeComEngine.ComSet(ps, "Zoom", false); OfficeComEngine.ComSet(ps, "FitToPagesWide", 1); OfficeComEngine.ComSet(ps, "FitToPagesTall", 1); } catch { }
                    }
                    else if (string.Equals(effScale, "FitPages", StringComparison.OrdinalIgnoreCase))
                    {
                        try
                        {
                            OfficeComEngine.ComSet(ps, "Zoom", false);
                            OfficeComEngine.ComSet(ps, "FitToPagesWide", fitW > 0 ? (object)fitW : (object)false);
                            OfficeComEngine.ComSet(ps, "FitToPagesTall", fitT > 0 ? (object)fitT : (hasHBreaks ? (object)99 : (object)false));
                        }
                        catch { }
                        if (fitT == 0 && hasHBreaks) AddManualBreaks(ws, r1, c1, r2, c2, sp.HBreaks, null, bannerInsertedNew);
                    }
                    else if (string.Equals(effScale, "Zoom", StringComparison.OrdinalIgnoreCase) ||
                             string.Equals(effScale, "ManualZoom", StringComparison.OrdinalIgnoreCase) ||
                             string.Equals(effScale, "Actual", StringComparison.OrdinalIgnoreCase) ||
                             hasVBreaks)
                    {
                        int z = string.Equals(effScale, "Actual", StringComparison.OrdinalIgnoreCase) ? 100 : effZoom;
                        try { OfficeComEngine.ComSet(ps, "Zoom", z); } catch { }
                        AddManualBreaks(ws, r1, c1, r2, c2, sp.HBreaks, sp.VBreaks, bannerInsertedNew);
                    }
                    else
                    {
                        try
                        {
                            OfficeComEngine.ComSet(ps, "Zoom", false);
                            OfficeComEngine.ComSet(ps, "FitToPagesWide", 1);
                            OfficeComEngine.ComSet(ps, "FitToPagesTall", hasHBreaks ? (object)99 : (object)false);
                        }
                        catch { }
                        AddManualBreaks(ws, r1, c1, r2, c2, sp.HBreaks, null, bannerInsertedNew);
                    }
                }
                finally
                {
                    OfficeComEngine.ReleaseCom(ps);
                    OfficeComEngine.ReleaseCom(ws);
                }
            }

            try { OfficeComEngine.ComSet(app, "PrintCommunication", true); } catch { }
            OfficeComEngine.ReleaseCom(sheets);
            return includedCount;
        }

        private static string NormSheetName(string s)
        {
            return (s ?? "").Trim().Normalize(NormalizationForm.FormC);
        }

        private static ExcelSheetPrintPlan FindPlanForSheet(ExcelWorkbookPrintPlan plan, int index, string name)
        {
            if (plan == null || plan.Sheets == null) return null;
            string targetNorm = NormSheetName(name);
            for (int i = 0; i < plan.Sheets.Count; i++)
            {
                ExcelSheetPrintPlan sp = plan.Sheets[i];
                if (sp.SheetIndex == index && !string.IsNullOrEmpty(targetNorm) &&
                    string.Equals(NormSheetName(sp.SheetName), targetNorm, StringComparison.OrdinalIgnoreCase))
                {
                    return sp;
                }
            }
            for (int i = 0; i < plan.Sheets.Count; i++)
            {
                ExcelSheetPrintPlan sp = plan.Sheets[i];
                if (!string.IsNullOrEmpty(targetNorm) &&
                    string.Equals(NormSheetName(sp.SheetName), targetNorm, StringComparison.OrdinalIgnoreCase))
                {
                    return sp;
                }
            }
            for (int i = 0; i < plan.Sheets.Count; i++)
            {
                if (plan.Sheets[i].SheetIndex == index) return plan.Sheets[i];
            }
            return null;
        }

        private static void AddManualBreaks(object ws, int r1, int c1, int r2, int c2, List<int> hBreaks, List<int> vBreaks, bool shiftDownOne)
        {
            int shift = shiftDownOne ? 1 : 0;
            if (hBreaks != null && hBreaks.Count > 0)
            {
                object hb = null;
                try
                {
                    hb = OfficeComEngine.ComGet(ws, "HPageBreaks");
                    for (int i = 0; i < hBreaks.Count; i++)
                    {
                        int r = hBreaks[i] + shift;
                        if (r > r1 && r <= r2)
                        {
                            object cell = null;
                            try
                            {
                                cell = OfficeComEngine.ComGet(ws, "Cells", r, c1);
                                OfficeComEngine.ComCall(hb, "Add", cell);
                            }
                            catch { }
                            finally { OfficeComEngine.ReleaseCom(cell); }
                        }
                    }
                }
                catch { }
                finally { OfficeComEngine.ReleaseCom(hb); }
            }

            if (vBreaks != null && vBreaks.Count > 0)
            {
                object vb = null;
                try
                {
                    vb = OfficeComEngine.ComGet(ws, "VPageBreaks");
                    for (int i = 0; i < vBreaks.Count; i++)
                    {
                        int c = vBreaks[i];
                        if (c > c1 && c <= c2)
                        {
                            object cell = null;
                            try
                            {
                                cell = OfficeComEngine.ComGet(ws, "Cells", r1, c);
                                OfficeComEngine.ComCall(vb, "Add", cell);
                            }
                            catch { }
                            finally { OfficeComEngine.ReleaseCom(cell); }
                        }
                    }
                }
                catch { }
                finally { OfficeComEngine.ReleaseCom(vb); }
            }
        }
    }
}
