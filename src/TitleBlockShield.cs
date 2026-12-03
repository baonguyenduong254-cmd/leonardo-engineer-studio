using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;

namespace LeonardoEngineerStudio
{
    public class MinimapPoint
    {
        public double Nx { get; set; }
        public double Ny { get; set; }
        public string ColorHex { get; set; }
        public string Status { get; set; }
        public string Preview { get; set; }
    }

    public class TitleBlockAnalysis
    {
        public List<ExtractedOccurrence> ActiveOccurrences { get; set; }
        public List<ExtractedOccurrence> ShieldedItems { get; set; }
        public List<ExtractedOccurrence> ExceptionItems { get; set; }
        public List<NormalizedRegion> AutoDetectedRegions { get; set; }
        public List<string> AutoDetectedBlocks { get; set; }
        public List<MinimapPoint> MinimapPoints { get; set; }

        public TitleBlockAnalysis()
        {
            ActiveOccurrences = new List<ExtractedOccurrence>();
            ShieldedItems = new List<ExtractedOccurrence>();
            ExceptionItems = new List<ExtractedOccurrence>();
            AutoDetectedRegions = new List<NormalizedRegion>();
            AutoDetectedBlocks = new List<string>();
            MinimapPoints = new List<MinimapPoint>();
        }
    }

    public static class TitleBlockShield
    {
        private static readonly string[] AnchorKeywords = new string[]
        {
            "REV", "REV.", "REVISION", "DESIGNED", "CHECKED", "REVIEWED", "APPROVED", "DRAWN",
            "DATE", "SCALE", "PROJECT", "PROJECT MANAGER", "DIRECTOR", "DWG", "DWG.CODE",
            "RFR.DWG", "PHASE", "SHEET", "RELEASE", "FOR REFERENCE", "FOR APPROVED",
            "FOR APPROVAL", "FOR CONSTRUCTION", "AS-BUILT", "ITEM", "CO., LTD", "CO.,LTD",
            "DESIGNER", "CLIENT", "OWNER", "CONTRACTOR",
            "设计", "校对", "审核", "审定", "批准", "绘图", "图号", "比例", "日期", "阶段",
            "工程名称", "图纸名称", "版次", "图名",
            "THIẾT KẾ", "KIỂM TRA", "PHÊ DUYỆT", "TỶ LỆ", "NGÀY", "BẢN VẼ", "CHỦ ĐẦU TƯ"
        };

        private static readonly Regex DateOrCodeRegex = new Regex(
            @"^(?:\d{1,4}[/\-\.]\d{1,2}[/\-\.]\d{1,4}|\d+/\d+|[A-Z]{1,4}\d{2,6}(?:-\d+)*)$",
            RegexOptions.Compiled | RegexOptions.IgnoreCase);

        private class FileBounds
        {
            public double MinX;
            public double MaxX;
            public double MinY;
            public double MaxY;
            public bool Valid;
        }

        public static string MatchAnchorKeyword(string rawText)
        {
            if (string.IsNullOrWhiteSpace(rawText)) return null;
            string clean = TextProtector.ToDisplayPreview(rawText).Trim();
            if (clean.Length > 90) return null;
            string upper = clean.ToUpperInvariant();

            for (int i = 0; i < AnchorKeywords.Length; i++)
            {
                string kw = AnchorKeywords[i];
                if (kw.Length <= 4 && Regex.IsMatch(kw, @"^[A-Z.]+$"))
                {
                    if (Regex.IsMatch(upper, @"(?<![A-Z0-9])" + Regex.Escape(kw) + @"(?![A-Z0-9])"))
                    {
                        return kw;
                    }
                }
                else
                {
                    if (upper.Contains(kw)) return kw;
                }
            }
            return null;
        }

        private static Dictionary<string, FileBounds> ComputePerFileBounds(List<ExtractedOccurrence> allOccurrences)
        {
            Dictionary<string, FileBounds> map = new Dictionary<string, FileBounds>(StringComparer.OrdinalIgnoreCase);
            for (int i = 0; i < allOccurrences.Count; i++)
            {
                ExtractedOccurrence o = allOccurrences[i];
                if (!string.Equals(o.Section, "ENTITIES", StringComparison.OrdinalIgnoreCase)) continue;
                string fid = o.FileId ?? "";
                FileBounds b;
                if (!map.TryGetValue(fid, out b))
                {
                    b = new FileBounds { MinX = o.X, MaxX = o.X, MinY = o.Y, MaxY = o.Y, Valid = true };
                    map[fid] = b;
                }
                else
                {
                    if (o.X < b.MinX) b.MinX = o.X;
                    if (o.X > b.MaxX) b.MaxX = o.X;
                    if (o.Y < b.MinY) b.MinY = o.Y;
                    if (o.Y > b.MaxY) b.MaxY = o.Y;
                }
            }
            return map;
        }

        private static void GetNormalizedCoord(ExtractedOccurrence occ, Dictionary<string, FileBounds> boundsMap, out double nx, out double ny)
        {
            FileBounds b;
            if (!boundsMap.TryGetValue(occ.FileId ?? "", out b) || !b.Valid)
            {
                nx = 0.5;
                ny = 0.5;
                return;
            }
            double spanX = b.MaxX - b.MinX;
            double spanY = b.MaxY - b.MinY;
            nx = spanX > 1e-6 ? (occ.X - b.MinX) / spanX : 0.5;
            ny = spanY > 1e-6 ? (occ.Y - b.MinY) / spanY : 0.5;
            if (nx < 0.0) nx = 0.0;
            if (nx > 1.0) nx = 1.0;
            if (ny < 0.0) ny = 0.0;
            if (ny > 1.0) ny = 1.0;
        }

        private static bool IsInsideRegion(double nx, double ny, NormalizedRegion r)
        {
            return nx >= r.MinX && nx <= r.MaxX && ny >= r.MinY && ny <= r.MaxY;
        }

        public static TitleBlockAnalysis AnalyzeAndFilter(
            List<ExtractedOccurrence> allOccurrences,
            List<CadFileJob> jobs,
            StudioSettings settings)
        {
            TitleBlockAnalysis analysis = new TitleBlockAnalysis();
            if (allOccurrences == null || allOccurrences.Count == 0) return analysis;

            Dictionary<string, FileBounds> boundsMap = ComputePerFileBounds(allOccurrences);
            double[] nxArr = new double[allOccurrences.Count];
            double[] nyArr = new double[allOccurrences.Count];

            for (int i = 0; i < allOccurrences.Count; i++)
            {
                double nx, ny;
                GetNormalizedCoord(allOccurrences[i], boundsMap, out nx, out ny);
                nxArr[i] = nx;
                nyArr[i] = ny;
                allOccurrences[i].ShieldStatus = "normal";
                allOccurrences[i].ShieldReason = "";
            }

            if (settings == null || !settings.TitleBlockShieldEnabled)
            {
                analysis.ActiveOccurrences.AddRange(allOccurrences);
                BuildMinimapPoints(allOccurrences, nxArr, nyArr, jobs, analysis);
                return analysis;
            }

            // 1. Auto-detect named BLOCKS containing >= 3 distinct anchor keywords
            Dictionary<string, HashSet<string>> blockAnchors = new Dictionary<string, HashSet<string>>(StringComparer.OrdinalIgnoreCase);
            for (int i = 0; i < allOccurrences.Count; i++)
            {
                ExtractedOccurrence o = allOccurrences[i];
                if (!string.IsNullOrEmpty(o.BlockName))
                {
                    string kw = MatchAnchorKeyword(o.RawText);
                    if (kw != null)
                    {
                        HashSet<string> set;
                        if (!blockAnchors.TryGetValue(o.BlockName, out set))
                        {
                            set = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                            blockAnchors[o.BlockName] = set;
                        }
                        set.Add(kw);
                    }
                }
            }
            foreach (KeyValuePair<string, HashSet<string>> kv in blockAnchors)
            {
                if (kv.Value.Count >= 3)
                {
                    analysis.AutoDetectedBlocks.Add(kv.Key);
                }
            }

            // 2. Auto-detect exploded title blocks in ENTITIES via spatial clustering of anchor keywords per file
            Dictionary<string, List<int>> fileAnchors = new Dictionary<string, List<int>>(StringComparer.OrdinalIgnoreCase);
            for (int i = 0; i < allOccurrences.Count; i++)
            {
                ExtractedOccurrence o = allOccurrences[i];
                if (!string.Equals(o.Section, "ENTITIES", StringComparison.OrdinalIgnoreCase)) continue;
                if (MatchAnchorKeyword(o.RawText) != null)
                {
                    string fid = o.FileId ?? "";
                    List<int> list;
                    if (!fileAnchors.TryGetValue(fid, out list))
                    {
                        list = new List<int>();
                        fileAnchors[fid] = list;
                    }
                    list.Add(i);
                }
            }

            Dictionary<string, List<NormalizedRegion>> autoRegionsByFile = new Dictionary<string, List<NormalizedRegion>>(StringComparer.OrdinalIgnoreCase);
            foreach (KeyValuePair<string, List<int>> kv in fileAnchors)
            {
                List<NormalizedRegion> detected = ClusterAnchorsIntoRegions(kv.Value, allOccurrences, nxArr, nyArr);
                autoRegionsByFile[kv.Key] = detected;
                for (int r = 0; r < detected.Count; r++)
                {
                    if (analysis.AutoDetectedRegions.Count < 8)
                    {
                        analysis.AutoDetectedRegions.Add(detected[r]);
                    }
                }
            }

            // 3. Identify all Title-Block candidate occurrences
            HashSet<string> shieldedBlockSet = new HashSet<string>(analysis.AutoDetectedBlocks, StringComparer.OrdinalIgnoreCase);
            if (settings.ShieldedBlocks != null)
            {
                for (int i = 0; i < settings.ShieldedBlocks.Count; i++)
                {
                    if (!string.IsNullOrWhiteSpace(settings.ShieldedBlocks[i]))
                    {
                        shieldedBlockSet.Add(settings.ShieldedBlocks[i].Trim());
                    }
                }
            }

            HashSet<string> forceLockSet = BuildNormalizedTextSet(settings.ShieldForceLockTexts);
            HashSet<string> allowTextSet = BuildNormalizedTextSet(settings.ShieldAllowTexts);

            bool[] isCandidate = new bool[allOccurrences.Count];
            string[] candidateSource = new string[allOccurrences.Count];
            double maxHeightInZone = 0.0;
            HashSet<string> filesWithCandidates = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            Dictionary<string, HashSet<string>> candidateTextFileSpread = new Dictionary<string, HashSet<string>>(StringComparer.Ordinal);

            for (int i = 0; i < allOccurrences.Count; i++)
            {
                ExtractedOccurrence o = allOccurrences[i];
                string normRaw = (o.RawText ?? "").Trim();
                bool hit = false;
                string src = "";

                if (!string.IsNullOrEmpty(o.BlockName) && shieldedBlockSet.Contains(o.BlockName))
                {
                    hit = true;
                    src = "Block:" + o.BlockName;
                }
                else if (forceLockSet.Contains(normRaw))
                {
                    hit = true;
                    src = "ForceLock";
                }
                else if (string.Equals(o.Section, "ENTITIES", StringComparison.OrdinalIgnoreCase))
                {
                    if (settings.ShieldRegions != null)
                    {
                        for (int r = 0; r < settings.ShieldRegions.Count; r++)
                        {
                            if (IsInsideRegion(nxArr[i], nyArr[i], settings.ShieldRegions[r]))
                            {
                                hit = true;
                                src = settings.ShieldRegions[r].Label ?? "UserBox";
                                break;
                            }
                        }
                    }
                    if (!hit)
                    {
                        List<NormalizedRegion> fileAutoRegs;
                        if (autoRegionsByFile.TryGetValue(o.FileId ?? "", out fileAutoRegs))
                        {
                            for (int r = 0; r < fileAutoRegs.Count; r++)
                            {
                                if (IsInsideRegion(nxArr[i], nyArr[i], fileAutoRegs[r]))
                                {
                                    hit = true;
                                    src = "AutoTitleBlock";
                                    break;
                                }
                            }
                        }
                    }
                }

                if (hit)
                {
                    isCandidate[i] = true;
                    candidateSource[i] = src;
                    if (o.TextHeight > maxHeightInZone) maxHeightInZone = o.TextHeight;

                    string fid = o.FileId ?? "";
                    filesWithCandidates.Add(fid);
                    HashSet<string> fset;
                    if (!candidateTextFileSpread.TryGetValue(normRaw, out fset))
                    {
                        fset = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                        candidateTextFileSpread[normRaw] = fset;
                    }
                    fset.Add(fid);
                }
            }

            bool canCrossFileDiff = settings.ShieldAllowCrossFileDiff &&
                                    jobs != null && jobs.Count >= 2 &&
                                    filesWithCandidates.Count >= 2;

            // 4. Apply Whitelist Exception rules to candidates
            for (int i = 0; i < allOccurrences.Count; i++)
            {
                ExtractedOccurrence o = allOccurrences[i];
                if (!isCandidate[i])
                {
                    o.ShieldStatus = "normal";
                    o.ShieldReason = "";
                    analysis.ActiveOccurrences.Add(o);
                    continue;
                }

                string normRaw = (o.RawText ?? "").Trim();
                if (forceLockSet.Contains(normRaw))
                {
                    o.ShieldStatus = "shielded";
                    o.ShieldReason = "Locked manually";
                    analysis.ShieldedItems.Add(o);
                    continue;
                }

                if (allowTextSet.Contains(normRaw))
                {
                    o.ShieldStatus = "allowed_exception";
                    o.ShieldReason = "Exception:ManualAllow";
                    analysis.ExceptionItems.Add(o);
                    analysis.ActiveOccurrences.Add(o);
                    continue;
                }

                if (settings.ShieldAllowRedText && o.IsRedColor)
                {
                    o.ShieldStatus = "allowed_exception";
                    o.ShieldReason = "Exception:RedColor";
                    analysis.ExceptionItems.Add(o);
                    analysis.ActiveOccurrences.Add(o);
                    continue;
                }

                if (settings.ShieldAllowLargestText && maxHeightInZone > 0 &&
                    o.TextHeight >= maxHeightInZone * 0.92 &&
                    MatchAnchorKeyword(o.RawText) == null &&
                    !DateOrCodeRegex.IsMatch(TextProtector.ToDisplayPreview(o.RawText)))
                {
                    o.ShieldStatus = "allowed_exception";
                    o.ShieldReason = "Exception:LargestText";
                    analysis.ExceptionItems.Add(o);
                    analysis.ActiveOccurrences.Add(o);
                    continue;
                }

                if (canCrossFileDiff)
                {
                    HashSet<string> fset;
                    if (candidateTextFileSpread.TryGetValue(normRaw, out fset) && fset.Count == 1 &&
                        MatchAnchorKeyword(o.RawText) == null &&
                        !DateOrCodeRegex.IsMatch(TextProtector.ToDisplayPreview(o.RawText)))
                    {
                        o.ShieldStatus = "allowed_exception";
                        o.ShieldReason = "Exception:CrossFileDiff";
                        analysis.ExceptionItems.Add(o);
                        analysis.ActiveOccurrences.Add(o);
                        continue;
                    }
                }

                o.ShieldStatus = "shielded";
                o.ShieldReason = candidateSource[i];
                analysis.ShieldedItems.Add(o);
            }

            BuildMinimapPoints(allOccurrences, nxArr, nyArr, jobs, analysis);
            return analysis;
        }

        private static List<NormalizedRegion> ClusterAnchorsIntoRegions(
            List<int> anchorIndices,
            List<ExtractedOccurrence> allOccurrences,
            double[] nxArr,
            double[] nyArr)
        {
            List<NormalizedRegion> regions = new List<NormalizedRegion>();
            if (anchorIndices == null || anchorIndices.Count < 4) return regions;

            bool[] visited = new bool[anchorIndices.Count];
            for (int i = 0; i < anchorIndices.Count; i++)
            {
                if (visited[i]) continue;
                visited[i] = true;

                List<int> cluster = new List<int>();
                cluster.Add(anchorIndices[i]);
                double minX = nxArr[anchorIndices[i]];
                double maxX = minX;
                double minY = nyArr[anchorIndices[i]];
                double maxY = minY;

                bool expanded = true;
                while (expanded)
                {
                    expanded = false;
                    for (int j = 0; j < anchorIndices.Count; j++)
                    {
                        if (visited[j]) continue;
                        int occIdx = anchorIndices[j];
                        double x = nxArr[occIdx];
                        double y = nyArr[occIdx];
                        if (x >= minX - 0.24 && x <= maxX + 0.24 && y >= minY - 0.24 && y <= maxY + 0.24)
                        {
                            visited[j] = true;
                            cluster.Add(occIdx);
                            if (x < minX) minX = x;
                            if (x > maxX) maxX = x;
                            if (y < minY) minY = y;
                            if (y > maxY) maxY = y;
                            expanded = true;
                        }
                    }
                }

                HashSet<string> distinctKw = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                for (int c = 0; c < cluster.Count; c++)
                {
                    string kw = MatchAnchorKeyword(allOccurrences[cluster[c]].RawText);
                    if (kw != null) distinctKw.Add(kw);
                }

                double area = (maxX - minX) * (maxY - minY);
                if (distinctKw.Count >= 4 && area < 0.50)
                {
                    NormalizedRegion reg = new NormalizedRegion();
                    reg.Label = "AutoTitleBlock";
                    reg.IsAuto = true;
                    reg.MinX = Math.Max(0.0, minX - 0.04);
                    reg.MinY = (minY < 0.22) ? 0.0 : Math.Max(0.0, minY - 0.04);
                    reg.MaxX = (maxX > 0.72) ? 1.0 : Math.Min(1.0, maxX + 0.04);
                    reg.MaxY = Math.Min(1.0, maxY + 0.04);
                    regions.Add(reg);
                }
            }

            return regions;
        }

        private static void BuildMinimapPoints(
            List<ExtractedOccurrence> allOccurrences,
            double[] nxArr,
            double[] nyArr,
            List<CadFileJob> jobs,
            TitleBlockAnalysis analysis)
        {
            string targetFileId = (jobs != null && jobs.Count > 0) ? jobs[0].Id : null;
            List<int> candidates = new List<int>();
            for (int i = 0; i < allOccurrences.Count; i++)
            {
                ExtractedOccurrence o = allOccurrences[i];
                if (!string.Equals(o.Section, "ENTITIES", StringComparison.OrdinalIgnoreCase)) continue;
                if (targetFileId != null && !string.Equals(o.FileId, targetFileId, StringComparison.OrdinalIgnoreCase)) continue;
                candidates.Add(i);
            }

            int step = candidates.Count > 1500 ? (candidates.Count / 1500) + 1 : 1;
            for (int c = 0; c < candidates.Count; c++)
            {
                int idx = candidates[c];
                ExtractedOccurrence o = allOccurrences[idx];
                // Always include shielded/exception/red points; downsample dense normal points if > 1500
                if (o.ShieldStatus == "normal" && !o.IsRedColor && (c % step != 0)) continue;

                MinimapPoint mp = new MinimapPoint();
                mp.Nx = Math.Round(nxArr[idx], 4);
                mp.Ny = Math.Round(nyArr[idx], 4);
                mp.ColorHex = string.IsNullOrEmpty(o.ColorHex) ? "#e2e8f0" : o.ColorHex;
                mp.Status = o.ShieldStatus;
                string prev = TextProtector.ToDisplayPreview(o.RawText);
                mp.Preview = prev.Length > 45 ? prev.Substring(0, 45) + "..." : prev;
                analysis.MinimapPoints.Add(mp);
            }
        }

        private static HashSet<string> BuildNormalizedTextSet(List<string> items)
        {
            HashSet<string> set = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            if (items != null)
            {
                for (int i = 0; i < items.Count; i++)
                {
                    string v = (items[i] ?? "").Trim();
                    if (v.Length > 0) set.Add(v);
                }
            }
            return set;
        }

        public static bool BuildLockByText(
            string query,
            List<ExtractedOccurrence> allOccurrences,
            out string lockedBlock,
            out NormalizedRegion lockedRegion)
        {
            lockedBlock = null;
            lockedRegion = null;
            if (string.IsNullOrWhiteSpace(query) || allOccurrences == null || allOccurrences.Count == 0) return false;

            string q = query.Trim();
            Dictionary<string, FileBounds> boundsMap = ComputePerFileBounds(allOccurrences);

            // Prefer exact or substring match
            for (int i = 0; i < allOccurrences.Count; i++)
            {
                ExtractedOccurrence o = allOccurrences[i];
                string disp = TextProtector.ToDisplayPreview(o.RawText);
                if (disp.IndexOf(q, StringComparison.OrdinalIgnoreCase) >= 0 ||
                    (o.RawText ?? "").IndexOf(q, StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    if (!string.IsNullOrEmpty(o.BlockName))
                    {
                        lockedBlock = o.BlockName;
                        return true;
                    }

                    double cx, cy;
                    GetNormalizedCoord(o, boundsMap, out cx, out cy);
                    double minX = cx;
                    double maxX = cx;
                    double minY = cy;
                    double maxY = cy;

                    for (int j = 0; j < allOccurrences.Count; j++)
                    {
                        ExtractedOccurrence other = allOccurrences[j];
                        if (!string.Equals(other.FileId, o.FileId, StringComparison.OrdinalIgnoreCase)) continue;
                        if (!string.Equals(other.Section, "ENTITIES", StringComparison.OrdinalIgnoreCase)) continue;
                        double ox, oy;
                        GetNormalizedCoord(other, boundsMap, out ox, out oy);
                        if (Math.Abs(ox - cx) <= 0.18 && Math.Abs(oy - cy) <= 0.15)
                        {
                            if (ox < minX) minX = ox;
                            if (ox > maxX) maxX = ox;
                            if (oy < minY) minY = oy;
                            if (oy > maxY) maxY = oy;
                        }
                    }

                    lockedRegion = new NormalizedRegion();
                    lockedRegion.Label = "Pin:" + (q.Length > 18 ? q.Substring(0, 18) : q);
                    lockedRegion.IsAuto = false;
                    lockedRegion.MinX = Math.Max(0.0, minX - 0.02);
                    lockedRegion.MinY = Math.Max(0.0, minY - 0.02);
                    lockedRegion.MaxX = Math.Min(1.0, maxX + 0.02);
                    lockedRegion.MaxY = Math.Min(1.0, maxY + 0.02);
                    return true;
                }
            }
            return false;
        }
    }
}
