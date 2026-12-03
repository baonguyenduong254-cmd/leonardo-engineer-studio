using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Net;
using System.Text;
using System.Web.Script.Serialization;

namespace LeonardoEngineerStudio
{
    public class UpdateCheckResult
    {
        public bool Checking { get; set; }
        public bool Success { get; set; }
        public string CurrentVersion { get; set; }
        public string LatestVersion { get; set; }
        public bool HasUpdate { get; set; }
        public string ReleaseName { get; set; }
        public string ReleaseNotes { get; set; }
        public string DownloadUrl { get; set; }
        public string HtmlUrl { get; set; }
        public string Error { get; set; }

        public UpdateCheckResult()
        {
            CurrentVersion = AutoUpdater.CurrentVersion;
            LatestVersion = AutoUpdater.CurrentVersion;
            ReleaseName = "";
            ReleaseNotes = "";
            DownloadUrl = "";
            HtmlUrl = "";
            Error = "";
        }
    }

    public static class AutoUpdater
    {
        public const string CurrentVersion = "2.2.2";
        public const string DefaultRepoSlug = "baonguyenduong254-cmd/leonardo-engineer-studio";

        public static int CompareVersions(string left, string right)
        {
            int[] a = ParseVersionSegments(left);
            int[] b = ParseVersionSegments(right);
            int maxLen = Math.Max(a.Length, b.Length);
            for (int i = 0; i < maxLen; i++)
            {
                int va = i < a.Length ? a[i] : 0;
                int vb = i < b.Length ? b[i] : 0;
                if (va > vb) return 1;
                if (va < vb) return -1;
            }
            return 0;
        }

        private static int[] ParseVersionSegments(string ver)
        {
            string s = (ver ?? "").Trim();
            if (s.StartsWith("v", StringComparison.OrdinalIgnoreCase))
            {
                s = s.Substring(1);
            }
            int dash = s.IndexOf('-');
            if (dash > 0) s = s.Substring(0, dash);

            string[] parts = s.Split('.');
            List<int> nums = new List<int>();
            for (int i = 0; i < parts.Length; i++)
            {
                int val;
                if (int.TryParse(parts[i], out val)) nums.Add(val);
                else nums.Add(0);
            }
            if (nums.Count == 0) nums.Add(0);
            return nums.ToArray();
        }

        public static UpdateCheckResult CheckForUpdate(string repoSlug)
        {
            UpdateCheckResult res = new UpdateCheckResult();
            string slug = string.IsNullOrWhiteSpace(repoSlug) ? DefaultRepoSlug : repoSlug.Trim();
            try
            {
                ServicePointManager.SecurityProtocol = (SecurityProtocolType)3072 | SecurityProtocolType.Tls12;
                string apiUrl = "https://api.github.com/repos/" + slug + "/releases/latest";
                HttpWebRequest req = (HttpWebRequest)WebRequest.Create(apiUrl);
                req.Method = "GET";
                req.UserAgent = "LeonardoEngineerStudio/" + CurrentVersion;
                req.Accept = "application/vnd.github+json";
                req.Timeout = 12000;
                req.ReadWriteTimeout = 12000;

                using (HttpWebResponse resp = (HttpWebResponse)req.GetResponse())
                using (StreamReader reader = new StreamReader(resp.GetResponseStream(), Encoding.UTF8))
                {
                    string json = reader.ReadToEnd();
                    JavaScriptSerializer ser = new JavaScriptSerializer();
                    ser.MaxJsonLength = int.MaxValue;
                    Dictionary<string, object> data = ser.Deserialize<Dictionary<string, object>>(json);
                    if (data == null)
                    {
                        res.Error = "Empty GitHub API response.";
                        return res;
                    }

                    string tag = data.ContainsKey("tag_name") && data["tag_name"] != null ? data["tag_name"].ToString() : CurrentVersion;
                    res.LatestVersion = tag.TrimStart('v', 'V');
                    res.ReleaseName = data.ContainsKey("name") && data["name"] != null ? data["name"].ToString() : tag;
                    res.ReleaseNotes = data.ContainsKey("body") && data["body"] != null ? data["body"].ToString() : "";
                    res.HtmlUrl = data.ContainsKey("html_url") && data["html_url"] != null ? data["html_url"].ToString() : ("https://github.com/" + slug + "/releases");

                    if (data.ContainsKey("assets") && data["assets"] != null)
                    {
                        System.Collections.IEnumerable assets = data["assets"] as System.Collections.IEnumerable;
                        if (assets != null)
                        {
                            string fallbackZip = "";
                            foreach (object item in assets)
                            {
                                Dictionary<string, object> a = item as Dictionary<string, object>;
                                if (a == null) continue;
                                string name = a.ContainsKey("name") && a["name"] != null ? a["name"].ToString() : "";
                                string url = a.ContainsKey("browser_download_url") && a["browser_download_url"] != null ? a["browser_download_url"].ToString() : "";
                                if (name.Equals("LeonardoEngineerStudio.exe", StringComparison.OrdinalIgnoreCase))
                                {
                                    res.DownloadUrl = url;
                                    break;
                                }
                                if (name.EndsWith(".zip", StringComparison.OrdinalIgnoreCase) && string.IsNullOrEmpty(fallbackZip))
                                {
                                    fallbackZip = url;
                                }
                            }
                            if (string.IsNullOrEmpty(res.DownloadUrl)) res.DownloadUrl = fallbackZip;
                        }
                    }

                    res.HasUpdate = CompareVersions(res.LatestVersion, CurrentVersion) > 0;
                    res.Success = true;
                }
            }
            catch (WebException wex)
            {
                HttpWebResponse errResp = wex.Response as HttpWebResponse;
                if (errResp != null && errResp.StatusCode == HttpStatusCode.NotFound)
                {
                    res.Success = true;
                    res.HasUpdate = false;
                    res.LatestVersion = CurrentVersion;
                    res.HtmlUrl = "https://github.com/" + slug + "/releases";
                    res.Error = "No published release found yet.";
                }
                else
                {
                    res.Error = wex.Message;
                }
            }
            catch (Exception ex)
            {
                res.Error = ex.Message;
            }
            return res;
        }

        public static bool DownloadAndApplyUpdate(string downloadUrl, string currentExePath, out string statusMessage)
        {
            statusMessage = "";
            try
            {
                if (string.IsNullOrWhiteSpace(downloadUrl) || string.IsNullOrWhiteSpace(currentExePath))
                {
                    statusMessage = "Missing download URL or executable path.";
                    return false;
                }
                if (!downloadUrl.EndsWith(".exe", StringComparison.OrdinalIgnoreCase))
                {
                    Process.Start(new ProcessStartInfo(downloadUrl) { UseShellExecute = true });
                    statusMessage = "Opened release package URL in browser.";
                    return false;
                }

                ServicePointManager.SecurityProtocol = (SecurityProtocolType)3072 | SecurityProtocolType.Tls12;
                string stagedExe = currentExePath + ".update";
                if (File.Exists(stagedExe)) File.Delete(stagedExe);

                HttpWebRequest req = (HttpWebRequest)WebRequest.Create(downloadUrl);
                req.Method = "GET";
                req.UserAgent = "LeonardoEngineerStudio/" + CurrentVersion;
                req.Timeout = 60000;
                req.ReadWriteTimeout = 60000;

                using (HttpWebResponse resp = (HttpWebResponse)req.GetResponse())
                using (Stream input = resp.GetResponseStream())
                using (FileStream output = new FileStream(stagedExe, FileMode.Create, FileAccess.Write))
                {
                    byte[] buf = new byte[65536];
                    int read;
                    while ((read = input.Read(buf, 0, buf.Length)) > 0)
                    {
                        output.Write(buf, 0, read);
                    }
                }

                FileInfo fi = new FileInfo(stagedExe);
                if (!fi.Exists || fi.Length < 100000)
                {
                    statusMessage = "Downloaded file is too small or invalid.";
                    return false;
                }

                byte[] header = new byte[2];
                using (FileStream check = File.OpenRead(stagedExe))
                {
                    if (check.Read(header, 0, 2) < 2 || header[0] != 0x4D || header[1] != 0x5A)
                    {
                        statusMessage = "Downloaded update failed PE/MZ header verification.";
                        return false;
                    }
                }

                string batchPath = Path.Combine(Path.GetTempPath(), "les_update_" + Process.GetCurrentProcess().Id + ".cmd");
                StringBuilder cmd = new StringBuilder();
                cmd.AppendLine("@echo off");
                cmd.AppendLine("timeout /t 2 /nobreak >nul");
                cmd.AppendLine(string.Format("move /Y \"{0}\" \"{1}\" >nul", stagedExe, currentExePath));
                cmd.AppendLine(string.Format("start \"\" \"{0}\"", currentExePath));
                cmd.AppendLine("del \"%~f0\"");
                File.WriteAllText(batchPath, cmd.ToString(), Encoding.ASCII);

                ProcessStartInfo psi = new ProcessStartInfo("cmd.exe", "/c \"" + batchPath + "\"");
                psi.CreateNoWindow = true;
                psi.UseShellExecute = false;
                Process.Start(psi);

                statusMessage = "Update downloaded. Restarting Leonardo Engineer Studio...";
                return true;
            }
            catch (Exception ex)
            {
                statusMessage = "Update failed: " + ex.Message;
                return false;
            }
        }
    }
}
