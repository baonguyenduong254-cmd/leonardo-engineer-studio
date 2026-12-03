using System;
using System.Collections.Generic;
using System.IO;
using System.Web.Script.Serialization;

namespace LeonardoEngineerStudio
{
    public class CadFileJob
    {
        public string Id { get; set; }
        public string Path { get; set; }
        public string FileName { get; set; }
        public string Extension { get; set; }
        public string Status { get; set; }
        public string StageMessage { get; set; }
        public string TempDxfPath { get; set; }
        public string OutputPath { get; set; }
        public int EntityCount { get; set; }
        public int TranslatableCount { get; set; }
        public List<string> Layers { get; set; }

        public CadFileJob()
        {
            Layers = new List<string>();
            Status = "pending";
            StageMessage = "Ready to scan";
        }
    }

    public class NormalizedRegion
    {
        public string Label { get; set; }
        public double MinX { get; set; }
        public double MinY { get; set; }
        public double MaxX { get; set; }
        public double MaxY { get; set; }
        public bool IsAuto { get; set; }
    }

    public class ExtractedOccurrence
    {
        public string FileId { get; set; }
        public int EntityIndex { get; set; }
        public string EntityHandle { get; set; }
        public string EntityType { get; set; }
        public string Layer { get; set; }
        public string BlockName { get; set; }
        public string Section { get; set; }
        public string RawText { get; set; }
        public string ProtectedText { get; set; }
        public string UniqueItemId { get; set; }
        public Dictionary<string, string> TokenMap { get; set; }
        public double X { get; set; }
        public double Y { get; set; }
        public double TextHeight { get; set; }
        public int AciColor { get; set; }
        public string ColorHex { get; set; }
        public bool IsRedColor { get; set; }
        public string ShieldStatus { get; set; }
        public string ShieldReason { get; set; }

        public ExtractedOccurrence()
        {
            TokenMap = new Dictionary<string, string>();
            EntityHandle = "";
            ColorHex = "#e2e8f0";
            AciColor = 7;
            TextHeight = 2.5;
            ShieldStatus = "normal";
            ShieldReason = "";
        }
    }

    public class DirectDwgPatchItem
    {
        public string Handle { get; set; }
        public string EntityType { get; set; }
        public string Section { get; set; }
        public string OriginalText { get; set; }
        public string TranslatedText { get; set; }
        public double WidthFactorOverride { get; set; }
    }

    public class UniqueTranslationItem
    {
        public string Id { get; set; }
        public string SourceProtected { get; set; }
        public string SourceDisplay { get; set; }
        public string TranslatedProtected { get; set; }
        public string Status { get; set; }
        public int OccurrencesCount { get; set; }
        public List<string> SampleLayers { get; set; }
        public string Warning { get; set; }

        public UniqueTranslationItem()
        {
            SampleLayers = new List<string>();
            Status = "pending";
            TranslatedProtected = "";
            Warning = "";
        }
    }

    public class FileBatch
    {
        public string FileId { get; set; }
        public string FileName { get; set; }
        public List<UniqueTranslationItem> Items { get; set; }

        public FileBatch()
        {
            Items = new List<UniqueTranslationItem>();
        }
    }

    public class StudioSettings
    {
        public string SourceLang { get; set; }
        public string TargetLang { get; set; }
        public string DomainPreset { get; set; }
        public string UserPrompt { get; set; }
        public string SystemPrompt { get; set; }
        public List<string> ExcludeLayers { get; set; }
        public bool ExcludeRegexEnabled { get; set; }
        public string DoNotTranslateList { get; set; }
        public string OutputMode { get; set; }
        public bool FixUnicodeFont { get; set; }
        public bool AutoScaleWidth { get; set; }
        public int BatchSize { get; set; }
        public string OutputDir { get; set; }
        public string ConverterMode { get; set; }
        public string CustomConverterPath { get; set; }
        public string ActiveProvider { get; set; }
        public bool ShieldConfigMigrated { get; set; }
        public bool TitleBlockShieldEnabled { get; set; }
        public bool ShieldAllowRedText { get; set; }
        public bool ShieldAllowLargestText { get; set; }
        public bool ShieldAllowCrossFileDiff { get; set; }
        public List<string> ShieldedBlocks { get; set; }
        public List<string> ShieldAllowTexts { get; set; }
        public List<string> ShieldForceLockTexts { get; set; }
        public List<NormalizedRegion> ShieldRegions { get; set; }
        public bool AutoExportAfterTranslate { get; set; }
        public bool AutoBeautifyLayout { get; set; }
        public OfficeHeaderConfig OfficeHeader { get; set; }
        public CadPrintOptions PrintOptions { get; set; }
        public string UpdateRepo { get; set; }

        public StudioSettings()
        {
            SourceLang = "Auto-Detect (Chinese / Japanese / English)";
            TargetLang = "Vietnamese";
            DomainPreset = "Structural";
            UserPrompt = "Dịch chính xác theo thuật ngữ kỹ thuật xây dựng Việt Nam (TCVN), văn phong ngắn gọn để vừa khung bản vẽ CAD.";
            SystemPrompt = PromptComposer.DefaultSystemPrompt();
            ExcludeLayers = new List<string>();
            ExcludeRegexEnabled = true;
            DoNotTranslateList = "TCVN, ASTM, BS, EN, ISO, JIS, GB, HRB400, HPB300, C30, C35, C40, DN, PN, CAD, BIM, MEP, HVAC";
            OutputMode = "bilingual_layer";
            FixUnicodeFont = true;
            AutoScaleWidth = true;
            BatchSize = 40;
            OutputDir = "";
            ConverterMode = "auto";
            CustomConverterPath = "";
            ActiveProvider = "chatgpt";
            ShieldConfigMigrated = true;
            TitleBlockShieldEnabled = true;
            ShieldAllowRedText = true;
            ShieldAllowLargestText = false;
            ShieldAllowCrossFileDiff = true;
            ShieldedBlocks = new List<string>();
            ShieldAllowTexts = new List<string>();
            ShieldForceLockTexts = new List<string>();
            ShieldRegions = new List<NormalizedRegion>();
            AutoExportAfterTranslate = true;
            AutoBeautifyLayout = true;
            OfficeHeader = new OfficeHeaderConfig();
            PrintOptions = new CadPrintOptions();
            UpdateRepo = AutoUpdater.DefaultRepoSlug;
        }
    }

    public class SettingsStore
    {
        private static string GetSettingsPath()
        {
            string dir = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "LeonardoEngineerStudio");
            if (!Directory.Exists(dir)) Directory.CreateDirectory(dir);
            return Path.Combine(dir, "studio_settings.json");
        }

        public static StudioSettings Load()
        {
            try
            {
                string path = GetSettingsPath();
                if (!File.Exists(path)) return new StudioSettings();
                string json = File.ReadAllText(path, System.Text.Encoding.UTF8);
                JavaScriptSerializer ser = new JavaScriptSerializer();
                ser.MaxJsonLength = int.MaxValue;
                StudioSettings s = ser.Deserialize<StudioSettings>(json);
                if (s == null) return new StudioSettings();
                if (s.ExcludeLayers == null) s.ExcludeLayers = new List<string>();
                if (string.IsNullOrEmpty(s.SystemPrompt)) s.SystemPrompt = PromptComposer.DefaultSystemPrompt();
                if (s.BatchSize <= 0) s.BatchSize = 40;
                if (string.IsNullOrEmpty(s.OutputMode)) s.OutputMode = "bilingual_layer";
                if (string.IsNullOrEmpty(s.ActiveProvider)) s.ActiveProvider = "chatgpt";
                if (s.ShieldedBlocks == null) s.ShieldedBlocks = new List<string>();
                if (s.ShieldAllowTexts == null) s.ShieldAllowTexts = new List<string>();
                if (s.ShieldForceLockTexts == null) s.ShieldForceLockTexts = new List<string>();
                if (s.ShieldRegions == null) s.ShieldRegions = new List<NormalizedRegion>();
                if (s.OfficeHeader == null) s.OfficeHeader = new OfficeHeaderConfig();
                if (s.PrintOptions == null) s.PrintOptions = new CadPrintOptions();
                if (string.IsNullOrWhiteSpace(s.UpdateRepo)) s.UpdateRepo = AutoUpdater.DefaultRepoSlug;
                if (!s.ShieldConfigMigrated)
                {
                    s.TitleBlockShieldEnabled = true;
                    s.ShieldAllowRedText = true;
                    s.ShieldAllowCrossFileDiff = true;
                    s.ShieldConfigMigrated = true;
                }
                return s;
            }
            catch
            {
                return new StudioSettings();
            }
        }

        public static void Save(StudioSettings settings)
        {
            try
            {
                string path = GetSettingsPath();
                JavaScriptSerializer ser = new JavaScriptSerializer();
                ser.MaxJsonLength = int.MaxValue;
                string json = ser.Serialize(settings);
                File.WriteAllText(path, json, System.Text.Encoding.UTF8);
            }
            catch
            {
            }
        }
    }

    public class TranslationMemoryStore
    {
        private Dictionary<string, string> _entries = new Dictionary<string, string>(StringComparer.Ordinal);
        private string _filePath;

        public TranslationMemoryStore()
        {
            string dir = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "LeonardoEngineerStudio");
            if (!Directory.Exists(dir)) Directory.CreateDirectory(dir);
            _filePath = Path.Combine(dir, "translation_memory.json");
            Load();
        }

        public int Count
        {
            get { return _entries.Count; }
        }

        private string MakeKey(string sourceProtected, string targetLang)
        {
            return (targetLang ?? "") + "||" + (sourceProtected ?? "");
        }

        public void Load()
        {
            try
            {
                if (!File.Exists(_filePath)) return;
                string json = File.ReadAllText(_filePath, System.Text.Encoding.UTF8);
                JavaScriptSerializer ser = new JavaScriptSerializer();
                ser.MaxJsonLength = int.MaxValue;
                Dictionary<string, string> data = ser.Deserialize<Dictionary<string, string>>(json);
                if (data != null)
                {
                    _entries = new Dictionary<string, string>(data, StringComparer.Ordinal);
                }
            }
            catch
            {
                _entries = new Dictionary<string, string>(StringComparer.Ordinal);
            }
        }

        public void Save()
        {
            try
            {
                JavaScriptSerializer ser = new JavaScriptSerializer();
                ser.MaxJsonLength = int.MaxValue;
                string json = ser.Serialize(_entries);
                File.WriteAllText(_filePath, json, System.Text.Encoding.UTF8);
            }
            catch
            {
            }
        }

        public bool TryGet(string sourceProtected, string targetLang, out string translated)
        {
            return _entries.TryGetValue(MakeKey(sourceProtected, targetLang), out translated);
        }

        public void Put(string sourceProtected, string targetLang, string translated)
        {
            if (string.IsNullOrWhiteSpace(sourceProtected) || string.IsNullOrWhiteSpace(translated)) return;
            _entries[MakeKey(sourceProtected, targetLang)] = translated;
        }

        public void Clear()
        {
            _entries.Clear();
            Save();
        }
    }
}
