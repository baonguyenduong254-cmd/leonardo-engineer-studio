using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Threading.Tasks;
using System.Web.Script.Serialization;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;

namespace LeonardoEngineerStudio
{
    public class SiteAdapterConfig
    {
        public string name { get; set; }
        public string url { get; set; }
        public string newChatUrl { get; set; }
        public string[] inputSelectors { get; set; }
        public string[] sendButtonSelectors { get; set; }
        public string[] generatingSelectors { get; set; }
        public string[] userMessageSelectors { get; set; }
        public string[] assistantMessageSelectors { get; set; }
        public string[] replyCodeSelectors { get; set; }
        public string[] codeCopyButtonSelectors { get; set; }
        public string[] copyButtonSelectors { get; set; }
        public string[] loginOrChallengeSelectors { get; set; }
    }

    public class MainForm : Form
    {
        [DllImport("dwmapi.dll")]
        private static extern int DwmSetWindowAttribute(IntPtr hwnd, int attr, ref int attrValue, int attrSize);

        [DllImport("user32.dll")]
        private static extern uint GetClipboardSequenceNumber();

        private SplitContainer _split;
        private Panel _leftHost;
        private WebView2 _studioView;

        private Panel _rightHost;
        private Panel _aiToolbar;
        private Button _btnChatGpt;
        private Button _btnClaude;
        private Button _btnBack;
        private Button _btnReload;
        private Button _btnHardReload;
        private Button _btnNewChat;
        private Button _btnAdapters;
        private Button _btnAutoQueue;
        private Button _btnInject;
        private Button _btnCapture;
        private Button _btnCopyPrompt;
        private Button _btnPasteJson;
        private Label _bridgeStatusLabel;
        private Panel _aiViewContainer;

        private WebView2 _chatGptView;
        private WebView2 _claudeView;
        private CoreWebView2Environment _sharedEnv;
        private string _activeProvider = "chatgpt";

        private Dictionary<string, SiteAdapterConfig> _adapters = new Dictionary<string, SiteAdapterConfig>(StringComparer.OrdinalIgnoreCase);

        // Studio Engine State
        private StudioSettings _settings;
        private TranslationMemoryStore _tm;
        private ConverterInfo _converter;
        private List<CadFileJob> _jobs = new List<CadFileJob>();
        private List<ExtractedOccurrence> _allScannedOccurrences = new List<ExtractedOccurrence>();
        private List<ExtractedOccurrence> _occurrences = new List<ExtractedOccurrence>();
        private TitleBlockAnalysis _shieldAnalysis = null;
        private LayoutAuditReport _layoutAudit = null;
        private UpdateCheckResult _updateInfo = null;
        private List<Dictionary<string, object>> _recentPdfs = new List<Dictionary<string, object>>();
        private string _logoPreviewDataUri = "";
        private string _previewDir = "";
        private Dictionary<string, ExcelWorkbookPrintPlan> _excelPrintPlans = new Dictionary<string, ExcelWorkbookPrintPlan>(StringComparer.OrdinalIgnoreCase);
        private bool _widePrintStudio = false;
        private List<UniqueTranslationItem> _uniqueItems = new List<UniqueTranslationItem>();
        private Dictionary<string, UniqueTranslationItem> _uniqueById = new Dictionary<string, UniqueTranslationItem>(StringComparer.OrdinalIgnoreCase);
        private List<string> _discoveredLayers = new List<string>();
        private List<string> _logs = new List<string>();

        // Auto-queue runtime state
        private bool _autoQueueRunning = false;
        private bool _fullPipelineRunning = false;
        private bool _autoExportAfterQueue = false;
        private bool _isAiShortenBatch = false;
        private int _currentBatchIndex = 0;
        private List<FileBatch> _pendingBatches = new List<FileBatch>();
        private string _lastCapturedSignature = "";
        private int _beforeAssistantCount = 0;
        private int _beforeCodeCount = 0;
        private int _beforeCopyBtnCount = 0;
        private string _pendingStableSig = "";
        private int _stableTicks = 0;
        private int _currentBatchRetry = 0;
        private Timer _pollTimer;
        private bool _pollBusy = false;
        private bool _waitingForReply = false;
        private DateTime _batchSentAtUtc = DateTime.MinValue;
        private DateTime _lastCopyTryUtc = DateTime.MinValue;

        private readonly JavaScriptSerializer _json = new JavaScriptSerializer();

        public MainForm()
        {
            _json.MaxJsonLength = int.MaxValue;
            _settings = SettingsStore.Load();
            _tm = new TranslationMemoryStore();
            _converter = CadConverter.DetectConverter(_settings.ConverterMode, _settings.CustomConverterPath);
            _activeProvider = string.Equals(_settings.ActiveProvider, "claude", StringComparison.OrdinalIgnoreCase) ? "claude" : "chatgpt";
            if (_settings.OfficeHeader != null && !string.IsNullOrWhiteSpace(_settings.OfficeHeader.LogoPath))
            {
                _logoPreviewDataUri = OfficeComEngine.GetLogoDataUri(_settings.OfficeHeader.LogoPath);
            }

            LoadSiteAdapters();
            InitializeWindow();
            InitializeControls();
            WireEvents();
        }

        // Habsburg Obsidian Golden Chrome Palette
        private static readonly Color HgBg = Color.FromArgb(36, 35, 38);           // #242326
        private static readonly Color HgSurface = Color.FromArgb(45, 43, 47);      // #2D2B2F
        private static readonly Color HgElevated = Color.FromArgb(52, 50, 56);     // #343238
        private static readonly Color HgRecessed = Color.FromArgb(31, 30, 34);     // #1F1E22
        private static readonly Color HgText = Color.FromArgb(238, 232, 223);      // #EEE8DF
        private static readonly Color HgMuted = Color.FromArgb(155, 147, 136);     // #9B9388
        private static readonly Color HgGold = Color.FromArgb(213, 180, 119);      // #D5B477
        private static readonly Color HgGoldBright = Color.FromArgb(230, 203, 150);// #E6CB96
        private static readonly Color HgBorder = Color.FromArgb(67, 64, 72);       // #434048

        private void InitializeWindow()
        {
            Text = "Leonardo Engineer Studio v" + AutoUpdater.CurrentVersion + " — CAD, Excel & Word AI Workspace";
            Width = 1520;
            Height = 920;
            MinimumSize = new Size(1100, 680);
            StartPosition = FormStartPosition.CenterScreen;
            BackColor = HgBg;
            ForeColor = HgText;
            AllowDrop = true;

            try
            {
                Assembly asm = Assembly.GetExecutingAssembly();
                string[] resNames = asm.GetManifestResourceNames();
                for (int i = 0; i < resNames.Length; i++)
                {
                    if (resNames[i].EndsWith("app.ico", StringComparison.OrdinalIgnoreCase))
                    {
                        using (Stream iconStream = asm.GetManifestResourceStream(resNames[i]))
                        {
                            if (iconStream != null) Icon = new Icon(iconStream);
                        }
                        break;
                    }
                }
                if (Icon == null)
                {
                    Icon = Icon.ExtractAssociatedIcon(Application.ExecutablePath);
                }
            }
            catch
            {
            }

            try
            {
                int dark = 1;
                DwmSetWindowAttribute(Handle, 20, ref dark, sizeof(int));
            }
            catch
            {
            }
        }

        private void InitializeControls()
        {
            _split = new SplitContainer();
            _split.Dock = DockStyle.Fill;
            _split.Orientation = Orientation.Vertical;
            _split.SplitterWidth = 5;
            _split.BackColor = HgBorder;
            Controls.Add(_split);

            // LEFT PANEL: Studio UI WebView2
            _leftHost = new Panel();
            _leftHost.Dock = DockStyle.Fill;
            _leftHost.BackColor = HgBg;
            _leftHost.AllowDrop = true;
            _split.Panel1.Controls.Add(_leftHost);

            _studioView = new WebView2();
            _studioView.Dock = DockStyle.Fill;
            _studioView.DefaultBackgroundColor = HgBg;
            _leftHost.Controls.Add(_studioView);

            // RIGHT PANEL: AI Toolbar + Dual Persistent WebView2 (ChatGPT + Claude)
            _rightHost = new Panel();
            _rightHost.Dock = DockStyle.Fill;
            _rightHost.BackColor = HgBg;
            _split.Panel2.Controls.Add(_rightHost);

            _aiViewContainer = new Panel();
            _aiViewContainer.Dock = DockStyle.Fill;
            _aiViewContainer.BackColor = HgBg;
            _rightHost.Controls.Add(_aiViewContainer);

            _aiToolbar = new Panel();
            _aiToolbar.Dock = DockStyle.Top;
            _aiToolbar.Height = 82;
            _aiToolbar.BackColor = HgSurface;
            _aiToolbar.Padding = new Padding(10, 8, 10, 6);
            _aiToolbar.Paint += delegate(object s, PaintEventArgs pe)
            {
                using (Pen borderPen = new Pen(HgBorder, 1))
                {
                    pe.Graphics.DrawLine(borderPen, 0, _aiToolbar.Height - 1, _aiToolbar.Width, _aiToolbar.Height - 1);
                }
            };
            _rightHost.Controls.Add(_aiToolbar);

            // Row 1: Provider Tabs + Browser Controls (with Hard Reload CSS cache cleaner)
            _btnChatGpt = MakeToolbarButton("ChatGPT", 10, 8, 86, 30, true);
            _btnClaude = MakeToolbarButton("Claude", 102, 8, 78, 30, false);
            _btnBack = MakeToolbarButton("<", 188, 8, 30, 30, false);
            _btnReload = MakeToolbarButton("Reload", 222, 8, 60, 30, false);
            _btnHardReload = MakeToolbarButton("Fix CSS", 286, 8, 64, 30, false);
            _btnNewChat = MakeToolbarButton("+ New Chat", 354, 8, 84, 30, false);
            _btnAdapters = MakeToolbarButton("Selectors", 442, 8, 74, 30, false);

            _bridgeStatusLabel = new Label();
            _bridgeStatusLabel.Location = new Point(524, 13);
            _bridgeStatusLabel.Size = new Size(290, 22);
            _bridgeStatusLabel.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            _bridgeStatusLabel.AutoEllipsis = true;
            _bridgeStatusLabel.ForeColor = HgMuted;
            _bridgeStatusLabel.Font = new Font("Segoe UI", 8.5f);
            _bridgeStatusLabel.Text = "Embedded AI ready — Sign in with your account";

            // Row 2: Queue Bridge Actions
            _btnAutoQueue = MakeToolbarButton("▶ Run All", 10, 44, 118, 30, true);
            _btnInject = MakeToolbarButton("Inject Batch", 134, 44, 96, 30, false);
            _btnCapture = MakeToolbarButton("Capture Reply", 236, 44, 108, 30, false);
            _btnCopyPrompt = MakeToolbarButton("Copy Prompt", 350, 44, 96, 30, false);
            _btnPasteJson = MakeToolbarButton("Paste JSON", 452, 44, 90, 30, false);

            _aiToolbar.Controls.AddRange(new Control[]
            {
                _btnChatGpt, _btnClaude, _btnBack, _btnReload, _btnHardReload, _btnNewChat, _btnAdapters, _bridgeStatusLabel,
                _btnAutoQueue, _btnInject, _btnCapture, _btnCopyPrompt, _btnPasteJson
            });

            _chatGptView = new WebView2();
            _chatGptView.Dock = DockStyle.Fill;
            _chatGptView.DefaultBackgroundColor = HgBg;
            _aiViewContainer.Controls.Add(_chatGptView);

            _claudeView = new WebView2();
            _claudeView.Dock = DockStyle.Fill;
            _claudeView.DefaultBackgroundColor = HgBg;
            _aiViewContainer.Controls.Add(_claudeView);

            _pollTimer = new Timer();
            _pollTimer.Interval = 1800;
            _pollTimer.Tick += PollTimer_Tick;
        }

        private Button MakeToolbarButton(string text, int x, int y, int w, int h, bool primaryGold)
        {
            Button b = new Button();
            b.Text = text;
            b.Location = new Point(x, y);
            b.Size = new Size(w, h);
            b.FlatStyle = FlatStyle.Flat;
            b.FlatAppearance.BorderSize = 1;
            if (primaryGold)
            {
                b.BackColor = HgGold;
                b.ForeColor = HgRecessed;
                b.FlatAppearance.BorderColor = HgGoldBright;
                b.FlatAppearance.MouseOverBackColor = HgGoldBright;
                b.Font = new Font("Segoe UI", 8.5f, FontStyle.Bold);
            }
            else
            {
                b.BackColor = HgElevated;
                b.ForeColor = HgText;
                b.FlatAppearance.BorderColor = HgBorder;
                b.FlatAppearance.MouseOverBackColor = Color.FromArgb(64, 61, 69);
                b.Font = new Font("Segoe UI", 8.5f, FontStyle.Regular);
            }
            b.Cursor = Cursors.Hand;
            return b;
        }

        private void WireEvents()
        {
            Load += MainForm_Load;
            Shown += MainForm_Shown;
            FormClosing += MainForm_FormClosing;

            DragEnter += HandleDragEnter;
            DragDrop += HandleDragDrop;
            _leftHost.DragEnter += HandleDragEnter;
            _leftHost.DragDrop += HandleDragDrop;

            _btnChatGpt.Click += delegate { SwitchProvider("chatgpt"); };
            _btnClaude.Click += delegate { SwitchProvider("claude"); };
            _btnBack.Click += delegate
            {
                WebView2 v = GetActiveAiView();
                if (v != null && v.CanGoBack) v.GoBack();
            };
            _btnReload.Click += delegate
            {
                WebView2 v = GetActiveAiView();
                if (v != null) v.Reload();
            };
            _btnHardReload.Click += async delegate
            {
                await HardReloadActiveAiViewAsync();
            };
            _btnNewChat.Click += delegate
            {
                WebView2 v = GetActiveAiView();
                SiteAdapterConfig cfg = GetActiveAdapter();
                if (v != null && v.CoreWebView2 != null && cfg != null)
                {
                    v.CoreWebView2.Navigate(cfg.newChatUrl ?? cfg.url);
                }
            };
            _btnAdapters.Click += delegate
            {
                string p = GetAdaptersFilePath();
                if (File.Exists(p))
                {
                    Process.Start(new ProcessStartInfo(p) { UseShellExecute = true });
                }
            };

            _btnAutoQueue.Click += async delegate
            {
                if (_autoQueueRunning || _fullPipelineRunning) PauseAutoQueue("Paused by user.");
                else await RunFullPipelineAsync();
            };
            _btnInject.Click += async delegate { await InjectCurrentBatchAsync(false); };
            _btnCapture.Click += async delegate { await CaptureReplyFromActiveAiAsync(false); };
            _btnCopyPrompt.Click += delegate { CopyCurrentBatchToClipboard(); };
            _btnPasteJson.Click += delegate { PasteJsonFromClipboard(); };
        }

        private void MainForm_Shown(object sender, EventArgs e)
        {
            try
            {
                _split.Panel1MinSize = 420;
                _split.Panel2MinSize = 420;
                _split.SplitterDistance = (int)(_split.Width * 0.47);
            }
            catch
            {
            }
        }

        private void MainForm_FormClosing(object sender, FormClosingEventArgs e)
        {
            _pollTimer.Stop();
            SettingsStore.Save(_settings);
            _tm.Save();
        }

        private async void MainForm_Load(object sender, EventArgs e)
        {
            try
            {
                string appData = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                    "LeonardoEngineerStudio");
                string profileDir = Path.Combine(appData, "WebView2Profile");
                string uiDir = Path.Combine(appData, "ui");
                _previewDir = Path.Combine(appData, "preview");
                Directory.CreateDirectory(profileDir);
                Directory.CreateDirectory(uiDir);
                Directory.CreateDirectory(_previewDir);

                ExtractEmbeddedTextResource("studio.html", Path.Combine(uiDir, "studio.html"), true);
                ExtractEmbeddedTextResource("app.png", Path.Combine(uiDir, "app.png"), true);

                _sharedEnv = await CoreWebView2Environment.CreateAsync(null, profileDir);

                // Init Left Studio UI
                await _studioView.EnsureCoreWebView2Async(_sharedEnv);
                _studioView.CoreWebView2.Settings.AreDefaultContextMenusEnabled = true;
                _studioView.CoreWebView2.SetVirtualHostNameToFolderMapping(
                    "studio.local",
                    uiDir,
                    CoreWebView2HostResourceAccessKind.Allow);
                _studioView.CoreWebView2.SetVirtualHostNameToFolderMapping(
                    "les-preview.local",
                    _previewDir,
                    CoreWebView2HostResourceAccessKind.Allow);
                _studioView.CoreWebView2.WebMessageReceived += StudioView_WebMessageReceived;
                _studioView.CoreWebView2.Navigate("https://studio.local/studio.html");

                // Init Right ChatGPT & Claude Views (persistent session)
                await InitAiWebViewAsync(_chatGptView, "chatgpt");
                await InitAiWebViewAsync(_claudeView, "claude");
                SwitchProvider(_activeProvider);

                AddLog("Studio initialized. Converter: " + _converter.DisplayName);
            }
            catch (Exception ex)
            {
                MessageBox.Show("Failed to initialize WebView2: " + ex.Message, "Leonardo Engineer Studio", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }

        private async Task InitAiWebViewAsync(WebView2 view, string providerKey)
        {
            await view.EnsureCoreWebView2Async(_sharedEnv);
            view.CoreWebView2.Settings.AreDefaultContextMenusEnabled = true;
            view.CoreWebView2.NewWindowRequested += delegate(object s, CoreWebView2NewWindowRequestedEventArgs args)
            {
                // Keep OAuth popups working smoothly or open inside same/default view when appropriate
                if (args.Uri != null && (args.Uri.Contains("chatgpt.com") || args.Uri.Contains("claude.ai")))
                {
                    args.Handled = true;
                    view.CoreWebView2.Navigate(args.Uri);
                }
            };
            SiteAdapterConfig cfg;
            if (_adapters.TryGetValue(providerKey, out cfg) && !string.IsNullOrEmpty(cfg.url))
            {
                view.CoreWebView2.Navigate(cfg.url);
            }
        }

        private async Task HardReloadActiveAiViewAsync()
        {
            try
            {
                WebView2 v = GetActiveAiView();
                SiteAdapterConfig cfg = GetActiveAdapter();
                if (v == null || v.CoreWebView2 == null) return;
                UpdateBridgeStatus("Clearing disk cache & reloading " + _activeProvider + "...");
                await v.CoreWebView2.Profile.ClearBrowsingDataAsync(CoreWebView2BrowsingDataKinds.DiskCache);
                if (cfg != null && !string.IsNullOrEmpty(cfg.url))
                {
                    v.CoreWebView2.Navigate(cfg.url);
                }
                else
                {
                    v.Reload();
                }
                AddLog("Cleared WebView2 disk cache and reloaded " + _activeProvider + ".");
            }
            catch (Exception ex)
            {
                AddLog("Hard reload error: " + ex.Message);
            }
        }

        private void SwitchProvider(string provider)
        {
            _activeProvider = string.Equals(provider, "claude", StringComparison.OrdinalIgnoreCase) ? "claude" : "chatgpt";
            _settings.ActiveProvider = _activeProvider;
            SettingsStore.Save(_settings);

            bool isGpt = _activeProvider == "chatgpt";
            _chatGptView.Visible = isGpt;
            _claudeView.Visible = !isGpt;
            if (isGpt) _chatGptView.BringToFront();
            else _claudeView.BringToFront();

            _btnChatGpt.BackColor = isGpt ? HgGold : HgElevated;
            _btnChatGpt.ForeColor = isGpt ? HgRecessed : HgMuted;
            _btnChatGpt.FlatAppearance.BorderColor = isGpt ? HgGoldBright : HgBorder;
            _btnChatGpt.FlatAppearance.MouseOverBackColor = isGpt ? HgGoldBright : Color.FromArgb(64, 61, 69);
            _btnChatGpt.Font = new Font("Segoe UI", 8.5f, isGpt ? FontStyle.Bold : FontStyle.Regular);

            _btnClaude.BackColor = !isGpt ? HgGold : HgElevated;
            _btnClaude.ForeColor = !isGpt ? HgRecessed : HgMuted;
            _btnClaude.FlatAppearance.BorderColor = !isGpt ? HgGoldBright : HgBorder;
            _btnClaude.FlatAppearance.MouseOverBackColor = !isGpt ? HgGoldBright : Color.FromArgb(64, 61, 69);
            _btnClaude.Font = new Font("Segoe UI", 8.5f, !isGpt ? FontStyle.Bold : FontStyle.Regular);

            UpdateBridgeStatus("Active AI: " + (isGpt ? "ChatGPT" : "Claude"));
        }

        private WebView2 GetActiveAiView()
        {
            return _activeProvider == "claude" ? _claudeView : _chatGptView;
        }

        private SiteAdapterConfig GetActiveAdapter()
        {
            SiteAdapterConfig cfg;
            if (_adapters.TryGetValue(_activeProvider, out cfg)) return cfg;
            return null;
        }

        private void HandleDragEnter(object sender, DragEventArgs e)
        {
            if (e.Data.GetDataPresent(DataFormats.FileDrop))
            {
                e.Effect = DragDropEffects.Copy;
            }
        }

        private void HandleDragDrop(object sender, DragEventArgs e)
        {
            string[] dropped = e.Data.GetData(DataFormats.FileDrop) as string[];
            if (dropped != null && dropped.Length > 0)
            {
                AddPathsToQueue(dropped);
            }
        }

        private void AddPathsToQueue(string[] paths)
        {
            List<string> candidates = new List<string>();
            for (int i = 0; i < paths.Length; i++)
            {
                string p = paths[i];
                if (File.Exists(p))
                {
                    candidates.Add(p);
                }
                else if (Directory.Exists(p))
                {
                    candidates.AddRange(Directory.GetFiles(p, "*.*", SearchOption.AllDirectories));
                }
            }

            int added = 0;
            for (int i = 0; i < candidates.Count; i++)
            {
                string full = Path.GetFullPath(candidates[i]);
                string ext = Path.GetExtension(full).ToLowerInvariant();
                if (!OfficeComEngine.IsSupportedExtension(ext)) continue;
                string fNameOnly = Path.GetFileName(full);
                if (fNameOnly.StartsWith("~$")) continue;

                bool exists = false;
                for (int j = 0; j < _jobs.Count; j++)
                {
                    if (string.Equals(_jobs[j].Path, full, StringComparison.OrdinalIgnoreCase))
                    {
                        exists = true;
                        break;
                    }
                }
                if (exists) continue;

                CadFileJob job = new CadFileJob();
                job.Id = "F" + (_jobs.Count + 1).ToString("D3");
                job.Path = full;
                job.FileName = fNameOnly;
                job.Extension = ext;
                job.Status = "pending";
                job.StageMessage = "Queued";
                _jobs.Add(job);
                added++;
            }

            if (added > 0 && string.IsNullOrWhiteSpace(_settings.OutputDir) && _jobs.Count > 0)
            {
                _settings.OutputDir = Path.Combine(Path.GetDirectoryName(_jobs[0].Path), "LES_Translated");
                SettingsStore.Save(_settings);
            }

            AddLog(string.Format("Added {0} file(s). Total in queue: {1}", added, _jobs.Count));
            PushStateToUi();
        }

        private async void StudioView_WebMessageReceived(object sender, CoreWebView2WebMessageReceivedEventArgs e)
        {
            try
            {
                string msgJson = e.WebMessageAsJson;
                Dictionary<string, object> msg = _json.Deserialize<Dictionary<string, object>>(msgJson);
                if (msg == null) return;
                string action = msg.ContainsKey("action") && msg["action"] != null ? msg["action"].ToString() : "";

                if (action == "init")
                {
                    PushStateToUi();
                }
                else if (action == "pickFiles")
                {
                    using (OpenFileDialog dlg = new OpenFileDialog())
                    {
                        dlg.Title = "Select CAD, Excel or Word Files";
                        dlg.Filter = "All Supported (*.dwg;*.dxf;*.xls;*.xlsx;*.xlsm;*.xlsb;*.xltx;*.xltm;*.doc;*.docx;*.docm;*.rtf)|*.dwg;*.dxf;*.xls;*.xlsx;*.xlsm;*.xlsb;*.xltx;*.xltm;*.doc;*.docx;*.docm;*.rtf|CAD (*.dwg;*.dxf)|*.dwg;*.dxf|Excel (*.xls;*.xlsx;*.xlsm;*.xlsb;*.xltx;*.xltm)|*.xls;*.xlsx;*.xlsm;*.xlsb;*.xltx;*.xltm|Word (*.doc;*.docx;*.docm;*.rtf)|*.doc;*.docx;*.docm;*.rtf";
                        dlg.Multiselect = true;
                        if (dlg.ShowDialog(this) == DialogResult.OK)
                        {
                            AddPathsToQueue(dlg.FileNames);
                        }
                    }
                }
                else if (action == "pickHeaderLogo")
                {
                    using (OpenFileDialog dlg = new OpenFileDialog())
                    {
                        dlg.Title = "Chọn Logo / Ảnh cho Custom Header";
                        dlg.Filter = "Image / Logo Files (*.png;*.jpg;*.jpeg;*.bmp;*.gif;*.tif;*.tiff;*.ico;*.webp;*.svg)|*.png;*.jpg;*.jpeg;*.bmp;*.gif;*.tif;*.tiff;*.ico;*.webp;*.svg|All Files (*.*)|*.*";
                        if (dlg.ShowDialog(this) == DialogResult.OK)
                        {
                            if (_settings.OfficeHeader == null) _settings.OfficeHeader = new OfficeHeaderConfig();
                            string normPng;
                            string normErr;
                            if (OfficeComEngine.NormalizeLogoToPng(dlg.FileName, out normPng, out normErr))
                            {
                                _settings.OfficeHeader.LogoPath = dlg.FileName;
                                _logoPreviewDataUri = OfficeComEngine.GetLogoDataUri(dlg.FileName);
                                SettingsStore.Save(_settings);
                                AddLog("Đã chọn Logo Header: " + Path.GetFileName(dlg.FileName));
                            }
                            else
                            {
                                AddLog("Lỗi logo: " + normErr);
                            }
                            PushStateToUi();
                        }
                    }
                }
                else if (action == "clearHeaderLogo")
                {
                    if (_settings.OfficeHeader == null) _settings.OfficeHeader = new OfficeHeaderConfig();
                    _settings.OfficeHeader.LogoPath = "";
                    _logoPreviewDataUri = "";
                    SettingsStore.Save(_settings);
                    AddLog("Đã xóa Logo Header.");
                    PushStateToUi();
                }
                else if (action == "pickFolder")
                {
                    using (FolderBrowserDialog dlg = new FolderBrowserDialog())
                    {
                        dlg.Description = "Select folder containing DWG/DXF drawings";
                        if (dlg.ShowDialog(this) == DialogResult.OK)
                        {
                            AddPathsToQueue(new string[] { dlg.SelectedPath });
                        }
                    }
                }
                else if (action == "pickOutputDir")
                {
                    using (FolderBrowserDialog dlg = new FolderBrowserDialog())
                    {
                        dlg.Description = "Select output folder for translated DWG/DXF files";
                        if (dlg.ShowDialog(this) == DialogResult.OK)
                        {
                            _settings.OutputDir = dlg.SelectedPath;
                            SettingsStore.Save(_settings);
                            PushStateToUi();
                        }
                    }
                }
                else if (action == "pickConverter")
                {
                    using (OpenFileDialog dlg = new OpenFileDialog())
                    {
                        dlg.Title = "Locate accoreconsole.exe or ODAFileConverter.exe";
                        dlg.Filter = "Converter Executable (*.exe)|*.exe";
                        if (dlg.ShowDialog(this) == DialogResult.OK)
                        {
                            _settings.CustomConverterPath = dlg.FileName;
                            _converter = CadConverter.DetectConverter(_settings.ConverterMode, _settings.CustomConverterPath);
                            SettingsStore.Save(_settings);
                            AddLog("Converter updated: " + _converter.DisplayName);
                            PushStateToUi();
                        }
                    }
                }
                else if (action == "saveSettings")
                {
                    string prevExKey = BuildExtractKey(_settings);
                    ApplySettingsFromUi(msg);
                    SettingsStore.Save(_settings);
                    if (!_autoQueueRunning && HasStagedDxfs())
                    {
                        if (prevExKey != BuildExtractKey(_settings))
                        {
                            ReExtractFromStagedDxfs();
                        }
                        else
                        {
                            ReapplyShieldOnly();
                        }
                    }
                    PushStateToUi();
                }
                else if (action == "addShieldRegion")
                {
                    double minX = msg.ContainsKey("minX") ? Convert.ToDouble(msg["minX"], System.Globalization.CultureInfo.InvariantCulture) : 0.0;
                    double minY = msg.ContainsKey("minY") ? Convert.ToDouble(msg["minY"], System.Globalization.CultureInfo.InvariantCulture) : 0.0;
                    double maxX = msg.ContainsKey("maxX") ? Convert.ToDouble(msg["maxX"], System.Globalization.CultureInfo.InvariantCulture) : 0.0;
                    double maxY = msg.ContainsKey("maxY") ? Convert.ToDouble(msg["maxY"], System.Globalization.CultureInfo.InvariantCulture) : 0.0;
                    if (maxX - minX >= 0.02 && maxY - minY >= 0.02)
                    {
                        NormalizedRegion reg = new NormalizedRegion();
                        reg.Label = "UserBox#" + (_settings.ShieldRegions.Count + 1);
                        reg.MinX = Math.Max(0.0, Math.Min(1.0, minX));
                        reg.MinY = Math.Max(0.0, Math.Min(1.0, minY));
                        reg.MaxX = Math.Max(0.0, Math.Min(1.0, maxX));
                        reg.MaxY = Math.Max(0.0, Math.Min(1.0, maxY));
                        reg.IsAuto = false;
                        _settings.ShieldRegions.Add(reg);
                        SettingsStore.Save(_settings);
                        AddLog(string.Format("Added Title-Block Shield box [{0:0.00},{1:0.00} - {2:0.00},{3:0.00}].", reg.MinX, reg.MinY, reg.MaxX, reg.MaxY));
                        if (_allScannedOccurrences.Count > 0) ReapplyShieldOnly();
                        PushStateToUi();
                    }
                }
                else if (action == "clearShieldRegions")
                {
                    _settings.ShieldRegions.Clear();
                    _settings.ShieldedBlocks.Clear();
                    _settings.ShieldAllowTexts.Clear();
                    _settings.ShieldForceLockTexts.Clear();
                    SettingsStore.Save(_settings);
                    AddLog("Cleared custom Shield boxes and manual overrides.");
                    if (_allScannedOccurrences.Count > 0) ReapplyShieldOnly();
                    PushStateToUi();
                }
                else if (action == "lockByKeyword")
                {
                    string q = msg.ContainsKey("query") && msg["query"] != null ? msg["query"].ToString().Trim() : "";
                    string lockedBlock;
                    NormalizedRegion lockedRegion;
                    if (TitleBlockShield.BuildLockByText(q, _allScannedOccurrences, out lockedBlock, out lockedRegion))
                    {
                        if (!string.IsNullOrEmpty(lockedBlock))
                        {
                            if (!_settings.ShieldedBlocks.Contains(lockedBlock)) _settings.ShieldedBlocks.Add(lockedBlock);
                            AddLog("Pinned & locked entire Block [" + lockedBlock + "] containing \"" + q + "\".");
                        }
                        else if (lockedRegion != null)
                        {
                            _settings.ShieldRegions.Add(lockedRegion);
                            AddLog("Pinned & locked cluster region [" + lockedRegion.Label + "] around \"" + q + "\".");
                        }
                        SettingsStore.Save(_settings);
                        ReapplyShieldOnly();
                        PushStateToUi();
                    }
                    else
                    {
                        AddLog("Could not find \"" + q + "\" in scanned drawing texts.");
                    }
                }
                else if (action == "toggleShieldText")
                {
                    string rawText = msg.ContainsKey("rawText") && msg["rawText"] != null ? msg["rawText"].ToString().Trim() : "";
                    bool allow = msg.ContainsKey("allow") && msg["allow"] != null && Convert.ToBoolean(msg["allow"]);
                    if (rawText.Length > 0)
                    {
                        RemoveIgnoreCase(_settings.ShieldAllowTexts, rawText);
                        RemoveIgnoreCase(_settings.ShieldForceLockTexts, rawText);
                        if (allow) _settings.ShieldAllowTexts.Add(rawText);
                        else _settings.ShieldForceLockTexts.Add(rawText);
                        SettingsStore.Save(_settings);
                        if (_allScannedOccurrences.Count > 0) ReapplyShieldOnly();
                        PushStateToUi();
                    }
                }
                else if (action == "clearQueue")
                {
                    PauseAutoQueue("Queue cleared.");
                    _jobs.Clear();
                    _excelPrintPlans.Clear();
                    _allScannedOccurrences.Clear();
                    _occurrences.Clear();
                    _shieldAnalysis = null;
                    _uniqueItems.Clear();
                    _uniqueById.Clear();
                    _discoveredLayers.Clear();
                    _pendingBatches.Clear();
                    _currentBatchIndex = 0;
                    AddLog("Queue cleared.");
                    PushStateToUi();
                }
                else if (action == "scanQueue")
                {
                    ApplySettingsFromUi(msg);
                    SettingsStore.Save(_settings);
                    await ScanAndPrepareQueueAsync();
                }
                else if (action == "runFullAuto")
                {
                    ApplySettingsFromUi(msg);
                    SettingsStore.Save(_settings);
                    await RunFullPipelineAsync();
                }
                else if (action == "startAutoQueue")
                {
                    ApplySettingsFromUi(msg);
                    SettingsStore.Save(_settings);
                    StartAutoQueue(false);
                }
                else if (action == "pauseQueue")
                {
                    PauseAutoQueue("Paused by user.");
                }
                else if (action == "runLayoutAudit")
                {
                    RunLayoutAuditNow(true);
                }
                else if (action == "aiFixOverflows")
                {
                    await TriggerAiShortenOverflowsAsync();
                }
                else if (action == "printPdf")
                {
                    ApplySettingsFromUi(msg);
                    SettingsStore.Save(_settings);
                    string targetFileId = msg.ContainsKey("fileId") && msg["fileId"] != null ? msg["fileId"].ToString() : "";
                    ExcelWorkbookPrintPlan customPlan = ParseExcelPlanFromMessage(msg);
                    if (customPlan != null && !string.IsNullOrEmpty(targetFileId))
                    {
                        _excelPrintPlans[targetFileId] = customPlan;
                    }
                    await PrintDwgsToPdfAsync(targetFileId);
                }
                else if (action == "inspectExcelPrint")
                {
                    string targetFileId = msg.ContainsKey("fileId") && msg["fileId"] != null ? msg["fileId"].ToString() : "";
                    await InspectExcelPrintAsync(targetFileId);
                }
                else if (action == "saveExcelPrintPlan")
                {
                    string targetFileId = msg.ContainsKey("fileId") && msg["fileId"] != null ? msg["fileId"].ToString() : "";
                    ExcelWorkbookPrintPlan p = ParseExcelPlanFromMessage(msg);
                    if (p != null && !string.IsNullOrEmpty(targetFileId))
                    {
                        _excelPrintPlans[targetFileId] = p;
                    }
                }
                else if (action == "previewExcelPrint")
                {
                    ApplySettingsFromUi(msg);
                    SettingsStore.Save(_settings);
                    string targetFileId = msg.ContainsKey("fileId") && msg["fileId"] != null ? msg["fileId"].ToString() : "";
                    int rev = msg.ContainsKey("revision") && msg["revision"] != null ? Convert.ToInt32(msg["revision"]) : 1;
                    ExcelWorkbookPrintPlan p = ParseExcelPlanFromMessage(msg);
                    if (p != null && !string.IsNullOrEmpty(targetFileId))
                    {
                        _excelPrintPlans[targetFileId] = p;
                    }
                    await PreviewExcelPrintAsync(targetFileId, p, rev);
                }
                else if (action == "applyExcelPrintToFile")
                {
                    ApplySettingsFromUi(msg);
                    SettingsStore.Save(_settings);
                    string targetFileId = msg.ContainsKey("fileId") && msg["fileId"] != null ? msg["fileId"].ToString() : "";
                    ExcelWorkbookPrintPlan p = ParseExcelPlanFromMessage(msg);
                    if (p != null && !string.IsNullOrEmpty(targetFileId))
                    {
                        _excelPrintPlans[targetFileId] = p;
                    }
                    await ApplyExcelPrintToFileAsync(targetFileId, p);
                }
                else if (action == "toggleWidePrintStudio" || action == "setWidePrintStudio")
                {
                    if (action == "setWidePrintStudio" && msg.ContainsKey("wide") && msg["wide"] != null)
                    {
                        _widePrintStudio = Convert.ToBoolean(msg["wide"]);
                    }
                    else
                    {
                        _widePrintStudio = !_widePrintStudio;
                    }
                    try
                    {
                        if (_widePrintStudio)
                        {
                            int targetDist = Math.Max(420, Math.Min(_split.Width - 180, (int)(_split.Width * 0.86)));
                            _split.SplitterDistance = targetDist;
                        }
                        else
                        {
                            _split.SplitterDistance = Math.Max(420, (int)(_split.Width * 0.47));
                        }
                    }
                    catch { }
                    PushStateToUi();
                }
                else if (action == "openPath")
                {
                    string targetPath = msg.ContainsKey("path") && msg["path"] != null ? msg["path"].ToString() : "";
                    if (!string.IsNullOrWhiteSpace(targetPath) && (File.Exists(targetPath) || Directory.Exists(targetPath)))
                    {
                        Process.Start(new ProcessStartInfo(targetPath) { UseShellExecute = true });
                    }
                }
                else if (action == "checkUpdate")
                {
                    await CheckOnlineUpdateAsync();
                }
                else if (action == "applyUpdate")
                {
                    await ApplyOnlineUpdateAsync();
                }
                else if (action == "injectBatch")
                {
                    await InjectCurrentBatchAsync(false);
                }
                else if (action == "captureReply")
                {
                    await CaptureReplyFromActiveAiAsync(_autoQueueRunning);
                }
                else if (action == "copyPrompt")
                {
                    CopyCurrentBatchToClipboard();
                }
                else if (action == "pasteJson")
                {
                    PasteJsonFromClipboard();
                }
                else if (action == "updateTranslation")
                {
                    string id = msg.ContainsKey("id") && msg["id"] != null ? msg["id"].ToString() : "";
                    string val = msg.ContainsKey("value") && msg["value"] != null ? msg["value"].ToString() : "";
                    UniqueTranslationItem item;
                    if (_uniqueById.TryGetValue(id, out item))
                    {
                        item.TranslatedProtected = val;
                        item.Status = string.IsNullOrWhiteSpace(val) ? "pending" : "edited";
                        item.Warning = "";
                        if (!string.IsNullOrWhiteSpace(val))
                        {
                            _tm.Put(item.SourceProtected, _settings.TargetLang, val);
                            _tm.Save();
                        }
                        PushStateToUi();
                    }
                }
                else if (action == "clearTm")
                {
                    _tm.Clear();
                    AddLog("Translation Memory cleared.");
                    PushStateToUi();
                }
                else if (action == "exportAll")
                {
                    ApplySettingsFromUi(msg);
                    SettingsStore.Save(_settings);
                    await ExportAllDrawingsAsync();
                }
                else if (action == "openOutputFolder")
                {
                    if (!string.IsNullOrWhiteSpace(_settings.OutputDir) && Directory.Exists(_settings.OutputDir))
                    {
                        Process.Start(new ProcessStartInfo(_settings.OutputDir) { UseShellExecute = true });
                    }
                }
            }
            catch (Exception ex)
            {
                AddLog("UI message error: " + ex.Message);
            }
        }

        private void ApplySettingsFromUi(Dictionary<string, object> msg)
        {
            if (!msg.ContainsKey("settings") || msg["settings"] == null) return;
            Dictionary<string, object> s = msg["settings"] as Dictionary<string, object>;
            if (s == null) return;

            if (s.ContainsKey("SourceLang") && s["SourceLang"] != null) _settings.SourceLang = s["SourceLang"].ToString();
            if (s.ContainsKey("TargetLang") && s["TargetLang"] != null) _settings.TargetLang = s["TargetLang"].ToString();
            if (s.ContainsKey("DomainPreset") && s["DomainPreset"] != null) _settings.DomainPreset = s["DomainPreset"].ToString();
            if (s.ContainsKey("UserPrompt") && s["UserPrompt"] != null) _settings.UserPrompt = s["UserPrompt"].ToString();
            if (s.ContainsKey("SystemPrompt") && s["SystemPrompt"] != null) _settings.SystemPrompt = s["SystemPrompt"].ToString();
            if (s.ContainsKey("DoNotTranslateList") && s["DoNotTranslateList"] != null) _settings.DoNotTranslateList = s["DoNotTranslateList"].ToString();
            if (s.ContainsKey("OutputMode") && s["OutputMode"] != null) _settings.OutputMode = s["OutputMode"].ToString();
            if (s.ContainsKey("OutputDir") && s["OutputDir"] != null) _settings.OutputDir = s["OutputDir"].ToString();
            if (s.ContainsKey("ExcludeRegexEnabled") && s["ExcludeRegexEnabled"] != null) _settings.ExcludeRegexEnabled = Convert.ToBoolean(s["ExcludeRegexEnabled"]);
            if (s.ContainsKey("FixUnicodeFont") && s["FixUnicodeFont"] != null) _settings.FixUnicodeFont = Convert.ToBoolean(s["FixUnicodeFont"]);
            if (s.ContainsKey("AutoScaleWidth") && s["AutoScaleWidth"] != null) _settings.AutoScaleWidth = Convert.ToBoolean(s["AutoScaleWidth"]);
            if (s.ContainsKey("AutoExportAfterTranslate") && s["AutoExportAfterTranslate"] != null) _settings.AutoExportAfterTranslate = Convert.ToBoolean(s["AutoExportAfterTranslate"]);
            if (s.ContainsKey("AutoBeautifyLayout") && s["AutoBeautifyLayout"] != null) _settings.AutoBeautifyLayout = Convert.ToBoolean(s["AutoBeautifyLayout"]);
            if (s.ContainsKey("TitleBlockShieldEnabled") && s["TitleBlockShieldEnabled"] != null) _settings.TitleBlockShieldEnabled = Convert.ToBoolean(s["TitleBlockShieldEnabled"]);
            if (s.ContainsKey("ShieldAllowRedText") && s["ShieldAllowRedText"] != null) _settings.ShieldAllowRedText = Convert.ToBoolean(s["ShieldAllowRedText"]);
            if (s.ContainsKey("ShieldAllowLargestText") && s["ShieldAllowLargestText"] != null) _settings.ShieldAllowLargestText = Convert.ToBoolean(s["ShieldAllowLargestText"]);
            if (s.ContainsKey("ShieldAllowCrossFileDiff") && s["ShieldAllowCrossFileDiff"] != null) _settings.ShieldAllowCrossFileDiff = Convert.ToBoolean(s["ShieldAllowCrossFileDiff"]);
            if (s.ContainsKey("BatchSize") && s["BatchSize"] != null)
            {
                int bs;
                if (int.TryParse(s["BatchSize"].ToString(), out bs) && bs > 0) _settings.BatchSize = bs;
            }
            if (s.ContainsKey("ExcludeLayers") && s["ExcludeLayers"] != null)
            {
                List<string> parsedEx = ParseExcludeLayers(s["ExcludeLayers"]);
                if (parsedEx != null)
                {
                    _settings.ExcludeLayers = parsedEx;
                }
            }
            if (s.ContainsKey("OfficeHeader") && s["OfficeHeader"] != null)
            {
                Dictionary<string, object> oh = s["OfficeHeader"] as Dictionary<string, object>;
                if (oh != null)
                {
                    if (_settings.OfficeHeader == null) _settings.OfficeHeader = new OfficeHeaderConfig();
                    if (oh.ContainsKey("Enabled") && oh["Enabled"] != null) _settings.OfficeHeader.Enabled = Convert.ToBoolean(oh["Enabled"]);
                    if (oh.ContainsKey("ApplyExcel") && oh["ApplyExcel"] != null) _settings.OfficeHeader.ApplyExcel = Convert.ToBoolean(oh["ApplyExcel"]);
                    if (oh.ContainsKey("ApplyWord") && oh["ApplyWord"] != null) _settings.OfficeHeader.ApplyWord = Convert.ToBoolean(oh["ApplyWord"]);
                    if (oh.ContainsKey("Bold") && oh["Bold"] != null) _settings.OfficeHeader.Bold = Convert.ToBoolean(oh["Bold"]);
                    if (oh.ContainsKey("LeftText") && oh["LeftText"] != null) _settings.OfficeHeader.LeftText = oh["LeftText"].ToString();
                    if (oh.ContainsKey("CenterText") && oh["CenterText"] != null) _settings.OfficeHeader.CenterText = oh["CenterText"].ToString();
                    if (oh.ContainsKey("RightText") && oh["RightText"] != null) _settings.OfficeHeader.RightText = oh["RightText"].ToString();
                    if (oh.ContainsKey("FontName") && oh["FontName"] != null) _settings.OfficeHeader.FontName = oh["FontName"].ToString();
                    if (oh.ContainsKey("ColorHex") && oh["ColorHex"] != null) _settings.OfficeHeader.ColorHex = oh["ColorHex"].ToString();
                    if (oh.ContainsKey("LogoPath") && oh["LogoPath"] != null) _settings.OfficeHeader.LogoPath = oh["LogoPath"].ToString();
                    if (oh.ContainsKey("LogoPosition") && oh["LogoPosition"] != null) _settings.OfficeHeader.LogoPosition = oh["LogoPosition"].ToString();
                    if (oh.ContainsKey("HeaderAnchorMode") && oh["HeaderAnchorMode"] != null) _settings.OfficeHeader.HeaderAnchorMode = oh["HeaderAnchorMode"].ToString();
                    if (oh.ContainsKey("RepeatBannerOnPages") && oh["RepeatBannerOnPages"] != null) _settings.OfficeHeader.RepeatBannerOnPages = Convert.ToBoolean(oh["RepeatBannerOnPages"]);
                    if (oh.ContainsKey("LogoHeightMm") && oh["LogoHeightMm"] != null)
                    {
                        int lmm;
                        if (int.TryParse(oh["LogoHeightMm"].ToString(), out lmm) && lmm >= 4 && lmm <= 50) _settings.OfficeHeader.LogoHeightMm = lmm;
                    }
                    if (oh.ContainsKey("FontSize") && oh["FontSize"] != null)
                    {
                        int fsz;
                        if (int.TryParse(oh["FontSize"].ToString(), out fsz) && fsz >= 5 && fsz <= 72) _settings.OfficeHeader.FontSize = fsz;
                    }
                    if (oh.ContainsKey("LayoutMode") && oh["LayoutMode"] != null) _settings.OfficeHeader.LayoutMode = oh["LayoutMode"].ToString();
                    if (oh.ContainsKey("CompanyName") && oh["CompanyName"] != null) _settings.OfficeHeader.CompanyName = oh["CompanyName"].ToString();
                    if (oh.ContainsKey("DocCode") && oh["DocCode"] != null) _settings.OfficeHeader.DocCode = oh["DocCode"].ToString();
                    if (oh.ContainsKey("SubCode") && oh["SubCode"] != null) _settings.OfficeHeader.SubCode = oh["SubCode"].ToString();
                    if (oh.ContainsKey("AccentHex") && oh["AccentHex"] != null) _settings.OfficeHeader.AccentHex = oh["AccentHex"].ToString();
                    if (oh.ContainsKey("AllowWrap") && oh["AllowWrap"] != null) _settings.OfficeHeader.AllowWrap = Convert.ToBoolean(oh["AllowWrap"]);
                    if (oh.ContainsKey("MaxCharsPerLine") && oh["MaxCharsPerLine"] != null)
                    {
                        int mcpl;
                        if (int.TryParse(oh["MaxCharsPerLine"].ToString(), out mcpl))
                        {
                            if (mcpl < 12) mcpl = 12;
                            if (mcpl > 120) mcpl = 120;
                            _settings.OfficeHeader.MaxCharsPerLine = mcpl;
                        }
                    }
                    if (oh.ContainsKey("ActivePresetId") && oh["ActivePresetId"] != null) _settings.OfficeHeader.ActivePresetId = oh["ActivePresetId"].ToString();
                    if (oh.ContainsKey("SavedPresets") && oh["SavedPresets"] != null)
                    {
                        try
                        {
                            string presetsJson = _json.Serialize(oh["SavedPresets"]);
                            List<HeaderPreset> parsed = _json.Deserialize<List<HeaderPreset>>(presetsJson);
                            if (parsed != null) _settings.OfficeHeader.SavedPresets = parsed;
                        }
                        catch { }
                    }
                }
            }
            Dictionary<string, object> po = null;
            if (msg.ContainsKey("printOptions") && msg["printOptions"] != null) po = msg["printOptions"] as Dictionary<string, object>;
            else if (s.ContainsKey("PrintOptions") && s["PrintOptions"] != null) po = s["PrintOptions"] as Dictionary<string, object>;
            if (po != null)
            {
                if (_settings.PrintOptions == null) _settings.PrintOptions = new CadPrintOptions();
                if (po.ContainsKey("PaperSize") && po["PaperSize"] != null) _settings.PrintOptions.PaperSize = po["PaperSize"].ToString();
                if (po.ContainsKey("Orientation") && po["Orientation"] != null) _settings.PrintOptions.Orientation = po["Orientation"].ToString();
                if (po.ContainsKey("ColorMode") && po["ColorMode"] != null) _settings.PrintOptions.ColorMode = po["ColorMode"].ToString();
                if (po.ContainsKey("Quality") && po["Quality"] != null) _settings.PrintOptions.Quality = po["Quality"].ToString();
                if (po.ContainsKey("PlotArea") && po["PlotArea"] != null) _settings.PrintOptions.PlotArea = po["PlotArea"].ToString();
                if (po.ContainsKey("ExcelScaleMode") && po["ExcelScaleMode"] != null) _settings.PrintOptions.ExcelScaleMode = po["ExcelScaleMode"].ToString();
                if (po.ContainsKey("ExcelZoomPercent") && po["ExcelZoomPercent"] != null)
                {
                    int zp;
                    if (int.TryParse(po["ExcelZoomPercent"].ToString(), out zp) && zp >= 20 && zp <= 200) _settings.PrintOptions.ExcelZoomPercent = zp;
                }
                if (po.ContainsKey("MarginTopMm") && po["MarginTopMm"] != null) _settings.PrintOptions.MarginTopMm = ParseDoubleSafe(po["MarginTopMm"], 12.0);
                if (po.ContainsKey("MarginBottomMm") && po["MarginBottomMm"] != null) _settings.PrintOptions.MarginBottomMm = ParseDoubleSafe(po["MarginBottomMm"], 12.0);
                if (po.ContainsKey("MarginLeftMm") && po["MarginLeftMm"] != null) _settings.PrintOptions.MarginLeftMm = ParseDoubleSafe(po["MarginLeftMm"], 10.0);
                if (po.ContainsKey("MarginRightMm") && po["MarginRightMm"] != null) _settings.PrintOptions.MarginRightMm = ParseDoubleSafe(po["MarginRightMm"], 10.0);
                if (po.ContainsKey("CenterHorizontally") && po["CenterHorizontally"] != null) _settings.PrintOptions.CenterHorizontally = Convert.ToBoolean(po["CenterHorizontally"]);
                if (po.ContainsKey("FitToPaper") && po["FitToPaper"] != null) _settings.PrintOptions.FitToPaper = Convert.ToBoolean(po["FitToPaper"]);
                if (po.ContainsKey("CenterPlot") && po["CenterPlot"] != null) _settings.PrintOptions.CenterPlot = Convert.ToBoolean(po["CenterPlot"]);
            }
        }

        private static double ParseDoubleSafe(object val, double fallback)
        {
            double d;
            if (val != null && double.TryParse(val.ToString(), System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, out d) && d >= 0 && d <= 80)
            {
                return d;
            }
            return fallback;
        }

        public static List<string> ParseExcludeLayers(object rawValue)
        {
            if (rawValue == null || (rawValue is string)) return null;
            System.Collections.IEnumerable arr = rawValue as System.Collections.IEnumerable;
            if (arr == null) return null;

            List<string> ex = new List<string>();
            foreach (object item in arr)
            {
                if (item != null)
                {
                    string val = item.ToString().Trim();
                    if (val.Length > 0 && !ex.Contains(val))
                    {
                        ex.Add(val);
                    }
                }
            }
            return ex;
        }

        private bool HasStagedDxfs()
        {
            for (int i = 0; i < _jobs.Count; i++)
            {
                if (!string.IsNullOrEmpty(_jobs[i].TempDxfPath) && File.Exists(_jobs[i].TempDxfPath))
                {
                    return true;
                }
            }
            return false;
        }

        private static string BuildExtractKey(StudioSettings s)
        {
            string ex = (s.ExcludeLayers != null) ? string.Join("|", s.ExcludeLayers.ToArray()) : "";
            return ex + "::" + s.ExcludeRegexEnabled + "::" + (s.DoNotTranslateList ?? "");
        }

        private static void RemoveIgnoreCase(List<string> list, string target)
        {
            if (list == null || target == null) return;
            for (int i = list.Count - 1; i >= 0; i--)
            {
                if (string.Equals((list[i] ?? "").Trim(), target, StringComparison.OrdinalIgnoreCase))
                {
                    list.RemoveAt(i);
                }
            }
        }

        private void ReapplyShieldOnly()
        {
            for (int i = 0; i < _uniqueItems.Count; i++)
            {
                UniqueTranslationItem u = _uniqueItems[i];
                if (!string.IsNullOrWhiteSpace(u.TranslatedProtected))
                {
                    _tm.Put(u.SourceProtected, _settings.TargetLang, u.TranslatedProtected);
                }
            }
            _tm.Save();

            _uniqueItems.Clear();
            _uniqueById.Clear();
            _shieldAnalysis = TitleBlockShield.AnalyzeAndFilter(_allScannedOccurrences, _jobs, _settings);
            _occurrences = _shieldAnalysis.ActiveOccurrences;

            for (int i = 0; i < _jobs.Count; i++)
            {
                CadFileJob job = _jobs[i];
                if (job.Status == "done" || job.Status == "error") continue;
                int activeInJob = 0;
                int shieldedInJob = 0;
                for (int k = 0; k < _allScannedOccurrences.Count; k++)
                {
                    ExtractedOccurrence occ = _allScannedOccurrences[k];
                    if (occ.FileId != job.Id) continue;
                    if (occ.ShieldStatus == "shielded") shieldedInJob++;
                    else activeInJob++;
                }
                job.TranslatableCount = activeInJob;
                job.Status = "scanned";
                job.StageMessage = string.Format("{0} to translate / {1} shielded", activeInJob, shieldedInJob);
            }

            BuildUniqueItemsAndBatches();
        }

        private void ReExtractFromStagedDxfs()
        {
            // Preserve any existing in-memory translations/edits into TM before re-extracting
            for (int i = 0; i < _uniqueItems.Count; i++)
            {
                UniqueTranslationItem u = _uniqueItems[i];
                if (!string.IsNullOrWhiteSpace(u.TranslatedProtected))
                {
                    _tm.Put(u.SourceProtected, _settings.TargetLang, u.TranslatedProtected);
                }
            }
            _tm.Save();

            _allScannedOccurrences.Clear();
            _occurrences.Clear();
            _uniqueItems.Clear();
            _uniqueById.Clear();
            HashSet<string> allLayers = new HashSet<string>(_discoveredLayers, StringComparer.OrdinalIgnoreCase);

            for (int i = 0; i < _jobs.Count; i++)
            {
                CadFileJob job = _jobs[i];
                try
                {
                    if (OfficeComEngine.IsOfficeExtension(job.Extension))
                    {
                        OfficeScanResult osr;
                        if (OfficeComEngine.IsExcelExtension(job.Extension))
                        {
                            osr = OfficeComEngine.IsExcelAvailable()
                                ? OfficeComEngine.ScanExcelCom(job.Path, job.Id, _settings)
                                : OfficeExcelEngine.ScanXlsx(job.Path, job.Id, _settings);
                        }
                        else
                        {
                            osr = OfficeComEngine.IsWordAvailable()
                                ? OfficeComEngine.ScanWordCom(job.Path, job.Id, _settings)
                                : OfficeWordEngine.ScanDocx(job.Path, job.Id, _settings);
                        }
                        job.EntityCount = osr.TotalTextUnits;
                        job.TranslatableCount = osr.Occurrences.Count;
                        job.Layers = osr.PartNames;
                        _allScannedOccurrences.AddRange(osr.Occurrences);
                        if (job.Status != "done")
                        {
                            job.Status = "scanned";
                            job.StageMessage = string.Format("{0} translatable / {1} text units", osr.Occurrences.Count, osr.TotalTextUnits);
                        }
                        continue;
                    }

                    if (string.IsNullOrEmpty(job.TempDxfPath) || !File.Exists(job.TempDxfPath)) continue;
                    DxfScanResult scan = DxfEngine.ScanDxf(job.TempDxfPath, job.Id, _settings);
                    job.EntityCount = scan.TotalTextEntities;
                    job.TranslatableCount = scan.Occurrences.Count;
                    job.Layers = scan.DiscoveredLayers;
                    for (int l = 0; l < scan.DiscoveredLayers.Count; l++)
                    {
                        allLayers.Add(scan.DiscoveredLayers[l]);
                    }
                    _allScannedOccurrences.AddRange(scan.Occurrences);
                    if (job.Status != "done")
                    {
                        job.Status = "scanned";
                        job.StageMessage = string.Format("{0} translatable / {1} text entities", scan.Occurrences.Count, scan.TotalTextEntities);
                    }
                }
                catch (Exception ex)
                {
                    job.Status = "error";
                    job.StageMessage = ex.Message;
                }
            }

            List<string> sortedLayers = new List<string>(allLayers);
            sortedLayers.Sort(StringComparer.OrdinalIgnoreCase);
            _discoveredLayers = sortedLayers;

            ReapplyShieldOnly();
        }

        private async Task ScanAndPrepareQueueAsync()
        {
            if (_jobs.Count == 0)
            {
                AddLog("No CAD files in queue.");
                return;
            }

            PauseAutoQueue("Rescanning queue...");
            _allScannedOccurrences.Clear();
            _occurrences.Clear();
            _shieldAnalysis = null;
            _uniqueItems.Clear();
            _uniqueById.Clear();
            HashSet<string> allLayers = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            string workRoot = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "LeonardoEngineerStudio",
                "staging");
            Directory.CreateDirectory(workRoot);

            AddLog("Scanning " + _jobs.Count + " CAD file(s)...");
            PushStateToUi();

            await Task.Run(delegate
            {
                for (int i = 0; i < _jobs.Count; i++)
                {
                    CadFileJob job = _jobs[i];
                    try
                    {
                        if (OfficeComEngine.IsOfficeExtension(job.Extension))
                        {
                            job.Status = "scanning";
                            string engineLabel = OfficeComEngine.IsExcelExtension(job.Extension)
                                ? (OfficeComEngine.IsExcelAvailable() ? "Excel COM" : "OpenXML")
                                : (OfficeComEngine.IsWordAvailable() ? "Word COM" : "OpenXML");
                            job.StageMessage = "Scanning " + job.Extension.ToUpperInvariant() + " via " + engineLabel + "...";
                            BeginInvoke((Action)PushStateToUi);

                            OfficeScanResult osr;
                            if (OfficeComEngine.IsExcelExtension(job.Extension))
                            {
                                osr = OfficeComEngine.IsExcelAvailable()
                                    ? OfficeComEngine.ScanExcelCom(job.Path, job.Id, _settings)
                                    : OfficeExcelEngine.ScanXlsx(job.Path, job.Id, _settings);
                            }
                            else
                            {
                                osr = OfficeComEngine.IsWordAvailable()
                                    ? OfficeComEngine.ScanWordCom(job.Path, job.Id, _settings)
                                    : OfficeWordEngine.ScanDocx(job.Path, job.Id, _settings);
                            }
                            job.EntityCount = osr.TotalTextUnits;
                            job.TranslatableCount = osr.Occurrences.Count;
                            job.Layers = osr.PartNames;
                            _allScannedOccurrences.AddRange(osr.Occurrences);
                            job.Status = "scanned";
                            job.StageMessage = string.Format("{0} translatable / {1} text units", osr.Occurrences.Count, osr.TotalTextUnits);
                            continue;
                        }

                        string dxfPath = job.Path;
                        if (job.Extension == ".dwg")
                        {
                            job.Status = "converting_dxf";
                            job.StageMessage = "DWG -> DXF via " + _converter.DisplayName;
                            BeginInvoke((Action)PushStateToUi);

                            string tempDxf = Path.Combine(workRoot, job.Id + "_" + Path.GetFileNameWithoutExtension(job.FileName) + ".dxf");
                            bool ok = CadConverter.ConvertDwgToDxf(job.Path, tempDxf, _converter, delegate(string m) { AddLogSafe(m); });
                            if (!ok)
                            {
                                job.Status = "error";
                                job.StageMessage = "DWG -> DXF failed";
                                continue;
                            }
                            dxfPath = tempDxf;
                        }

                        job.TempDxfPath = dxfPath;
                        job.Status = "scanning";
                        job.StageMessage = "Extracting DXF text entities...";
                        BeginInvoke((Action)PushStateToUi);

                        DxfScanResult scan = DxfEngine.ScanDxf(dxfPath, job.Id, _settings);
                        job.EntityCount = scan.TotalTextEntities;
                        job.TranslatableCount = scan.Occurrences.Count;
                        job.Layers = scan.DiscoveredLayers;
                        for (int l = 0; l < scan.DiscoveredLayers.Count; l++)
                        {
                            allLayers.Add(scan.DiscoveredLayers[l]);
                        }
                        _allScannedOccurrences.AddRange(scan.Occurrences);

                        job.Status = "scanned";
                        job.StageMessage = string.Format("{0} translatable / {1} text entities", scan.Occurrences.Count, scan.TotalTextEntities);
                    }
                    catch (Exception ex)
                    {
                        job.Status = "error";
                        job.StageMessage = ex.Message;
                    }
                }
            });

            List<string> sortedLayers = new List<string>(allLayers);
            sortedLayers.Sort(StringComparer.OrdinalIgnoreCase);
            _discoveredLayers = sortedLayers;

            _shieldAnalysis = TitleBlockShield.AnalyzeAndFilter(_allScannedOccurrences, _jobs, _settings);
            _occurrences = _shieldAnalysis.ActiveOccurrences;

            BuildUniqueItemsAndBatches();

            int cachedCount = 0;
            for (int i = 0; i < _uniqueItems.Count; i++)
            {
                if (_uniqueItems[i].Status == "cached") cachedCount++;
            }

            AddLog(string.Format(
                "Scan complete: {0} active occurrences ({1} title-block lines shielded, {2} exceptions) -> {3} unique strings ({4} cached, {5} file batch(es)).",
                _occurrences.Count, _shieldAnalysis.ShieldedItems.Count, _shieldAnalysis.ExceptionItems.Count,
                _uniqueItems.Count, cachedCount, _pendingBatches.Count));
            PushStateToUi();
        }

        private void BuildUniqueItemsAndBatches()
        {
            Dictionary<string, UniqueTranslationItem> dedup = new Dictionary<string, UniqueTranslationItem>(StringComparer.Ordinal);
            string sessionPrefix = Guid.NewGuid().ToString("N").Substring(0, 3).ToUpperInvariant();
            int counter = 1;

            for (int i = 0; i < _occurrences.Count; i++)
            {
                ExtractedOccurrence occ = _occurrences[i];
                UniqueTranslationItem item;
                if (!dedup.TryGetValue(occ.ProtectedText, out item))
                {
                    item = new UniqueTranslationItem();
                    item.Id = string.Format("{0}_{1:D4}", sessionPrefix, counter);
                    counter++;
                    item.SourceProtected = occ.ProtectedText;
                    item.SourceDisplay = TextProtector.ToDisplayPreview(occ.ProtectedText);
                    item.OccurrencesCount = 1;
                    item.SampleLayers.Add(occ.Layer);

                    string cached;
                    if (_tm.TryGet(occ.ProtectedText, _settings.TargetLang, out cached))
                    {
                        item.TranslatedProtected = cached;
                        item.Status = "cached";
                    }
                    else
                    {
                        item.Status = "pending";
                    }

                    dedup[occ.ProtectedText] = item;
                    _uniqueItems.Add(item);
                    _uniqueById[item.Id] = item;
                }
                else
                {
                    item.OccurrencesCount++;
                    if (!item.SampleLayers.Contains(occ.Layer) && item.SampleLayers.Count < 4)
                    {
                        item.SampleLayers.Add(occ.Layer);
                    }
                }
                occ.UniqueItemId = item.Id;
            }

            RebuildPendingBatches();
        }

        public static List<FileBatch> BuildFileBatches(
            List<CadFileJob> jobs,
            List<ExtractedOccurrence> occurrences,
            Dictionary<string, UniqueTranslationItem> uniqueById)
        {
            List<FileBatch> batches = new List<FileBatch>();
            HashSet<string> assignedUniqueIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            for (int j = 0; j < jobs.Count; j++)
            {
                CadFileJob job = jobs[j];
                List<UniqueTranslationItem> fileItems = new List<UniqueTranslationItem>();

                for (int k = 0; k < occurrences.Count; k++)
                {
                    ExtractedOccurrence occ = occurrences[k];
                    if (occ.FileId != job.Id) continue;
                    if (string.IsNullOrEmpty(occ.UniqueItemId)) continue;
                    if (assignedUniqueIds.Contains(occ.UniqueItemId)) continue;

                    UniqueTranslationItem item;
                    if (uniqueById.TryGetValue(occ.UniqueItemId, out item))
                    {
                        if (item.Status == "pending" || item.Status == "error")
                        {
                            assignedUniqueIds.Add(item.Id);
                            fileItems.Add(item);
                        }
                    }
                }

                if (fileItems.Count > 0)
                {
                    FileBatch fb = new FileBatch();
                    fb.FileId = job.Id;
                    fb.FileName = job.FileName;
                    fb.Items = fileItems;
                    batches.Add(fb);
                }
                else if (job.Status == "scanned")
                {
                    job.Status = "translated";
                    job.StageMessage = "All strings cached / ready to export";
                }
            }

            return batches;
        }

        private void RebuildPendingBatches()
        {
            _pendingBatches.Clear();
            _currentBatchIndex = 0;
            _currentBatchRetry = 0;
            _pendingBatches = BuildFileBatches(_jobs, _occurrences, _uniqueById);
        }

        private FileBatch GetCurrentBatch()
        {
            if (_pendingBatches.Count == 0)
            {
                RebuildPendingBatches();
            }
            if (_currentBatchIndex >= 0 && _currentBatchIndex < _pendingBatches.Count)
            {
                return _pendingBatches[_currentBatchIndex];
            }
            return null;
        }

        private async Task RunFullPipelineAsync()
        {
            if (_jobs.Count == 0)
            {
                AddLog("Chưa có file nào trong hàng đợi.");
                return;
            }

            _fullPipelineRunning = true;
            _autoExportAfterQueue = _settings.AutoExportAfterTranslate;
            PushStateToUi();

            bool needsScan = (_allScannedOccurrences.Count == 0);
            if (!needsScan)
            {
                for (int i = 0; i < _jobs.Count; i++)
                {
                    if (_jobs[i].Status == "pending") { needsScan = true; break; }
                }
            }

            if (needsScan)
            {
                await ScanAndPrepareQueueAsync();
                _fullPipelineRunning = true;
                _autoExportAfterQueue = _settings.AutoExportAfterTranslate;
            }

            RebuildPendingBatches();
            if (_pendingBatches.Count > 0)
            {
                StartAutoQueue(false);
                return;
            }

            RunLayoutAuditNow(false);
            if (_settings.AutoExportAfterTranslate)
            {
                await ExportAllDrawingsAsync();
            }
            _fullPipelineRunning = false;
            _autoExportAfterQueue = false;
            AddLog("Auto Run Pipeline hoàn tất!");
            PushStateToUi();
        }

        private void StartAutoQueue(bool isShortenMode)
        {
            if (!isShortenMode)
            {
                _isAiShortenBatch = false;
                RebuildPendingBatches();
            }
            if (_pendingBatches.Count == 0)
            {
                AddLog("All unique strings are already translated or cached! Click Export All.");
                UpdateBridgeStatus("All batches complete!");
                PushStateToUi();
                return;
            }

            _autoQueueRunning = true;
            _btnAutoQueue.Text = "⏸ Pause";
            _btnAutoQueue.BackColor = Color.FromArgb(217, 119, 6);
            _btnAutoQueue.ForeColor = HgRecessed;
            _btnAutoQueue.FlatAppearance.BorderColor = HgGoldBright;
            _btnAutoQueue.FlatAppearance.MouseOverBackColor = HgGoldBright;
            _waitingForReply = false;
            AddLog(string.Format("Starting Auto Queue on {0} ({1} batch(es)).", _activeProvider, _pendingBatches.Count));
            PushStateToUi();

            BeginInvoke((Action)(async delegate
            {
                await InjectCurrentBatchAsync(true);
            }));
        }

        private void PauseAutoQueue(string reason)
        {
            _autoQueueRunning = false;
            _fullPipelineRunning = false;
            _autoExportAfterQueue = false;
            _waitingForReply = false;
            _pollTimer.Stop();
            _btnAutoQueue.Text = "▶ Run All";
            _btnAutoQueue.BackColor = HgGold;
            _btnAutoQueue.ForeColor = HgRecessed;
            _btnAutoQueue.FlatAppearance.BorderColor = HgGoldBright;
            _btnAutoQueue.FlatAppearance.MouseOverBackColor = HgGoldBright;
            if (!string.IsNullOrEmpty(reason))
            {
                UpdateBridgeStatus(reason);
                AddLog(reason);
            }
            PushStateToUi();
        }

        private void SetJobStatus(string fileId, string status, string stageMessage)
        {
            for (int i = 0; i < _jobs.Count; i++)
            {
                if (_jobs[i].Id == fileId)
                {
                    if (_jobs[i].Status != "done")
                    {
                        _jobs[i].Status = status;
                        _jobs[i].StageMessage = stageMessage;
                    }
                    break;
                }
            }
        }

        private static List<string> ExtractExpectedIdSamples(FileBatch batch)
        {
            List<string> ids = new List<string>();
            if (batch == null || batch.Items == null || batch.Items.Count == 0) return ids;
            for (int i = 0; i < batch.Items.Count && i < 4; i++)
            {
                if (!string.IsNullOrEmpty(batch.Items[i].Id)) ids.Add(batch.Items[i].Id);
            }
            string lastId = batch.Items[batch.Items.Count - 1].Id;
            if (!string.IsNullOrEmpty(lastId) && !ids.Contains(lastId)) ids.Add(lastId);
            return ids;
        }

        private async Task InjectCurrentBatchAsync(bool autoSend)
        {
            FileBatch batch = GetCurrentBatch();
            if (batch == null || batch.Items == null || batch.Items.Count == 0)
            {
                PauseAutoQueue("All files translated!");
                return;
            }

            SiteAdapterConfig adapter = GetActiveAdapter();
            WebView2 aiView = GetActiveAiView();
            if (adapter == null || aiView == null || aiView.CoreWebView2 == null)
            {
                PauseAutoQueue("Active AI WebView is not ready.");
                return;
            }

            try { aiView.Focus(); } catch { }

            string prompt = _isAiShortenBatch && _layoutAudit != null
                ? LayoutBeautifier.BuildAiShortenPrompt(_layoutAudit.Issues, _uniqueById, _settings.TargetLang)
                : PromptComposer.BuildBatchPrompt(batch.Items, _settings, _currentBatchIndex + 1, _pendingBatches.Count, batch.FileName);
            UpdateBridgeStatus(string.Format("Injecting {0} ({1}/{2}, {3} items) into {4}...",
                batch.FileName, _currentBatchIndex + 1, _pendingBatches.Count, batch.Items.Count, adapter.name));

            List<string> expectedIds = ExtractExpectedIdSamples(batch);

            // Snapshot assistant turn counts & signature before sending
            Dictionary<string, object> snap = await ReadPollSnapshotAsync(aiView, adapter, expectedIds);
            string prevCode = (snap != null && snap.ContainsKey("lastCode") && snap["lastCode"] != null) ? snap["lastCode"].ToString() : "";
            _lastCapturedSignature = ComputeSha256(prevCode);
            _beforeAssistantCount = (snap != null && snap.ContainsKey("assistantCount") && snap["assistantCount"] != null) ? Convert.ToInt32(snap["assistantCount"]) : 0;
            _beforeCodeCount = (snap != null && snap.ContainsKey("codeCount") && snap["codeCount"] != null) ? Convert.ToInt32(snap["codeCount"]) : 0;
            _beforeCopyBtnCount = (snap != null && snap.ContainsKey("copyBtnCount") && snap["copyBtnCount"] != null) ? Convert.ToInt32(snap["copyBtnCount"]) : 0;
            _pendingStableSig = "";
            _stableTicks = 0;
            _lastCopyTryUtc = DateTime.MinValue;

            string script = BuildInjectScript(adapter, prompt, autoSend);
            string rawRes = await aiView.CoreWebView2.ExecuteScriptAsync(script);
            Dictionary<string, object> res = ParseScriptResult(rawRes);

            if (res != null && res.ContainsKey("challenge") && Convert.ToBoolean(res["challenge"]))
            {
                PauseAutoQueue("Login / verification detected in " + adapter.name + ". Please complete it in the browser, then resume.");
                return;
            }
            if (res == null || !res.ContainsKey("ok") || !Convert.ToBoolean(res["ok"]))
            {
                string err = (res != null && res.ContainsKey("error")) ? res["error"].ToString() : "Editor selector not found";
                try { Clipboard.SetText(prompt); } catch { }
                PauseAutoQueue("Could not auto-inject (" + err + "). Prompt copied to clipboard — paste in chat, send, then click Capture Reply.");
                return;
            }

            if (autoSend)
            {
                // Verify submission actually fired (composer cleared or generating started); if still stuck in draft, trigger send retry once
                bool submitted = false;
                for (int w = 0; w < 6; w++)
                {
                    await Task.Delay(550);
                    Dictionary<string, object> chk = await ReadPollSnapshotAsync(aiView, adapter, expectedIds);
                    if (chk != null)
                    {
                        bool genNow = chk.ContainsKey("generating") && Convert.ToBoolean(chk["generating"]);
                        int draftLen = chk.ContainsKey("composerLen") && chk["composerLen"] != null ? Convert.ToInt32(chk["composerLen"]) : 0;
                        int asstNow = chk.ContainsKey("assistantCount") && chk["assistantCount"] != null ? Convert.ToInt32(chk["assistantCount"]) : 0;
                        if (genNow || draftLen < 12 || asstNow > _beforeAssistantCount)
                        {
                            submitted = true;
                            break;
                        }
                        if (w == 3)
                        {
                            // Retry send click once cleanly if composer still holds the injected draft
                            await aiView.CoreWebView2.ExecuteScriptAsync(BuildClickSendOnlyScript(adapter));
                        }
                    }
                }
                if (!submitted)
                {
                    AddLog("Notice: Auto-send check timed out for " + batch.FileName + "; continuing to watch for reply (you can press Enter in chat if draft is still visible).");
                }
            }

            SetJobStatus(batch.FileId, "translating", string.Format("Translating via {0} ({1} items)...", adapter.name, batch.Items.Count));
            PushStateToUi();

            if (autoSend)
            {
                _waitingForReply = true;
                _batchSentAtUtc = DateTime.UtcNow;
                _pollTimer.Start();
                UpdateBridgeStatus(string.Format("Waiting for {0} reply ({1}, {2}/{3})...", adapter.name, batch.FileName, _currentBatchIndex + 1, _pendingBatches.Count));
            }
            else
            {
                UpdateBridgeStatus(string.Format("Injected {0} ({1} items) into input box.", batch.FileName, batch.Items.Count));
            }
        }

        private async void PollTimer_Tick(object sender, EventArgs e)
        {
            if (!_autoQueueRunning || !_waitingForReply || _pollBusy) return;
            _pollBusy = true;
            try
            {
                SiteAdapterConfig adapter = GetActiveAdapter();
                WebView2 aiView = GetActiveAiView();
                if (adapter == null || aiView == null || aiView.CoreWebView2 == null) return;

                if ((DateTime.UtcNow - _batchSentAtUtc).TotalSeconds < 2.0)
                {
                    return;
                }

                if ((DateTime.UtcNow - _batchSentAtUtc).TotalSeconds > 600)
                {
                    PauseAutoQueue("Timed out waiting for AI reply (10m). Check the WebView and click Capture Reply or Resume.");
                    return;
                }

                FileBatch activeBatch = GetCurrentBatch();
                if (activeBatch == null) return;
                List<string> expectedIds = ExtractExpectedIdSamples(activeBatch);

                Dictionary<string, object> info = await ReadPollSnapshotAsync(aiView, adapter, expectedIds);
                if (info == null) return;

                if (info.ContainsKey("challenge") && Convert.ToBoolean(info["challenge"]))
                {
                    PauseAutoQueue("Verification/Login prompt detected in WebView. Please handle it directly and resume.");
                    return;
                }

                bool generating = info.ContainsKey("generating") && Convert.ToBoolean(info["generating"]);
                int assistantCount = (info.ContainsKey("assistantCount") && info["assistantCount"] != null) ? Convert.ToInt32(info["assistantCount"]) : 0;
                int codeCount = (info.ContainsKey("codeCount") && info["codeCount"] != null) ? Convert.ToInt32(info["codeCount"]) : 0;
                int copyBtnCount = (info.ContainsKey("copyBtnCount") && info["copyBtnCount"] != null) ? Convert.ToInt32(info["copyBtnCount"]) : 0;
                string codeText = info.ContainsKey("lastCode") && info["lastCode"] != null ? info["lastCode"].ToString() : "";

                UpdateBridgeStatus(string.Format("Waiting {0} ({1}/{2}) | gen={3} turns={4} code={5}",
                    adapter.name, _currentBatchIndex + 1, _pendingBatches.Count,
                    generating ? "yes" : "no", assistantCount, codeCount));

                if (generating)
                {
                    _pendingStableSig = "";
                    _stableTicks = 0;
                    return;
                }

                bool isNewTurn = (assistantCount > _beforeAssistantCount) ||
                                 (codeCount > _beforeCodeCount) ||
                                 (copyBtnCount > _beforeCopyBtnCount);

                bool hasExpected = !string.IsNullOrWhiteSpace(codeText) &&
                                   PromptComposer.ContainsAnyExpectedId(codeText, activeBatch.Items);

                // If DOM didn't expose full JSON yet after generation stopped, trigger Copy fallback inside newest assistant turn!
                double elapsedSec = (DateTime.UtcNow - _batchSentAtUtc).TotalSeconds;
                if (!hasExpected && (isNewTurn || elapsedSec >= 7.0) &&
                    (DateTime.UtcNow - _lastCopyTryUtc).TotalSeconds >= 5.0)
                {
                    _lastCopyTryUtc = DateTime.UtcNow;
                    string clipText = await TryCopyLatestAssistantReplyAsync(aiView, adapter);
                    if (!string.IsNullOrWhiteSpace(clipText) &&
                        PromptComposer.ContainsAnyExpectedId(clipText, activeBatch.Items))
                    {
                        _waitingForReply = false;
                        _pollTimer.Stop();
                        await ProcessCapturedTextAsync(clipText, true);
                        return;
                    }
                }

                // Capture as soon as current batch IDs match & stay stable (do not require assistantCount bump because batches share unique per-scan IDs)
                string sig = ComputeSha256(codeText);
                if (hasExpected && sig != _lastCapturedSignature)
                {
                    if (sig == _pendingStableSig)
                    {
                        _stableTicks++;
                    }
                    else
                    {
                        _pendingStableSig = sig;
                        _stableTicks = 1;
                    }

                    if (_stableTicks >= 2)
                    {
                        _waitingForReply = false;
                        _pollTimer.Stop();
                        await ProcessCapturedTextAsync(codeText, true);
                    }
                }
            }
            catch
            {
            }
            finally
            {
                _pollBusy = false;
            }
        }

        private async Task CaptureReplyFromActiveAiAsync(bool fromAutoLoop)
        {
            SiteAdapterConfig adapter = GetActiveAdapter();
            WebView2 aiView = GetActiveAiView();
            if (adapter == null || aiView == null || aiView.CoreWebView2 == null) return;

            FileBatch activeBatch = GetCurrentBatch();
            List<string> expectedIds = ExtractExpectedIdSamples(activeBatch);
            Dictionary<string, object> info = await ReadPollSnapshotAsync(aiView, adapter, expectedIds);
            string codeText = (info != null && info.ContainsKey("lastCode") && info["lastCode"] != null) ? info["lastCode"].ToString() : "";

            bool valid = !string.IsNullOrWhiteSpace(codeText) &&
                         (activeBatch == null || PromptComposer.ContainsAnyExpectedId(codeText, activeBatch.Items));

            if (!valid)
            {
                string clipText = await TryCopyLatestAssistantReplyAsync(aiView, adapter);
                if (!string.IsNullOrWhiteSpace(clipText))
                {
                    codeText = clipText;
                    valid = true;
                }
            }

            if (!valid || string.IsNullOrWhiteSpace(codeText))
            {
                AddLog("No complete JSON reply block found yet in " + adapter.name + ". You can click Copy in chat and Paste JSON.");
                return;
            }
            _waitingForReply = false;
            _pollTimer.Stop();
            await ProcessCapturedTextAsync(codeText, fromAutoLoop);
        }

        private async Task ProcessCapturedTextAsync(string rawText, bool continueAutoQueue)
        {
            FileBatch batch = GetCurrentBatch();
            if (batch == null || batch.Items == null || batch.Items.Count == 0) return;

            Dictionary<string, string> parsed = PromptComposer.ParseAiJsonResponse(rawText);
            if (parsed.Count == 0)
            {
                if (continueAutoQueue && _currentBatchRetry < 1)
                {
                    _currentBatchRetry++;
                    AddLog("AI reply did not contain valid JSON; retrying file batch once...");
                    await Task.Delay(1500);
                    await InjectCurrentBatchAsync(true);
                    return;
                }
                PauseAutoQueue("Reply had no parseable JSON. Inspect the chat or use Paste JSON.");
                return;
            }

            int applied = 0;
            int missing = 0;
            int tokenWarnings = 0;

            for (int i = 0; i < batch.Items.Count; i++)
            {
                UniqueTranslationItem item = batch.Items[i];
                string tr;
                if (parsed.TryGetValue(item.Id, out tr) && !string.IsNullOrWhiteSpace(tr))
                {
                    string dummyRestored;
                    string warn;
                    Dictionary<string, string> sampleMap = FindSampleTokenMap(item.Id);
                    bool tokensOk = TextProtector.ValidateAndRestore(tr, sampleMap, out dummyRestored, out warn);
                    item.TranslatedProtected = tr.Trim();
                    item.Status = tokensOk ? "translated" : "error";
                    item.Warning = warn;
                    if (!tokensOk) tokenWarnings++;

                    _tm.Put(item.SourceProtected, _settings.TargetLang, item.TranslatedProtected);
                    applied++;
                }
                else
                {
                    missing++;
                }
            }

            _tm.Save();
            SetJobStatus(batch.FileId, missing == 0 ? "translated" : "warning",
                string.Format("Translated {0}/{1} items ({2} warning)", applied, batch.Items.Count, tokenWarnings));
            AddLog(string.Format("File {0}/{1} ({2}) captured: {3} applied, {4} missing, {5} token warning(s).",
                _currentBatchIndex + 1, _pendingBatches.Count, batch.FileName, applied, missing, tokenWarnings));
            PushStateToUi();

            if (continueAutoQueue && _autoQueueRunning)
            {
                _currentBatchIndex++;
                _currentBatchRetry = 0;
                if (_currentBatchIndex < _pendingBatches.Count)
                {
                    UpdateBridgeStatus("Cooldown 3s before next file...");
                    await Task.Delay(3000);
                    if (_autoQueueRunning)
                    {
                        await InjectCurrentBatchAsync(true);
                    }
                }
                else
                {
                    if (_isAiShortenBatch)
                    {
                        _isAiShortenBatch = false;
                        RunLayoutAuditNow(false);
                        PauseAutoQueue("Đã cập nhật bản dịch rút gọn từ AI!");
                        return;
                    }

                    bool shouldAutoExport = _autoExportAfterQueue;
                    RebuildPendingBatches();
                    if (_pendingBatches.Count == 0)
                    {
                        PauseAutoQueue("Tất cả file đã dịch xong!");
                        RunLayoutAuditNow(false);
                        if (shouldAutoExport)
                        {
                            AddLog("Auto Pipeline: Đang tự động xuất toàn bộ file hoàn chỉnh...");
                            await ExportAllDrawingsAsync();
                        }
                    }
                    else
                    {
                        PauseAutoQueue(string.Format("Finished pass; {0} file(s) still have missing/flagged items.", _pendingBatches.Count));
                    }
                }
            }
        }

        private Dictionary<string, string> FindSampleTokenMap(string uniqueItemId)
        {
            for (int i = 0; i < _occurrences.Count; i++)
            {
                if (_occurrences[i].UniqueItemId == uniqueItemId)
                {
                    return _occurrences[i].TokenMap;
                }
            }
            return new Dictionary<string, string>();
        }

        private void CopyCurrentBatchToClipboard()
        {
            FileBatch batch = GetCurrentBatch();
            if (batch == null || batch.Items == null || batch.Items.Count == 0)
            {
                AddLog("No pending file batch to copy.");
                return;
            }
            string prompt = PromptComposer.BuildBatchPrompt(batch.Items, _settings, _currentBatchIndex + 1, Math.Max(1, _pendingBatches.Count), batch.FileName);
            Clipboard.SetText(prompt);
            AddLog(string.Format("Copied {0} ({1}/{2}, {3} items) prompt to clipboard.",
                batch.FileName, _currentBatchIndex + 1, Math.Max(1, _pendingBatches.Count), batch.Items.Count));
            UpdateBridgeStatus("Prompt copied to clipboard.");
        }

        private async void PasteJsonFromClipboard()
        {
            try
            {
                if (!Clipboard.ContainsText())
                {
                    AddLog("Clipboard does not contain text.");
                    return;
                }
                string txt = Clipboard.GetText();
                await ProcessCapturedTextAsync(txt, false);
            }
            catch (Exception ex)
            {
                AddLog("Clipboard paste error: " + ex.Message);
            }
        }

        private async Task ExportAllDrawingsAsync()
        {
            if (_jobs.Count == 0)
            {
                AddLog("No drawings to export.");
                return;
            }

            string outDir = _settings.OutputDir;
            if (string.IsNullOrWhiteSpace(outDir))
            {
                outDir = Path.Combine(Path.GetDirectoryName(_jobs[0].Path), "LES_Translated");
                _settings.OutputDir = outDir;
            }
            Directory.CreateDirectory(outDir);

            AddLog("Exporting " + _jobs.Count + " file(s) to " + outDir + " ...");
            if (_settings.AutoBeautifyLayout && _layoutAudit == null)
            {
                _layoutAudit = LayoutBeautifier.AnalyzeTranslations(_uniqueItems, _occurrences);
            }
            PushStateToUi();

            int successCount = 0;
            await Task.Run(delegate
            {
                string stagingDir = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                    "LeonardoEngineerStudio",
                    "staging");
                Directory.CreateDirectory(stagingDir);

                for (int i = 0; i < _jobs.Count; i++)
                {
                    CadFileJob job = _jobs[i];
                    try
                    {
                        string baseName = Path.GetFileNameWithoutExtension(job.FileName);

                        // Office documents (.xls/.xlsx/.xlsm/.xlsb/.doc/.docx/.docm/.rtf)
                        if (OfficeComEngine.IsOfficeExtension(job.Extension))
                        {
                            job.Status = "patching";
                            job.StageMessage = "Exporting " + job.Extension.ToUpperInvariant() + " + Header...";
                            BeginInvoke((Action)PushStateToUi);

                            List<ExtractedOccurrence> fileOccs = new List<ExtractedOccurrence>();
                            for (int k = 0; k < _occurrences.Count; k++)
                            {
                                if (_occurrences[k].FileId == job.Id) fileOccs.Add(_occurrences[k]);
                            }
                            string dstOffice = Path.Combine(outDir, baseName + "_translated" + job.Extension);
                            int patched = 0;
                            if (OfficeComEngine.IsExcelExtension(job.Extension))
                            {
                                if (OfficeComEngine.IsExcelAvailable())
                                {
                                    patched = OfficeComEngine.PatchExcelCom(job.Path, dstOffice, fileOccs, _uniqueById, _settings, _settings.OfficeHeader, _settings.AutoBeautifyLayout);
                                }
                                else if (job.Extension == ".xlsx")
                                {
                                    patched = OfficeExcelEngine.PatchXlsx(job.Path, dstOffice, fileOccs, _uniqueById, _settings, _settings.OfficeHeader, _settings.AutoBeautifyLayout);
                                }
                                else
                                {
                                    throw new InvalidOperationException("Microsoft Excel is required for " + job.Extension);
                                }
                            }
                            else
                            {
                                if (OfficeComEngine.IsWordAvailable())
                                {
                                    patched = OfficeComEngine.PatchWordCom(job.Path, dstOffice, fileOccs, _uniqueById, _settings, _settings.OfficeHeader);
                                }
                                else if (job.Extension == ".docx")
                                {
                                    patched = OfficeWordEngine.PatchDocx(job.Path, dstOffice, fileOccs, _uniqueById, _settings, _settings.OfficeHeader, _settings.AutoBeautifyLayout);
                                }
                                else
                                {
                                    throw new InvalidOperationException("Microsoft Word is required for " + job.Extension);
                                }
                            }

                            job.OutputPath = dstOffice;
                            job.Status = "done";
                            string hdrTag = (_settings.OfficeHeader != null && _settings.OfficeHeader.Enabled) ? " + Header" : "";
                            job.StageMessage = string.Format("Exported {0} ({1} units{2})", job.Extension.ToUpperInvariant(), patched, hdrTag);
                            successCount++;
                            continue;
                        }

                        if (string.IsNullOrEmpty(job.TempDxfPath) || !File.Exists(job.TempDxfPath))
                        {
                            job.Status = "error";
                            job.StageMessage = "Missing scanned DXF; click Scan first.";
                            continue;
                        }

                        job.Status = "patching";
                        job.StageMessage = "Patching translated texts...";
                        BeginInvoke((Action)PushStateToUi);

                        Dictionary<int, string> patchMap = new Dictionary<int, string>();
                        List<DirectDwgPatchItem> directPatches = new List<DirectDwgPatchItem>();
                        for (int k = 0; k < _occurrences.Count; k++)
                        {
                            ExtractedOccurrence occ = _occurrences[k];
                            if (occ.FileId != job.Id) continue;

                            UniqueTranslationItem item;
                            if (_uniqueById.TryGetValue(occ.UniqueItemId, out item) &&
                                !string.IsNullOrWhiteSpace(item.TranslatedProtected))
                            {
                                string restored;
                                string warn;
                                TextProtector.ValidateAndRestore(item.TranslatedProtected, occ.TokenMap, out restored, out warn);
                                if (!string.IsNullOrWhiteSpace(restored))
                                {
                                    patchMap[occ.EntityIndex] = restored;
                                    if (!string.IsNullOrWhiteSpace(occ.EntityHandle))
                                    {
                                        DirectDwgPatchItem dp = new DirectDwgPatchItem();
                                        dp.Handle = occ.EntityHandle;
                                        dp.EntityType = occ.EntityType;
                                        dp.Section = occ.Section;
                                        dp.OriginalText = occ.RawText;
                                        dp.TranslatedText = restored;
                                        double wfOverride;
                                        if (_settings.AutoBeautifyLayout && _layoutAudit != null &&
                                            _layoutAudit.RecommendedWidthFactorByUniqueId.TryGetValue(item.Id, out wfOverride))
                                        {
                                            dp.WidthFactorOverride = wfOverride;
                                        }
                                        directPatches.Add(dp);
                                    }
                                }
                            }
                        }

                        if (job.Extension == ".dwg" && _converter != null && _converter.Kind == "accore")
                        {
                            job.Status = "converting_dwg";
                            job.StageMessage = "Patching native DWG directly via " + _converter.DisplayName + "...";
                            BeginInvoke((Action)PushStateToUi);

                            string finalDwg = Path.Combine(outDir, baseName + "_translated.dwg");
                            bool ok = CadConverter.PatchDwgDirectlyWithAcCore(job.Path, finalDwg, directPatches, _settings, _converter, delegate(string m) { AddLogSafe(m); });
                            if (ok)
                            {
                                job.OutputPath = finalDwg;
                                job.Status = "done";
                                job.StageMessage = string.Format("Exported DWG directly ({0} entities patched)", directPatches.Count);
                                successCount++;
                                continue;
                            }

                            string fallbackDxf = Path.Combine(outDir, baseName + "_translated.dxf");
                            DxfEngine.PatchDxf(job.TempDxfPath, fallbackDxf, patchMap, _settings);
                            job.OutputPath = fallbackDxf;
                            job.Status = "warning";
                            job.StageMessage = "Direct DWG patch failed; saved DXF fallback.";
                            continue;
                        }

                        string patchedDxf = Path.Combine(stagingDir, job.Id + "_patched.dxf");
                        DxfEngine.PatchDxf(job.TempDxfPath, patchedDxf, patchMap, _settings);

                        if (job.Extension == ".dwg" && _converter != null && _converter.Kind != "none")
                        {
                            job.Status = "converting_dwg";
                            job.StageMessage = "DXF -> DWG via " + _converter.DisplayName;
                            BeginInvoke((Action)PushStateToUi);

                            string finalDwg = Path.Combine(outDir, baseName + "_translated.dwg");
                            bool ok = CadConverter.ConvertDxfToDwg(patchedDxf, finalDwg, _converter, delegate(string m) { AddLogSafe(m); });
                            if (!ok)
                            {
                                string fallbackDxf = Path.Combine(outDir, baseName + "_translated.dxf");
                                File.Copy(patchedDxf, fallbackDxf, true);
                                job.OutputPath = fallbackDxf;
                                job.Status = "warning";
                                job.StageMessage = "DWG convert failed; saved DXF fallback.";
                                continue;
                            }
                            job.OutputPath = finalDwg;
                        }
                        else
                        {
                            string finalDxf = Path.Combine(outDir, baseName + "_translated.dxf");
                            File.Copy(patchedDxf, finalDxf, true);
                            job.OutputPath = finalDxf;
                        }

                        job.Status = "done";
                        job.StageMessage = string.Format("Exported ({0} entities patched)", patchMap.Count);
                        successCount++;
                    }
                    catch (Exception ex)
                    {
                        job.Status = "error";
                        job.StageMessage = ex.Message;
                    }
                }
            });

            AddLog(string.Format("Export finished: {0}/{1} file(s) exported to {2}", successCount, _jobs.Count, outDir));
            PushStateToUi();
        }

        private void RunLayoutAuditNow(bool logDetails)
        {
            _layoutAudit = LayoutBeautifier.AnalyzeTranslations(_uniqueItems, _occurrences);
            if (logDetails && _layoutAudit != null)
            {
                AddLog(string.Format("Layout Audit: {0} ok, {1} auto-width adjusted, {2} overflow (>1.38x).",
                    _layoutAudit.OkCount, _layoutAudit.TightCount, _layoutAudit.OverflowCount));
            }
            PushStateToUi();
        }

        private async Task TriggerAiShortenOverflowsAsync()
        {
            RunLayoutAuditNow(false);
            if (_layoutAudit == null || _layoutAudit.OverflowCount == 0)
            {
                AddLog("Không có câu dịch nào vượt quá 1.38x chiều dài gốc — không cần rút gọn!");
                return;
            }

            List<UniqueTranslationItem> ovItems = new List<UniqueTranslationItem>();
            for (int i = 0; i < _layoutAudit.Issues.Count && ovItems.Count < 40; i++)
            {
                LayoutIssue iss = _layoutAudit.Issues[i];
                UniqueTranslationItem u;
                if (iss.Severity == "overflow" && _uniqueById.TryGetValue(iss.UniqueItemId, out u))
                {
                    ovItems.Add(u);
                }
            }
            if (ovItems.Count == 0) return;

            FileBatch b = new FileBatch();
            b.FileId = "LAYOUT_FIT";
            b.FileName = "Overflow Shorten (" + ovItems.Count + " items)";
            b.Items = ovItems;
            _pendingBatches.Clear();
            _pendingBatches.Add(b);
            _currentBatchIndex = 0;
            _currentBatchRetry = 0;
            _isAiShortenBatch = true;
            _autoExportAfterQueue = false;
            StartAutoQueue(true);
            await Task.FromResult(0);
        }

        private static CadPrintOptions BuildEffectivePrintOptions(CadPrintOptions src, string outPdf)
        {
            CadPrintOptions opt = src ?? new CadPrintOptions();
            CadPrintOptions fileOpt = new CadPrintOptions();
            fileOpt.PaperSize = opt.PaperSize;
            fileOpt.Orientation = opt.Orientation;
            fileOpt.ColorMode = opt.ColorMode;
            fileOpt.Quality = opt.Quality;
            fileOpt.PlotArea = opt.PlotArea;
            fileOpt.ExcelScaleMode = opt.ExcelScaleMode;
            fileOpt.ExcelZoomPercent = opt.ExcelZoomPercent;
            fileOpt.MarginTopMm = opt.MarginTopMm;
            fileOpt.MarginBottomMm = opt.MarginBottomMm;
            fileOpt.MarginLeftMm = opt.MarginLeftMm;
            fileOpt.MarginRightMm = opt.MarginRightMm;
            fileOpt.CenterHorizontally = opt.CenterHorizontally;
            fileOpt.FitToPaper = opt.FitToPaper;
            fileOpt.CenterPlot = opt.CenterPlot;
            fileOpt.OutputPdfPath = outPdf;
            return fileOpt;
        }

        private CadFileJob FindExcelJobForPrint(string fileId)
        {
            if (!string.IsNullOrEmpty(fileId))
            {
                for (int i = 0; i < _jobs.Count; i++)
                {
                    if (string.Equals(_jobs[i].Id, fileId, StringComparison.OrdinalIgnoreCase) &&
                        OfficeComEngine.IsExcelExtension(_jobs[i].Extension))
                    {
                        return _jobs[i];
                    }
                }
            }
            for (int i = 0; i < _jobs.Count; i++)
            {
                if (OfficeComEngine.IsExcelExtension(_jobs[i].Extension)) return _jobs[i];
            }
            return null;
        }

        private ExcelWorkbookPrintPlan ParseExcelPlanFromMessage(Dictionary<string, object> msg)
        {
            if (msg == null || !msg.ContainsKey("plan") || msg["plan"] == null) return null;
            try
            {
                string raw = _json.Serialize(msg["plan"]);
                return _json.Deserialize<ExcelWorkbookPrintPlan>(raw);
            }
            catch
            {
                return null;
            }
        }

        private void CleanupOldPreviewPdfs()
        {
            if (string.IsNullOrEmpty(_previewDir) || !Directory.Exists(_previewDir)) return;
            try
            {
                string[] files = Directory.GetFiles(_previewDir, "preview_*.pdf");
                for (int i = 0; i < files.Length; i++)
                {
                    try { File.Delete(files[i]); } catch { }
                }
            }
            catch { }
        }

        private async Task InspectExcelPrintAsync(string fileId)
        {
            CadFileJob job = FindExcelJobForPrint(fileId);
            if (job == null)
            {
                PostStudioJsonCallback("onExcelInspectResult", new Dictionary<string, object>
                {
                    { "Success", false },
                    { "Error", "Chua co file Excel nao trong hang doi." }
                });
                return;
            }

            string srcFile = (!string.IsNullOrEmpty(job.OutputPath) && File.Exists(job.OutputPath)) ? job.OutputPath : job.Path;
            AddLog("Inspecting Excel structure & Page Breaks: " + Path.GetFileName(srcFile) + "...");

            ExcelWorkbookInspectResult insp = await Task.Run(delegate
            {
                return ExcelPrintStudioEngine.InspectExcelForPrintCom(srcFile);
            });

            ExcelWorkbookPrintPlan cachedPlan = null;
            _excelPrintPlans.TryGetValue(job.Id, out cachedPlan);

            Dictionary<string, object> payload = new Dictionary<string, object>();
            payload["FileId"] = job.Id;
            payload["Success"] = insp.Success;
            payload["Error"] = insp.Error;
            payload["FilePath"] = srcFile;
            payload["FileName"] = Path.GetFileName(srcFile);
            payload["Sheets"] = insp.Sheets;
            payload["SavedPlan"] = cachedPlan;

            PostStudioJsonCallback("onExcelInspectResult", payload);
            if (insp.Success)
            {
                AddLog(string.Format("Excel Page Break View loaded: {0} sheet(s).", insp.Sheets.Count));
            }
            else
            {
                AddLog("Excel inspect failed: " + insp.Error);
            }
        }

        private async Task PreviewExcelPrintAsync(string fileId, ExcelWorkbookPrintPlan plan, int revision)
        {
            CadFileJob job = FindExcelJobForPrint(fileId);
            if (job == null)
            {
                PostStudioJsonCallback("onExcelPreviewReady", new Dictionary<string, object>
                {
                    { "revision", revision }, { "ok", false }, { "message", "Khong tim thay file Excel." }
                });
                return;
            }

            string srcFile = (!string.IsNullOrEmpty(job.OutputPath) && File.Exists(job.OutputPath)) ? job.OutputPath : job.Path;
            if (string.IsNullOrEmpty(_previewDir))
            {
                _previewDir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "LeonardoEngineerStudio", "preview");
            }
            Directory.CreateDirectory(_previewDir);
            CleanupOldPreviewPdfs();

            string fileName = "preview_" + DateTime.UtcNow.Ticks.ToString() + ".pdf";
            string pdfOut = Path.Combine(_previewDir, fileName);
            CadPrintOptions fileOpt = BuildEffectivePrintOptions(_settings.PrintOptions, pdfOut);
            OfficeHeaderConfig hdrCfg = _settings.OfficeHeader ?? new OfficeHeaderConfig();

            AddLog("Generating Live PDF Preview for " + Path.GetFileName(srcFile) + "...");
            CadPrintResult res = await Task.Run(delegate
            {
                return ExcelPrintStudioEngine.PrintExcelWithPlanCom(srcFile, plan, fileOpt, hdrCfg, true, delegate(string m) { AddLogSafe(m); });
            });

            Dictionary<string, object> reply = new Dictionary<string, object>();
            reply["revision"] = revision;
            reply["ok"] = res.Success;
            reply["url"] = res.Success ? ("https://les-preview.local/" + fileName + "#view=FitH") : "";
            reply["message"] = res.Message;
            PostStudioJsonCallback("onExcelPreviewReady", reply);

            if (res.Success) AddLog("Live PDF Preview ready (" + res.Message + ").");
            else AddLog("Live PDF Preview failed: " + res.Message);
        }

        private async Task ApplyExcelPrintToFileAsync(string fileId, ExcelWorkbookPrintPlan plan)
        {
            CadFileJob job = FindExcelJobForPrint(fileId);
            if (job == null) return;

            string srcFile = (!string.IsNullOrEmpty(job.OutputPath) && File.Exists(job.OutputPath)) ? job.OutputPath : job.Path;
            string outDir = _settings.OutputDir;
            if (string.IsNullOrWhiteSpace(outDir))
            {
                outDir = Path.Combine(Path.GetDirectoryName(job.Path), "LES_Translated");
            }
            Directory.CreateDirectory(outDir);

            string baseName = Path.GetFileNameWithoutExtension(job.Path);
            string ext = Path.GetExtension(srcFile);
            string targetOut = (!string.IsNullOrEmpty(job.OutputPath) && File.Exists(job.OutputPath))
                ? job.OutputPath
                : Path.Combine(outDir, baseName + "_translated" + ext);

            CadPrintOptions opt = BuildEffectivePrintOptions(_settings.PrintOptions, "");
            OfficeHeaderConfig hdrCfg = _settings.OfficeHeader ?? new OfficeHeaderConfig();

            AddLog("Saving Header & Page Break Setup to " + Path.GetFileName(targetOut) + "...");
            string msg = "";
            bool ok = await Task.Run(delegate
            {
                return ExcelPrintStudioEngine.ApplyPrintSetupAndHeaderToExcelCom(srcFile, targetOut, plan, opt, hdrCfg, out msg);
            });

            if (ok)
            {
                job.OutputPath = targetOut;
                job.Status = "done";
                job.StageMessage = msg;
                AddLog("Saved Excel with Table Header & Page Setup: " + targetOut);
                PushStateToUi();
                await InspectExcelPrintAsync(job.Id);
            }
            else
            {
                AddLog("Apply to Excel failed: " + msg);
            }
        }

        private void PostStudioJsonCallback(string fnName, object payload)
        {
            if (_studioView == null || _studioView.CoreWebView2 == null || IsDisposed) return;
            try
            {
                string json = _json.Serialize(payload);
                string js = "if (typeof window." + fnName + " === 'function') window." + fnName + "(" + json + ");";
                _studioView.CoreWebView2.ExecuteScriptAsync(js);
            }
            catch { }
        }

        private async Task PrintDwgsToPdfAsync(string targetFileId)
        {
            List<CadFileJob> toPrint = new List<CadFileJob>();
            for (int i = 0; i < _jobs.Count; i++)
            {
                CadFileJob j = _jobs[i];
                if (!OfficeComEngine.IsSupportedExtension(j.Extension)) continue;
                if (!string.IsNullOrEmpty(targetFileId) && !string.Equals(j.Id, targetFileId, StringComparison.OrdinalIgnoreCase)) continue;
                toPrint.Add(j);
            }
            if (toPrint.Count == 0)
            {
                AddLog("Không tìm thấy file nào hỗ trợ in PDF trong hàng đợi.");
                return;
            }

            string outDir = _settings.OutputDir;
            if (string.IsNullOrWhiteSpace(outDir))
            {
                outDir = Path.Combine(Path.GetDirectoryName(toPrint[0].Path), "LES_Translated");
            }
            Directory.CreateDirectory(outDir);

            CadPrintOptions opt = _settings.PrintOptions ?? new CadPrintOptions();
            OfficeHeaderConfig hdrCfg = _settings.OfficeHeader ?? new OfficeHeaderConfig();
            AddLog(string.Format("Printing {0} file(s) -> PDF ({1} {2}, {3}, {4})...",
                toPrint.Count, opt.PaperSize, opt.Orientation, opt.ColorMode, opt.Quality));

            await Task.Run(delegate
            {
                for (int i = 0; i < toPrint.Count; i++)
                {
                    CadFileJob job = toPrint[i];
                    string srcFile = (!string.IsNullOrEmpty(job.OutputPath) && File.Exists(job.OutputPath))
                        ? job.OutputPath
                        : job.Path;
                    string pdfName = Path.GetFileNameWithoutExtension(srcFile) + ".pdf";
                    CadPrintOptions fileOpt = BuildEffectivePrintOptions(opt, Path.Combine(outDir, pdfName));

                    CadPrintResult res;
                    if (OfficeComEngine.IsExcelExtension(job.Extension))
                    {
                        ExcelWorkbookPrintPlan customPlan = null;
                        _excelPrintPlans.TryGetValue(job.Id, out customPlan);
                        bool applyHeaderNow = string.IsNullOrEmpty(job.OutputPath) || !File.Exists(job.OutputPath) || (hdrCfg != null && hdrCfg.Enabled && hdrCfg.ApplyExcel);
                        res = ExcelPrintStudioEngine.PrintExcelWithPlanCom(srcFile, customPlan, fileOpt, hdrCfg, applyHeaderNow, delegate(string m) { AddLogSafe(m); });
                    }
                    else if (OfficeComEngine.IsWordExtension(job.Extension))
                    {
                        res = OfficeComEngine.PrintWordToPdfCom(srcFile, fileOpt, delegate(string m) { AddLogSafe(m); });
                    }
                    else
                    {
                        res = CadPrinter.PrintDwgToPdf(srcFile, fileOpt, _converter, delegate(string m) { AddLogSafe(m); });
                    }

                    Dictionary<string, object> rec = new Dictionary<string, object>();
                    rec["FileName"] = pdfName;
                    rec["PdfPath"] = res.PdfPath;
                    rec["Success"] = res.Success;
                    rec["Message"] = res.Message;

                    BeginInvoke((Action)delegate
                    {
                        _recentPdfs.Insert(0, rec);
                        if (_recentPdfs.Count > 25) _recentPdfs.RemoveAt(_recentPdfs.Count - 1);
                        PushStateToUi();
                    });
                }
            });
            PushStateToUi();
        }

        private async Task CheckOnlineUpdateAsync()
        {
            UpdateCheckResult busy = new UpdateCheckResult();
            busy.Checking = true;
            _updateInfo = busy;
            AddLog("Đang kiểm tra bản cập nhật mới trên GitHub Releases...");
            PushStateToUi();

            UpdateCheckResult res = await Task.Run(delegate
            {
                return AutoUpdater.CheckForUpdate(_settings.UpdateRepo);
            });
            _updateInfo = res;
            if (res.Success && res.HasUpdate)
            {
                AddLog(string.Format("Có bản cập nhật mới v{0} (hiện tại v{1})! Bấm nút Update trên thanh tiêu đề để cài đặt.",
                    res.LatestVersion, res.CurrentVersion));
            }
            else if (res.Success)
            {
                AddLog("Bạn đang dùng phiên bản mới nhất v" + AutoUpdater.CurrentVersion + (string.IsNullOrEmpty(res.Error) ? "." : " (" + res.Error + ")"));
            }
            else
            {
                AddLog("Kiểm tra cập nhật thất bại: " + res.Error);
            }
            PushStateToUi();
        }

        private async Task ApplyOnlineUpdateAsync()
        {
            if (_updateInfo == null || !_updateInfo.HasUpdate || string.IsNullOrEmpty(_updateInfo.DownloadUrl))
            {
                await CheckOnlineUpdateAsync();
                return;
            }
            AddLog("Đang tải bản cập nhật v" + _updateInfo.LatestVersion + "...");
            string url = _updateInfo.DownloadUrl;
            string curExe = Application.ExecutablePath;
            string msgOut = "";
            bool ok = await Task.Run(delegate
            {
                return AutoUpdater.DownloadAndApplyUpdate(url, curExe, out msgOut);
            });
            AddLog(msgOut);
            if (ok)
            {
                Close();
            }
        }

        private async Task<Dictionary<string, object>> ReadPollSnapshotAsync(WebView2 view, SiteAdapterConfig adapter, List<string> expectedIds)
        {
            try
            {
                string raw = await view.CoreWebView2.ExecuteScriptAsync(BuildPollScript(adapter, expectedIds));
                return ParseScriptResult(raw);
            }
            catch
            {
                return null;
            }
        }

        private string BuildClickSendOnlyScript(SiteAdapterConfig adapter)
        {
            string adapterJson = _json.Serialize(adapter);
            return @"(function(){
  try {
    var cfg = " + adapterJson + @";
    function isVis(node) {
      if (!node) return false;
      var st = window.getComputedStyle(node);
      if (st.display === 'none' || st.visibility === 'hidden') return false;
      var r = node.getBoundingClientRect();
      return r.width > 6 && r.height > 6;
    }
    if (cfg.sendButtonSelectors) {
      for (var j = 0; j < cfg.sendButtonSelectors.length; j++) {
        var list = document.querySelectorAll(cfg.sendButtonSelectors[j]);
        for (var k = list.length - 1; k >= 0; k--) {
          var cand = list[k];
          if (cand && isVis(cand) && !cand.disabled && cand.getAttribute('aria-disabled') !== 'true') {
            cand.click();
            return { sent: true };
          }
        }
      }
    }
    if (cfg.inputSelectors) {
      for (var i = 0; i < cfg.inputSelectors.length; i++) {
        var el = document.querySelector(cfg.inputSelectors[i]);
        if (el && isVis(el)) {
          el.focus();
          el.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', code: 'Enter', keyCode: 13, which: 13, bubbles: true }));
          return { sent: true, enter: true };
        }
      }
    }
    return { sent: false };
  } catch (e) { return { sent: false }; }
})();";
        }

        private string BuildInjectScript(SiteAdapterConfig adapter, string prompt, bool autoSend)
        {
            string adapterJson = _json.Serialize(adapter);
            string promptJson = _json.Serialize(prompt);
            string autoFlag = autoSend ? "true" : "false";
            return @"(function(){
  try {
    var cfg = " + adapterJson + @";
    var text = " + promptJson + @";
    var autoSend = " + autoFlag + @";
    function isVis(node) {
      if (!node) return false;
      var st = window.getComputedStyle(node);
      if (st.display === 'none' || st.visibility === 'hidden') return false;
      var r = node.getBoundingClientRect();
      return r.width > 8 && r.height > 8;
    }
    function findVisible(selectors) {
      if (!selectors) return null;
      for (var i = 0; i < selectors.length; i++) {
        var list = document.querySelectorAll(selectors[i]);
        for (var j = list.length - 1; j >= 0; j--) {
          if (isVis(list[j])) return list[j];
        }
      }
      return null;
    }
    if (cfg.loginOrChallengeSelectors) {
      for (var c = 0; c < cfg.loginOrChallengeSelectors.length; c++) {
        var ch = document.querySelector(cfg.loginOrChallengeSelectors[c]);
        if (ch && isVis(ch)) {
          return { ok: false, challenge: true, error: 'Login or verification gate' };
        }
      }
    }
    var el = findVisible(cfg.inputSelectors);
    if (!el) return { ok: false, error: 'Visible input editor not found' };
    el.focus();
    if (el.tagName === 'TEXTAREA' || el.tagName === 'INPUT') {
      var setter = Object.getOwnPropertyDescriptor(window.HTMLTextAreaElement.prototype, 'value').set;
      if (setter) setter.call(el, text); else el.value = text;
      el.dispatchEvent(new Event('input', { bubbles: true }));
      el.dispatchEvent(new Event('change', { bubbles: true }));
    } else {
      // Clear previous draft cleanly
      try {
        var sel0 = window.getSelection();
        var rng0 = document.createRange();
        rng0.selectNodeContents(el);
        sel0.removeAllRanges();
        sel0.addRange(rng0);
        document.execCommand('delete', false, null);
      } catch(ex0) {}

      // Prefer DataTransfer ClipboardEvent('paste') first on ProseMirror/contenteditable (works cleanly without losing line breaks)
      try {
        var dt = new DataTransfer();
        dt.setData('text/plain', text);
        el.dispatchEvent(new ClipboardEvent('paste', { clipboardData: dt, bubbles: true, cancelable: true }));
      } catch(ex1) {}

      if (((el.innerText || '').trim().length) < 10) {
        try {
          var sel = window.getSelection();
          var range = document.createRange();
          range.selectNodeContents(el);
          sel.removeAllRanges();
          sel.addRange(range);
          document.execCommand('insertText', false, text);
        } catch(ex2) {}
      }
      if (((el.innerText || '').trim().length) < 10) {
        el.textContent = text;
      }
      el.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertText', data: text }));
    }
    if (autoSend) {
      var tries = 0;
      var sendTimer = setInterval(function() {
        tries++;
        var btn = null;
        if (cfg.sendButtonSelectors) {
          for (var j = 0; j < cfg.sendButtonSelectors.length; j++) {
            var list = document.querySelectorAll(cfg.sendButtonSelectors[j]);
            for (var k = list.length - 1; k >= 0; k--) {
              var cand = list[k];
              if (cand && isVis(cand) && !cand.disabled && cand.getAttribute('aria-disabled') !== 'true') {
                btn = cand;
                break;
              }
            }
            if (btn) break;
          }
        }
        if (btn) {
          clearInterval(sendTimer);
          btn.click();
          return;
        }
        if (tries >= 18) {
          clearInterval(sendTimer);
          el.focus();
          el.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', code: 'Enter', keyCode: 13, which: 13, bubbles: true }));
        }
      }, 220);
    }
    return { ok: true };
  } catch (e) {
    return { ok: false, error: String(e) };
  }
})();";
        }

        private string BuildPollScript(SiteAdapterConfig adapter, List<string> expectedIds)
        {
            string adapterJson = _json.Serialize(adapter);
            string idsJson = _json.Serialize(expectedIds ?? new List<string>());
            return @"(function(){
  try {
    var cfg = " + adapterJson + @";
    var expIds = " + idsJson + @";
    function isVis(node) {
      if (!node) return false;
      var st = window.getComputedStyle(node);
      return st.display !== 'none' && st.visibility !== 'hidden';
    }
    function isUserNode(node) {
      return !!(node && node.closest && node.closest('[data-message-author-role=""user""], [data-testid=""user-message""]'));
    }
    function hasExpectedId(txt) {
      if (!txt || txt.indexOf('translation') < 0) return false;
      if (!expIds || expIds.length === 0) return (txt.indexOf('[') >= 0 || txt.indexOf('{') >= 0);
      for (var i = 0; i < expIds.length; i++) {
        if (txt.indexOf(expIds[i]) >= 0) return true;
      }
      return false;
    }
    function readCmDoc(node) {
      var cur = node;
      for (var d = 0; d < 4 && cur; d++) {
        if (cur.cmView && cur.cmView.view && cur.cmView.view.state && cur.cmView.view.state.doc) {
          return cur.cmView.view.state.doc.toString();
        }
        if (cur.CodeMirror && typeof cur.CodeMirror.getValue === 'function') {
          return cur.CodeMirror.getValue();
        }
        cur = cur.parentElement;
      }
      if (node && node.querySelectorAll) {
        var sub = node.querySelectorAll('.cm-content, .cm-editor');
        for (var s = 0; s < sub.length; s++) {
          if (sub[s].cmView && sub[s].cmView.view && sub[s].cmView.view.state && sub[s].cmView.view.state.doc) {
            return sub[s].cmView.view.state.doc.toString();
          }
        }
        var lines = node.querySelectorAll('.cm-line');
        if (lines && lines.length > 0) {
          var arr = [];
          for (var l = 0; l < lines.length; l++) arr.push(lines[l].innerText || lines[l].textContent || '');
          return arr.join('\n');
        }
      }
      return '';
    }
    function readReactText(node) {
      var cur = node;
      for (var d = 0; d < 4 && cur; d++) {
        var keys = Object.keys(cur);
        for (var k = 0; k < keys.length; k++) {
          var key = keys[k];
          if (key.indexOf('__reactProps$') === 0 || key.indexOf('__reactFiber$') === 0) {
            var obj = cur[key];
            var stack = [obj];
            var seen = 0;
            while (stack.length > 0 && seen < 30) {
              seen++;
              var it = stack.pop();
              if (!it || typeof it !== 'object') continue;
              var fields = ['text', 'code', 'content', 'value', 'children'];
              for (var f = 0; f < fields.length; f++) {
                var v = it[fields[f]];
                if (typeof v === 'string' && v.indexOf('translation') >= 0 && v.indexOf('[') >= 0 && v.indexOf(']') >= 0) {
                  return v;
                }
              }
              if (it.memoizedProps && typeof it.memoizedProps === 'object') stack.push(it.memoizedProps);
              if (it.props && typeof it.props === 'object') stack.push(it.props);
            }
          }
        }
        cur = cur.parentElement;
      }
      return '';
    }

    var challenge = false;
    if (cfg.loginOrChallengeSelectors) {
      for (var c = 0; c < cfg.loginOrChallengeSelectors.length; c++) {
        var ch = document.querySelector(cfg.loginOrChallengeSelectors[c]);
        if (ch && isVis(ch)) { challenge = true; break; }
      }
    }
    var generating = false;
    if (cfg.generatingSelectors) {
      for (var g = 0; g < cfg.generatingSelectors.length; g++) {
        var gn = document.querySelector(cfg.generatingSelectors[g]);
        if (gn && isVis(gn) && !gn.disabled) { generating = true; break; }
      }
    }
    var composerLen = 0;
    if (cfg.inputSelectors) {
      for (var ip = 0; ip < cfg.inputSelectors.length; ip++) {
        var inp = document.querySelector(cfg.inputSelectors[ip]);
        if (inp && isVis(inp)) {
          composerLen = ((inp.value !== undefined ? inp.value : inp.innerText) || '').trim().length;
          break;
        }
      }
    }
    var assistantCount = 0;
    var lastAssistantNode = null;
    if (cfg.assistantMessageSelectors) {
      for (var a = 0; a < cfg.assistantMessageSelectors.length; a++) {
        var msgs = document.querySelectorAll(cfg.assistantMessageSelectors[a]);
        if (msgs && msgs.length > 0) { assistantCount = msgs.length; lastAssistantNode = msgs[msgs.length - 1]; break; }
      }
    }

    var copyBtnCount = 0;
    if (cfg.copyButtonSelectors) {
      for (var cb = 0; cb < cfg.copyButtonSelectors.length; cb++) {
        var btns = document.querySelectorAll(cfg.copyButtonSelectors[cb]);
        var visCount = 0;
        for (var b = 0; b < btns.length; b++) {
          if (!isUserNode(btns[b]) && isVis(btns[b])) visCount++;
        }
        if (visCount > 0) { copyBtnCount = visCount; break; }
      }
    }

    var lastCode = '';
    var codeCount = 0;
    var source = 'none';

    // Method A: CodeMirror 6 full doc API (scan newest-to-oldest, preferring expected batch IDs!)
    var cmNodes = document.querySelectorAll('.cm-content, .cm-editor');
    var cmBest = '';
    for (var m = cmNodes.length - 1; m >= 0; m--) {
      if (isUserNode(cmNodes[m])) continue;
      var fullCm = readCmDoc(cmNodes[m]);
      if (fullCm && fullCm.indexOf('translation') >= 0) {
        codeCount++;
        if (hasExpectedId(fullCm)) { cmBest = fullCm; break; }
        if (!cmBest) cmBest = fullCm;
      }
    }
    if (cmBest && (hasExpectedId(cmBest) || (cmBest.indexOf('[') >= 0 && cmBest.indexOf(']') >= 0))) {
      lastCode = cmBest;
      source = 'codemirror';
    }

    // Method B: React props / fiber (scan newest-to-oldest)
    if (!hasExpectedId(lastCode) && cfg.replyCodeSelectors) {
      for (var r = 0; r < cfg.replyCodeSelectors.length; r++) {
        var rnodes = document.querySelectorAll(cfg.replyCodeSelectors[r]);
        for (var n = rnodes.length - 1; n >= 0; n--) {
          if (isUserNode(rnodes[n])) continue;
          var rtxt = readReactText(rnodes[n]);
          if (rtxt && hasExpectedId(rtxt)) {
            lastCode = rtxt;
            source = 'react';
            break;
          }
        }
        if (source === 'react') break;
      }
    }

    // Method C: Standard DOM selectors including newest assistant message body
    if (!hasExpectedId(lastCode) && cfg.replyCodeSelectors) {
      for (var r2 = 0; r2 < cfg.replyCodeSelectors.length; r2++) {
        var nodes = document.querySelectorAll(cfg.replyCodeSelectors[r2]);
        for (var n2 = nodes.length - 1; n2 >= 0; n2--) {
          var nd = nodes[n2];
          if (isUserNode(nd)) continue;
          if (nd.closest && nd.closest('.cm-editor, .cm-content')) continue;
          var txt = (nd.innerText || nd.textContent || '').trim();
          if (hasExpectedId(txt)) {
            lastCode = txt;
            source = 'dom';
            break;
          }
        }
        if (source === 'dom') break;
      }
    }

    if (!lastCode && lastAssistantNode) {
      var bodyTxt = (lastAssistantNode.innerText || lastAssistantNode.textContent || '').trim();
      if (hasExpectedId(bodyTxt)) {
        lastCode = bodyTxt;
        source = 'turn';
      }
    }

    return { challenge: challenge, generating: generating, composerLen: composerLen, assistantCount: assistantCount, codeCount: codeCount, copyBtnCount: copyBtnCount, lastCode: lastCode, source: source };
  } catch (e) {
    return { challenge: false, generating: false, composerLen: 0, assistantCount: 0, codeCount: 0, copyBtnCount: 0, lastCode: '', source: 'error', error: String(e) };
  }
})();";
        }

        private string BuildClickCopyScript(SiteAdapterConfig adapter)
        {
            string adapterJson = _json.Serialize(adapter);
            return @"(function(){
  try {
    var cfg = " + adapterJson + @";
    function isVis(node) {
      if (!node) return false;
      var st = window.getComputedStyle(node);
      if (st.display === 'none' || st.visibility === 'hidden') return false;
      var r = node.getBoundingClientRect();
      return r.width > 2 && r.height > 2;
    }
    function isUserNode(node) {
      return !!(node && node.closest && node.closest('[data-message-author-role=""user""], [data-testid=""user-message""]'));
    }
    // Prefer searching within the newest assistant turn first
    var scope = document;
    if (cfg.assistantMessageSelectors) {
      for (var a = 0; a < cfg.assistantMessageSelectors.length; a++) {
        var msgs = document.querySelectorAll(cfg.assistantMessageSelectors[a]);
        if (msgs && msgs.length > 0) { scope = msgs[msgs.length - 1]; break; }
      }
    }
    var pools = [cfg.codeCopyButtonSelectors || [], cfg.copyButtonSelectors || []];
    for (var p = 0; p < pools.length; p++) {
      var sels = pools[p];
      for (var i = 0; i < sels.length; i++) {
        var btns = scope.querySelectorAll(sels[i]);
        for (var j = btns.length - 1; j >= 0; j--) {
          var b = btns[j];
          if (!isUserNode(b) && isVis(b) && !b.disabled) {
            b.click();
            return { clicked: true, selector: sels[i] };
          }
        }
      }
    }
    // Fallback: document-wide copy button outside user turns
    if (scope !== document && cfg.copyButtonSelectors) {
      for (var i2 = 0; i2 < cfg.copyButtonSelectors.length; i2++) {
        var btns2 = document.querySelectorAll(cfg.copyButtonSelectors[i2]);
        for (var j2 = btns2.length - 1; j2 >= 0; j2--) {
          var b2 = btns2[j2];
          if (!isUserNode(b2) && isVis(b2) && !b2.disabled) {
            b2.click();
            return { clicked: true, selector: cfg.copyButtonSelectors[i2] };
          }
        }
      }
    }
    return { clicked: false };
  } catch (e) {
    return { clicked: false, error: String(e) };
  }
})();";
        }

        private async Task<string> TryCopyLatestAssistantReplyAsync(WebView2 view, SiteAdapterConfig adapter)
        {
            try
            {
                uint seqBefore = GetClipboardSequenceNumber();
                string raw = await view.CoreWebView2.ExecuteScriptAsync(BuildClickCopyScript(adapter));
                Dictionary<string, object> res = ParseScriptResult(raw);
                if (res == null || !res.ContainsKey("clicked") || !Convert.ToBoolean(res["clicked"]))
                {
                    return "";
                }
                for (int i = 0; i < 4; i++)
                {
                    await Task.Delay(200);
                    if (GetClipboardSequenceNumber() != seqBefore && Clipboard.ContainsText())
                    {
                        return Clipboard.GetText();
                    }
                }
                if (Clipboard.ContainsText())
                {
                    return Clipboard.GetText();
                }
            }
            catch
            {
            }
            return "";
        }

        private Dictionary<string, object> ParseScriptResult(string scriptReturnJson)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(scriptReturnJson) || scriptReturnJson == "null") return null;
                return _json.Deserialize<Dictionary<string, object>>(scriptReturnJson);
            }
            catch
            {
                return null;
            }
        }

        private void PushStateToUi()
        {
            if (_studioView == null || _studioView.CoreWebView2 == null) return;
            try
            {
                int translatedCount = 0;
                int cachedCount = 0;
                int warningCount = 0;
                for (int i = 0; i < _uniqueItems.Count; i++)
                {
                    string st = _uniqueItems[i].Status;
                    if (st == "translated" || st == "edited") translatedCount++;
                    else if (st == "cached") cachedCount++;
                    else if (st == "error") warningCount++;
                }

                FileBatch curBatch = (_currentBatchIndex >= 0 && _currentBatchIndex < _pendingBatches.Count)
                    ? _pendingBatches[_currentBatchIndex]
                    : null;

                int cadCount = 0;
                int excelCount = 0;
                int wordCount = 0;
                for (int j = 0; j < _jobs.Count; j++)
                {
                    string jExt = _jobs[j].Extension;
                    if (OfficeComEngine.IsCadExtension(jExt)) cadCount++;
                    else if (OfficeComEngine.IsExcelExtension(jExt)) excelCount++;
                    else if (OfficeComEngine.IsWordExtension(jExt)) wordCount++;
                }

                Dictionary<string, object> state = new Dictionary<string, object>();
                state["version"] = AutoUpdater.CurrentVersion;
                state["updateInfo"] = _updateInfo ?? new UpdateCheckResult();
                state["converter"] = _converter;
                state["excelComAvailable"] = OfficeComEngine.IsExcelAvailable();
                state["wordComAvailable"] = OfficeComEngine.IsWordAvailable();
                state["cadCount"] = cadCount;
                state["excelCount"] = excelCount;
                state["wordCount"] = wordCount;
                state["logoPreviewDataUri"] = _logoPreviewDataUri ?? "";
                state["widePrintStudio"] = _widePrintStudio;
                state["settings"] = _settings;
                state["tmCount"] = _tm.Count;
                state["jobs"] = _jobs;
                state["discoveredLayers"] = _discoveredLayers;
                state["uniqueItems"] = _uniqueItems;
                state["totalOccurrences"] = _occurrences.Count;
                state["translatedCount"] = translatedCount;
                state["cachedCount"] = cachedCount;
                state["warningCount"] = warningCount;
                state["autoQueueRunning"] = _autoQueueRunning;
                state["fullPipelineRunning"] = _fullPipelineRunning;
                state["currentBatchIndex"] = _currentBatchIndex;
                state["totalBatches"] = _pendingBatches.Count;
                state["currentBatchFileName"] = curBatch != null ? curBatch.FileName : "";
                state["currentBatchItemCount"] = (curBatch != null && curBatch.Items != null) ? curBatch.Items.Count : 0;
                state["shield"] = BuildShieldSummary();
                state["layoutAudit"] = _layoutAudit;
                state["recentPdfs"] = _recentPdfs;
                state["logs"] = _logs;

                string payload = _json.Serialize(state);
                _studioView.CoreWebView2.PostWebMessageAsJson(payload);
            }
            catch
            {
            }
        }

        private Dictionary<string, object> BuildShieldSummary()
        {
            Dictionary<string, object> s = new Dictionary<string, object>();
            if (_shieldAnalysis == null)
            {
                s["shieldedCount"] = 0;
                s["exceptionCount"] = 0;
                s["autoBlocks"] = new List<string>();
                s["autoRegions"] = new List<NormalizedRegion>();
                s["userRegions"] = _settings.ShieldRegions ?? new List<NormalizedRegion>();
                s["minimapPoints"] = new List<MinimapPoint>();
                s["titleBlockPreview"] = new List<Dictionary<string, object>>();
                return s;
            }

            List<Dictionary<string, object>> preview = new List<Dictionary<string, object>>();
            HashSet<string> seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            List<ExtractedOccurrence> combined = new List<ExtractedOccurrence>();
            combined.AddRange(_shieldAnalysis.ExceptionItems);
            combined.AddRange(_shieldAnalysis.ShieldedItems);

            for (int i = 0; i < combined.Count && preview.Count < 120; i++)
            {
                ExtractedOccurrence o = combined[i];
                string normRaw = (o.RawText ?? "").Trim();
                if (normRaw.Length == 0 || seen.Contains(normRaw)) continue;
                seen.Add(normRaw);

                Dictionary<string, object> row = new Dictionary<string, object>();
                row["rawText"] = normRaw;
                row["display"] = TextProtector.ToDisplayPreview(normRaw);
                row["colorHex"] = o.ColorHex;
                row["isRed"] = o.IsRedColor;
                row["blockName"] = o.BlockName ?? "";
                row["layer"] = o.Layer ?? "";
                row["status"] = o.ShieldStatus;
                row["reason"] = o.ShieldReason ?? "";
                preview.Add(row);
            }

            s["shieldedCount"] = _shieldAnalysis.ShieldedItems.Count;
            s["exceptionCount"] = _shieldAnalysis.ExceptionItems.Count;
            s["autoBlocks"] = _shieldAnalysis.AutoDetectedBlocks;
            s["autoRegions"] = _shieldAnalysis.AutoDetectedRegions;
            s["userRegions"] = _settings.ShieldRegions ?? new List<NormalizedRegion>();
            s["minimapPoints"] = _shieldAnalysis.MinimapPoints;
            s["titleBlockPreview"] = preview;
            return s;
        }

        private void AddLogSafe(string msg)
        {
            if (IsDisposed) return;
            try
            {
                BeginInvoke((Action)delegate { AddLog(msg); });
            }
            catch
            {
            }
        }

        private void AddLog(string msg)
        {
            string line = "[" + DateTime.Now.ToString("HH:mm:ss") + "] " + msg;
            _logs.Add(line);
            if (_logs.Count > 120) _logs.RemoveAt(0);
            PushStateToUi();
        }

        private void UpdateBridgeStatus(string status)
        {
            if (_bridgeStatusLabel != null && !IsDisposed)
            {
                _bridgeStatusLabel.Text = status;
            }
        }

        private string GetAdaptersFilePath()
        {
            string dir = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                "LeonardoEngineerStudio");
            Directory.CreateDirectory(dir);
            return Path.Combine(dir, "site-adapters.json");
        }

        private void LoadSiteAdapters()
        {
            string path = GetAdaptersFilePath();
            ExtractEmbeddedTextResource("site-adapters.json", path, false);
            try
            {
                string raw = File.ReadAllText(path, Encoding.UTF8);
                Dictionary<string, SiteAdapterConfig> parsed = _json.Deserialize<Dictionary<string, SiteAdapterConfig>>(raw);
                bool needsUpgrade = (parsed == null || !parsed.ContainsKey("chatgpt") || !parsed.ContainsKey("claude"));
                if (!needsUpgrade)
                {
                    SiteAdapterConfig gpt = parsed["chatgpt"];
                    SiteAdapterConfig cl = parsed["claude"];
                    if (gpt.assistantMessageSelectors == null || gpt.assistantMessageSelectors.Length == 0 ||
                        gpt.copyButtonSelectors == null || gpt.copyButtonSelectors.Length == 0 ||
                        gpt.codeCopyButtonSelectors == null || gpt.codeCopyButtonSelectors.Length == 0 ||
                        cl.assistantMessageSelectors == null || cl.assistantMessageSelectors.Length == 0 ||
                        cl.copyButtonSelectors == null || cl.copyButtonSelectors.Length == 0 ||
                        cl.codeCopyButtonSelectors == null || cl.codeCopyButtonSelectors.Length == 0)
                    {
                        needsUpgrade = true;
                    }
                }
                if (needsUpgrade)
                {
                    ExtractEmbeddedTextResource("site-adapters.json", path, true);
                    raw = File.ReadAllText(path, Encoding.UTF8);
                    parsed = _json.Deserialize<Dictionary<string, SiteAdapterConfig>>(raw);
                }
                if (parsed != null) _adapters = parsed;
            }
            catch
            {
            }
        }

        private static void ExtractEmbeddedTextResource(string endsWithName, string targetPath, bool overwrite)
        {
            if (!overwrite && File.Exists(targetPath)) return;
            Assembly asm = Assembly.GetExecutingAssembly();
            string[] names = asm.GetManifestResourceNames();
            for (int i = 0; i < names.Length; i++)
            {
                if (names[i].EndsWith(endsWithName, StringComparison.OrdinalIgnoreCase))
                {
                    using (Stream s = asm.GetManifestResourceStream(names[i]))
                    using (FileStream fs = new FileStream(targetPath, FileMode.Create, FileAccess.Write))
                    {
                        s.CopyTo(fs);
                    }
                    return;
                }
            }
        }

        private static string ComputeSha256(string text)
        {
            using (SHA256 sha = SHA256.Create())
            {
                byte[] bytes = sha.ComputeHash(Encoding.UTF8.GetBytes(text ?? ""));
                StringBuilder sb = new StringBuilder(bytes.Length * 2);
                for (int i = 0; i < bytes.Length; i++)
                {
                    sb.Append(bytes[i].ToString("x2"));
                }
                return sb.ToString();
            }
        }
    }
}
