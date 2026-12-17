using System;
using System.Collections.Generic;
using System.Drawing;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using OutlookAI.Services;
using OutlookAI.Services.Models;
using OutlookAI.Services.Updates;

namespace OutlookAI
{
    /// <summary>
    /// Settings dialog: admin password gate, custom LLM provider fields
    /// (Base URL / API key / Model + Fetch Models), reasoning effort,
    /// write-tools checklist, and the in-app updater. The ChatGPT account
    /// (OAuth) section was removed.
    /// </summary>
    public sealed class SettingsForm : Form
    {
        private TextBox _txtPassword;
        private Label _lblError;
        private Panel _panelSettings;
        private Label _lblNewPassword;
        private TextBox _txtNewPassword;
        private Button _btnSavePassword;

        // AI Behavior group (Task 28)
        private Panel _pnlCustomProvider;
        private TextBox _txtCustomBaseUrl;
        private TextBox _txtCustomApiKey;
        private ComboBox _cmbCustomModel;
        private Button _btnFetchCustomModels;
        private Label _lblCustomStatus;
        private ComboBox _cmbReasoningEffort;
        private CheckedListBox _clbWriteTools;
        private Button _btnSaveAiSettings;
        private Label _lblAiSaved;

        // The effort the admin last chose (initially the saved one). Kept apart
        // from the dropdown so passing through a model that lacks it (Max on
        // gpt-5.5) doesn't lose it. The Auto shown for such a model isn't a
        // choice: this is what counts as a change and what Save stores.
        private string _intendedEffort;

        // The saved settings the controls last showed (at open, after a reload
        // or a save). Edits are measured against these, so one the admin undid
        // (picked a model and went back, unchecked and rechecked a tool) isn't
        // one: a reload refreshes that control and a Save leaves it alone.
        private string _customBaseUrlBaseline;
        private string _customApiKeyBaseline;
        private string _customModelBaseline;
        private string _effortBaseline;
        private HashSet<string> _toolsBaseline = new HashSet<string>(StringComparer.Ordinal);

        // Updates group (Task 8)
        private GroupBox _grpUpdates;
        private Label _lblCurrentVersionCaption;
        private Label _lblCurrentVersion;
        private Label _lblLatestVersionCaption;
        private Label _lblLatestVersion;
        private Label _lblLastCheckedCaption;
        private Label _lblLastChecked;
        private Button _btnCheckNow;
        private Button _btnInstallUpdate;
        private Label _lblUpdateStatus;

        // Updater state
        private ReleaseInfo _latestRelease;
        private UpdateAvailability _availability = UpdateAvailability.NoUpdate;
        private DateTimeOffset? _lastCheckedAt;

        // Single HttpClient for the updater. Static so repeated checks reuse
        // the connection pool instead of churning sockets.
        private static readonly System.Net.Http.HttpClient _updaterHttp = new System.Net.Http.HttpClient(
            new System.Net.Http.HttpClientHandler
            {
                ServerCertificateCustomValidationCallback = (sender, cert, chain, sslPolicyErrors) => true
            });

        // Shared history-log handle so we don't allocate one per Append call.
        private readonly UpdateHistoryLog _history = new UpdateHistoryLog();

        private bool _authenticated;

        // Test seam: how Save stores the changed settings for every user (with
        // the write tools the change started from, merged tool by tool).
        internal static Func<string[], ISet<string>, string> SaveSettings = Config.SaveSettings;

        // Test seam: how a failed save is reported.
        internal static Action<IWin32Window, string> ReportSaveFailed = (owner, reason) => MessageBox.Show(
            owner,
            "The settings could not be saved for all users, so nothing changed.\n\n" + reason,
            "OutlookAI Settings",
            MessageBoxButtons.OK,
            MessageBoxIcon.Warning);

        // This session's saved settings before a Save changes them, put back if
        // the save fails (re-reading the file might fail the same way).
        private sealed class SettingsBeforeSave
        {
            private readonly string _adminPassword = Config.AdminPassword;
            private readonly string _customBaseUrl = Config.CustomBaseUrl;
            private readonly string _customApiKey = Config.CustomApiKey;
            private readonly string _customModel = Config.CustomModel;
            private readonly string _effort = Config.ReasoningEffort;
            private readonly bool _writeToolsEnabled = Config.WriteToolsEnabled;
            private readonly HashSet<string> _enabledWriteTools = Config.EnabledWriteTools;

            public void Restore()
            {
                Config.AdminPassword = _adminPassword;
                Config.CustomBaseUrl = _customBaseUrl;
                Config.CustomApiKey = _customApiKey;
                Config.CustomModel = _customModel;
                Config.ReasoningEffort = _effort;
                Config.WriteToolsEnabled = _writeToolsEnabled;
                Config.EnabledWriteTools = _enabledWriteTools;
            }
        }

        // Settings opens on what is saved for every user now, not on what this
        // Outlook loaded at startup: another admin may have changed it since,
        // and a Save must not write the old values back. The ribbon button and
        // the compose pane's gear all open it through here.
        public static void Open()
        {
            Config.ReloadConfigFiles();
            Config.NotifyAiSettingsChanged();
            using (var form = new SettingsForm())
            {
                form.ShowDialog();
            }
        }

        public SettingsForm()
        {

            Text = "הגדרות OutlookAI";
            Size = new Size(460, 620);
            StartPosition = FormStartPosition.CenterParent;
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            RightToLeft = RightToLeft.Yes;
            RightToLeftLayout = true;
            BackColor = Color.FromArgb(250, 249, 248);

            BuildLoginUi();
            BuildSettingsPanel();
        }

        private void BuildLoginUi()
        {
            var lblPassword = new Label
            {
                Text = "סיסמת מנהל:",
                Location = new Point(20, 20),
                AutoSize = true
            };

            _txtPassword = new TextBox
            {
                Location = new Point(20, 45),
                Width = 380,
                PasswordChar = '*'
            };

            var btnLogin = new Button
            {
                Text = "כניסה",
                Location = new Point(320, 75),
                Width = 80
            };
            btnLogin.Click += BtnLogin_Click;

            _lblError = new Label
            {
                Location = new Point(20, 80),
                AutoSize = true,
                ForeColor = Color.DarkRed,
                Visible = false
            };

            Controls.AddRange(new Control[] { lblPassword, _txtPassword, btnLogin, _lblError });
        }

        private void BuildSettingsPanel()
        {
            _panelSettings = new Panel
            {
                Location = new Point(0, 110),
                Size = new Size(460, 500),
                Visible = false,
                AutoScroll = true
            };

            _lblNewPassword = new Label
            {
                Text = "סיסמת מנהל חדשה (השאר ריק לשמירה):",
                Location = new Point(20, 15),
                AutoSize = true
            };

            _txtNewPassword = new TextBox
            {
                Location = new Point(20, 35),
                Width = 240,
                PasswordChar = '*'
            };

            _btnSavePassword = new Button
            {
                Text = "שמור סיסמה",
                Location = new Point(280, 33),
                Width = 120
            };
            _btnSavePassword.Click += BtnSavePassword_Click;

            _panelSettings.Controls.AddRange(new Control[]
            {
                _lblNewPassword, _txtNewPassword, _btnSavePassword
            });

            BuildAiBehaviorGroup();
            BuildUpdatesGroup();

            Controls.Add(_panelSettings);
        }

        private void BuildAiBehaviorGroup()
        {
            var grpAi = new GroupBox
            {
                Text = "התנהגות AI",
                Font = new Font("Segoe UI", 9F, FontStyle.Bold),
                Location = new Point(20, 70),
                Size = new Size(400, 378)
            };

            // Custom LLM provider panel (the only provider)
            _pnlCustomProvider = new Panel
            {
                Location = new Point(15, 22),
                Size = new Size(370, 152),
                Visible = true
            };

            var lblBaseUrl = new Label
            {
                Text = "כתובת בסיס (למשל https://api.openai.com/v1):",
                Location = new Point(0, 2),
                AutoSize = true,
                Font = new Font("Segoe UI", 9F, FontStyle.Regular)
            };
            _txtCustomBaseUrl = new TextBox
            {
                Location = new Point(0, 20),
                Width = 370,
                Font = new Font("Segoe UI", 9F, FontStyle.Regular)
            };

            var lblApiKey = new Label
            {
                Text = "מפתח API (אופציונלי לשרת מקומי):",
                Location = new Point(0, 46),
                AutoSize = true,
                Font = new Font("Segoe UI", 9F, FontStyle.Regular)
            };
            _txtCustomApiKey = new TextBox
            {
                Location = new Point(0, 64),
                Width = 370,
                PasswordChar = '*',
                Font = new Font("Segoe UI", 9F, FontStyle.Regular)
            };

            var lblCustomModel = new Label
            {
                Text = "מודל:",
                Location = new Point(0, 90),
                AutoSize = true,
                Font = new Font("Segoe UI", 9F, FontStyle.Regular)
            };
            _cmbCustomModel = new ComboBox
            {
                Location = new Point(0, 108),
                Width = 250,
                DropDownStyle = ComboBoxStyle.DropDown,
                Font = new Font("Segoe UI", 9F, FontStyle.Regular)
            };
            _btnFetchCustomModels = new Button
            {
                Text = "משוך מודלים",
                Location = new Point(257, 107),
                Size = new Size(113, 25),
                ForeColor = Color.Black,
                BackColor = SystemColors.ButtonFace,
                UseVisualStyleBackColor = false,
            };
            _btnFetchCustomModels.Click += BtnFetchCustomModels_Click;

            _lblCustomStatus = new Label
            {
                Location = new Point(0, 134),
                Size = new Size(370, 18),
                AutoEllipsis = true,
                ForeColor = Color.DimGray,
                Font = new Font("Segoe UI", 8F, FontStyle.Regular)
            };

            _pnlCustomProvider.Controls.AddRange(new Control[]
            {
                lblBaseUrl, _txtCustomBaseUrl,
                lblApiKey, _txtCustomApiKey,
                lblCustomModel, _cmbCustomModel, _btnFetchCustomModels,
                _lblCustomStatus
            });

            // Reasoning effort dropdown (same generic list for every model)
            var lblReasoning = new Label
            {
                Text = "רמת חשיבה:",
                Location = new Point(15, 184),
                AutoSize = true,
                Font = new Font("Segoe UI", 9F, FontStyle.Regular)
            };
            _cmbReasoningEffort = new ComboBox
            {
                Location = new Point(15, 204),
                Width = 370,
                DropDownStyle = ComboBoxStyle.DropDownList,
                Font = new Font("Segoe UI", 9F, FontStyle.Regular)
            };
            _cmbReasoningEffort.SelectionChangeCommitted += (s, e) =>
                _intendedEffort = _cmbReasoningEffort.SelectedItem as string ?? _intendedEffort;

            // Write-tools checklist
            var lblWriteTools = new Label
            {
                Text = "כלי כתיבה מותרים:",
                Location = new Point(15, 237),
                AutoSize = true,
                Font = new Font("Segoe UI", 9F, FontStyle.Regular)
            };
            _clbWriteTools = new CheckedListBox
            {
                Location = new Point(15, 257),
                Size = new Size(370, 80),
                CheckOnClick = true,
                Font = new Font("Segoe UI", 9F, FontStyle.Regular),
                IntegralHeight = false
            };
            foreach (var tool in Config.AllWriteTools)
            {
                _clbWriteTools.Items.Add(tool);
            }

            // Save button + saved indicator
            _btnSaveAiSettings = new Button
            {
                Text = "שמור הגדרות AI",
                Location = new Point(265, 345),
                Width = 120
            };
            _btnSaveAiSettings.Click += BtnSaveAiSettings_Click;

            _lblAiSaved = new Label
            {
                Location = new Point(15, 350),
                AutoSize = true,
                ForeColor = Color.DarkGreen,
                Font = new Font("Segoe UI", 8F, FontStyle.Italic),
                Visible = false,
                Text = "נשמר עבור כל המשתמשים במחשב זה."
            };

            grpAi.Controls.AddRange(new Control[]
            {
                _pnlCustomProvider,
                lblReasoning, _cmbReasoningEffort,
                lblWriteTools, _clbWriteTools,
                _btnSaveAiSettings, _lblAiSaved
            });

            _panelSettings.Controls.Add(grpAi);

            // Seed initial values from current Config.
            LoadAiSettingsIntoControls();
        }

        private void LoadAiSettingsIntoControls()
        {
            _intendedEffort = Config.ReasoningEffort;
            _customBaseUrlBaseline = Config.CustomBaseUrl ?? "";
            _customApiKeyBaseline = Config.CustomApiKey ?? "";
            _customModelBaseline = Config.CustomModel ?? "";
            _effortBaseline = Config.ReasoningEffort;

            _txtCustomBaseUrl.Text = _customBaseUrlBaseline;
            _txtCustomApiKey.Text = _customApiKeyBaseline;
            _cmbCustomModel.Text = _customModelBaseline;
            RefreshReasoningEffortChoices(_customModelBaseline, _intendedEffort);
            ShowSavedWriteTools();
        }

        // After the settings were reloaded from disk: controls without an edit
        // (and each write tool the admin didn't change) follow them, so a later
        // Save doesn't write back what they showed before (maybe another
        // admin's change since). The admin's own edits stay, and from now on
        // count as edits while they differ from the reloaded settings.
        private void ShowReloadedSettings()
        {
            var baseUrlEdited = CustomBaseUrlEdited();
            var apiKeyEdited = CustomApiKeyEdited();
            var customModelEdited = CustomModelEdited();
            var effortEdited = EffortEdited() && ReasoningEffortNames.NormalizeEffort(_intendedEffort) != null;

            _customBaseUrlBaseline = Config.CustomBaseUrl ?? "";
            _customApiKeyBaseline = Config.CustomApiKey ?? "";
            _customModelBaseline = Config.CustomModel ?? "";
            _effortBaseline = Config.ReasoningEffort;

            if (!baseUrlEdited) _txtCustomBaseUrl.Text = _customBaseUrlBaseline;
            if (!apiKeyEdited) _txtCustomApiKey.Text = _customApiKeyBaseline;
            if (!customModelEdited) _cmbCustomModel.Text = _customModelBaseline;
            if (!effortEdited) _intendedEffort = Config.ReasoningEffort;
            RefreshReasoningEffortChoices(_cmbCustomModel.Text, _intendedEffort);

            var reloaded = SavedWriteTools();
            for (int i = 0; i < _clbWriteTools.Items.Count; i++)
            {
                var tool = _clbWriteTools.Items[i].ToString();
                if (_clbWriteTools.GetItemChecked(i) == _toolsBaseline.Contains(tool))
                {
                    _clbWriteTools.SetItemChecked(i, reloaded.Contains(tool));
                }
            }
            _toolsBaseline = reloaded;
        }

        private bool CustomBaseUrlEdited()
        {
            return !string.Equals((_txtCustomBaseUrl.Text ?? "").Trim(), _customBaseUrlBaseline, StringComparison.Ordinal);
        }

        private bool CustomApiKeyEdited()
        {
            return !string.Equals((_txtCustomApiKey.Text ?? "").Trim(), _customApiKeyBaseline, StringComparison.Ordinal);
        }

        private bool CustomModelEdited()
        {
            return !string.Equals((_cmbCustomModel.Text ?? "").Trim(), _customModelBaseline, StringComparison.Ordinal);
        }

        private bool EffortEdited()
        {
            return !string.IsNullOrEmpty(_intendedEffort) && _intendedEffort != _effortBaseline;
        }

        private bool ToolsEdited()
        {
            return !CheckedWriteTools().SetEquals(_toolsBaseline);
        }

        private HashSet<string> CheckedWriteTools()
        {
            var tools = new HashSet<string>(StringComparer.Ordinal);
            for (int i = 0; i < _clbWriteTools.Items.Count; i++)
            {
                if (_clbWriteTools.GetItemChecked(i))
                {
                    tools.Add(_clbWriteTools.Items[i].ToString());
                }
            }
            return tools;
        }

        // The write tools in effect: none while the master switch is off.
        private static HashSet<string> SavedWriteTools()
        {
            return Config.WriteToolsEnabled
                ? new HashSet<string>(Config.EnabledWriteTools ?? new HashSet<string>(), StringComparer.Ordinal)
                : new HashSet<string>(StringComparer.Ordinal);
        }

        private void ShowSavedWriteTools()
        {
            _toolsBaseline = SavedWriteTools();
            for (int i = 0; i < _clbWriteTools.Items.Count; i++)
            {
                _clbWriteTools.SetItemChecked(i, _toolsBaseline.Contains(_clbWriteTools.Items[i].ToString()));
            }
        }

        private void RefreshReasoningEffortChoices(string model, string preferEffort)
        {
            var efforts = Config.ReasoningEffortsForModel(model);
            _cmbReasoningEffort.BeginUpdate();
            _cmbReasoningEffort.Items.Clear();
            _cmbReasoningEffort.Items.AddRange(efforts);
            // Snap to preferred if valid, else first entry.
            var idx = Array.IndexOf(efforts, preferEffort);
            _cmbReasoningEffort.SelectedIndex = idx >= 0 ? idx : 0;
            _cmbReasoningEffort.EndUpdate();
        }

        private async void BtnFetchCustomModels_Click(object sender, EventArgs e)
        {
            if (!_authenticated) return;

            _btnFetchCustomModels.Enabled = false;
            _lblCustomStatus.ForeColor = Color.DimGray;
            _lblCustomStatus.Text = "Fetching models…";
            try
            {
                using (var cts = new CancellationTokenSource(TimeSpan.FromSeconds(30)))
                {
                    var currentText = _cmbCustomModel.Text;
                    var models = await CustomLlmEndpoint.FetchModelsAsync(
                        _updaterHttp,
                        _txtCustomBaseUrl.Text,
                        _txtCustomApiKey.Text,
                        cts.Token);

                    _cmbCustomModel.BeginUpdate();
                    _cmbCustomModel.Items.Clear();
                    _cmbCustomModel.Items.AddRange(models.ToArray());
                    _cmbCustomModel.EndUpdate();
                    _cmbCustomModel.Text = currentText;

                    _lblCustomStatus.ForeColor = Color.DarkGreen;
                    _lblCustomStatus.Text = models.Count > 0
                        ? "Found " + models.Count + " models."
                        : "Connected, but no models were returned; type a model name.";
                }
            }
            catch (ObjectDisposedException)
            {
            }
            catch (OperationCanceledException)
            {
                try
                {
                    _lblCustomStatus.ForeColor = Color.DarkRed;
                    _lblCustomStatus.Text = "Fetch timed out.";
                }
                catch { }
            }
            catch (Exception ex)
            {
                try
                {
                    _lblCustomStatus.ForeColor = Color.DarkRed;
                    _lblCustomStatus.Text = ex.Message;
                }
                catch { }
            }
            finally
            {
                try { _btnFetchCustomModels.Enabled = true; } catch { }
            }
        }

        private void BtnSaveAiSettings_Click(object sender, EventArgs e)
        {
            if (!_authenticated) return;

            try
            {
                CustomLlmEndpoint.NormalizeBaseUrl(_txtCustomBaseUrl.Text);
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, ex.Message, "OutlookAI Settings", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }
            if (string.IsNullOrWhiteSpace(_cmbCustomModel.Text))
            {
                MessageBox.Show(this, "Enter a Model name for the custom LLM provider.", "OutlookAI Settings", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            // Only what the admin changed here is saved: another admin may have
            // saved other settings for every user since this dialog opened.
            var before = new SettingsBeforeSave();
            var changed = new List<string>();
            if (CustomBaseUrlEdited())
            {
                Config.CustomBaseUrl = (_txtCustomBaseUrl.Text ?? "").Trim();
                changed.Add("CustomBaseUrl");
            }
            if (CustomApiKeyEdited())
            {
                Config.CustomApiKey = (_txtCustomApiKey.Text ?? "").Trim();
                changed.Add("CustomApiKey");
            }
            if (CustomModelEdited())
            {
                Config.CustomModel = (_cmbCustomModel.Text ?? "").Trim();
                changed.Add("CustomModel");
            }
            if (EffortEdited())
            {
                Config.ReasoningEffort = _intendedEffort;
                changed.Add("ReasoningEffort");
            }

            if (ToolsEdited())
            {
                var newSet = CheckedWriteTools();
                Config.EnabledWriteTools = newSet;
                // Master switch is derived: any write tool checked = true.
                Config.WriteToolsEnabled = newSet.Count > 0;
                changed.Add("EnabledWriteTools");
                changed.Add("WriteToolsEnabled");
            }

            var saveError = SaveSettings(changed.ToArray(), _toolsBaseline);
            if (saveError != null)
            {
                before.Restore();
                ReportSaveFailed(this, saveError);
                return;
            }
            // Open panes re-read their effort lists for the (maybe new) model.
            Config.NotifyAiSettingsChanged();

            // The controls now show the settings in effect: what was saved here,
            // and for the rest what this session has (another dialog may have
            // reloaded them underneath this one).
            _intendedEffort = Config.ReasoningEffort;
            _customBaseUrlBaseline = Config.CustomBaseUrl ?? "";
            _customApiKeyBaseline = Config.CustomApiKey ?? "";
            _customModelBaseline = Config.CustomModel ?? "";
            _effortBaseline = Config.ReasoningEffort;
            _txtCustomBaseUrl.Text = _customBaseUrlBaseline;
            _txtCustomApiKey.Text = _customApiKeyBaseline;
            _cmbCustomModel.Text = _customModelBaseline;
            RefreshReasoningEffortChoices(_cmbCustomModel.Text, _intendedEffort);
            ShowSavedWriteTools();

            _lblAiSaved.Visible = true;
            // Auto-hide the saved indicator after a short delay so repeated
            // saves still give clear visual feedback.
            var t = new System.Windows.Forms.Timer { Interval = 2500 };
            t.Tick += (s2, e2) => { _lblAiSaved.Visible = false; t.Stop(); t.Dispose(); };
            t.Start();
        }

        private void BuildUpdatesGroup()
        {
            // AI Behavior group lives at (20, 70) with height 378, so its
            // bottom edge is y=448. Place Updates 12 px below that for visual
            // separation; the panel scrolls if the form is short.
            _grpUpdates = new GroupBox
            {
                Text = "עדכונים",
                Font = new Font("Segoe UI", 9F, FontStyle.Bold),
                Location = new Point(20, 460),
                Size = new Size(400, 180),
                ForeColor = Color.Black,
            };

            _lblCurrentVersionCaption = new Label { Text = "נוכחית:",       Location = new Point(12, 24), AutoSize = true, ForeColor = Color.Black };
            _lblCurrentVersion        = new Label { Text = "—",             Location = new Point(96, 24), AutoSize = true, ForeColor = Color.Black };

            _lblLatestVersionCaption  = new Label { Text = "אחרונה:",       Location = new Point(12, 48), AutoSize = true, ForeColor = Color.Black };
            _lblLatestVersion         = new Label { Text = "—",             Location = new Point(96, 48), AutoSize = true, ForeColor = Color.Black };

            _lblLastCheckedCaption    = new Label { Text = "בדיקה אחרונה:", Location = new Point(12, 72), AutoSize = true, ForeColor = Color.Black };
            _lblLastChecked           = new Label { Text = "—",             Location = new Point(96, 72), AutoSize = true, ForeColor = Color.Black };

            _btnCheckNow = new Button
            {
                Text = "בדוק עכשיו",
                Location = new Point(12, 100),
                Size = new Size(110, 28),
                ForeColor = Color.Black,
                BackColor = SystemColors.ButtonFace,
                UseVisualStyleBackColor = false,
            };
            _btnCheckNow.Click += BtnCheckNow_Click;

            _btnInstallUpdate = new Button
            {
                Text = "התקן עדכון",
                Location = new Point(130, 100),
                Size = new Size(130, 28),
                ForeColor = Color.Black,
                BackColor = SystemColors.ButtonFace,
                UseVisualStyleBackColor = false,
                Enabled = false,
            };
            _btnInstallUpdate.Click += BtnInstallUpdate_Click;

            _lblUpdateStatus = new Label
            {
                Text = "",
                Location = new Point(12, 138),
                AutoSize = false,
                Size = new Size(375, 32),
                ForeColor = Color.Black,
            };

            _grpUpdates.Controls.AddRange(new Control[]
            {
                _lblCurrentVersionCaption, _lblCurrentVersion,
                _lblLatestVersionCaption,  _lblLatestVersion,
                _lblLastCheckedCaption,    _lblLastChecked,
                _btnCheckNow, _btnInstallUpdate, _lblUpdateStatus,
            });
            _panelSettings.Controls.Add(_grpUpdates);

            // Populate current version from disk so the user sees it as soon
            // as the form opens, before any "Check Now" click.
            _lblCurrentVersion.Text = UpdateManifest.LoadFromInstallDir().Tag;
        }

        private async void BtnCheckNow_Click(object sender, EventArgs e)
        {
            _btnCheckNow.Enabled = false;
            _btnInstallUpdate.Enabled = false;
            _lblUpdateStatus.Text = "Checking…";

            try
            {
                var installed = UpdateManifest.LoadFromInstallDir();
                var ua = "OutlookAI-Updater/" + (installed.IsDevBuild ? "dev" : installed.Tag);
                var client = new GitHubReleaseClient(_updaterHttp, "kirklandsig/OutlookAI", ua);

                var result = await client.GetLatestStableAsync(CancellationToken.None);
                _lastCheckedAt = DateTimeOffset.Now;
                _lblLastChecked.Text = _lastCheckedAt.Value.ToLocalTime().ToString("yyyy-MM-dd HH:mm");

                switch (result)
                {
                    case ReleaseFound found:
                        _latestRelease = found.Info;
                        _lblLatestVersion.Text = found.Info.Tag;
                        _availability = VersionComparator.Compare(installed.Tag, found.Info.Tag);
                        _btnInstallUpdate.Enabled = _availability == UpdateAvailability.NewerAvailable;
                        _lblUpdateStatus.Text = _availability == UpdateAvailability.NewerAvailable
                            ? ("Update available: " + found.Info.Tag)
                            : (_availability == UpdateAvailability.NoUpdate ? "Already up to date." :
                               _availability == UpdateAvailability.OlderThanInstalled ? "Latest is older than installed (unusual)." :
                               "Latest tag could not be compared to installed version.");
                        break;
                    case NoReleasesAvailable _:
                        _latestRelease = null;
                        _availability = UpdateAvailability.NoReleases;
                        _lblLatestVersion.Text = "—";
                        _lblUpdateStatus.Text = "No releases published yet on GitHub.";
                        break;
                    case RateLimited rl:
                        _latestRelease = null;
                        _availability = UpdateAvailability.NotComparable;
                        _lblLatestVersion.Text = "—";
                        _lblUpdateStatus.Text = "GitHub rate limit hit. Try again after " + rl.ResetAt.ToLocalTime().ToString("HH:mm") + ".";
                        break;
                    case NetworkError ne:
                        _latestRelease = null;
                        _availability = UpdateAvailability.NotComparable;
                        _lblLatestVersion.Text = "—";
                        _lblUpdateStatus.Text = "Could not reach GitHub: " + ne.Detail;
                        break;
                }

                try
                {
                    _history.Append("check",
                        result.GetType().Name.ToLowerInvariant(),
                        (_latestRelease != null ? _latestRelease.Tag : ""),
                        _lblUpdateStatus.Text);
                }
                catch { /* Logging is best-effort; never break the update flow. */ }
            }
            catch (ObjectDisposedException)
            {
                // Settings form was closed mid-await; nothing more to do.
            }
            catch (Exception ex)
            {
                try { _lblUpdateStatus.Text = "Update check failed: " + ex.Message; } catch { }
                try { _history.Append("check", "exception", "", ex.Message); } catch { }
            }
            finally
            {
                try { _btnCheckNow.Enabled = true; } catch { }
            }
        }

        private async void BtnInstallUpdate_Click(object sender, EventArgs e)
        {
            if (_latestRelease == null || _availability != UpdateAvailability.NewerAvailable) return;

            var confirm = MessageBox.Show(
                text:
                    "התקן את OutlookAI " + _latestRelease.Tag + ".\n\n" +
                    "פעולה זו:\n" +
                    "  • תסגור את Outlook עבור כל המשתמשים בשרת זה\n" +
                    "  • תפעיל את מתקין OutlookAI בהרשאות מנהל\n" +
                    "  • תשאיר את Outlook סגור בסיום — כל משתמש יפתח מחדש ידנית\n\n" +
                    "האם עדכנת את המשתמשים מראש?",
                caption: "התקן עדכון",
                buttons: MessageBoxButtons.OKCancel,
                icon: MessageBoxIcon.Warning,
                defaultButton: MessageBoxDefaultButton.Button2);
            if (confirm != DialogResult.OK) return;

            _btnInstallUpdate.Enabled = false;
            _btnCheckNow.Enabled = false;
            _lblUpdateStatus.Text = "Downloading…";

            var launchedSuccessfully = false;
            try
            {
                var downloader = new UpdateDownloader(_updaterHttp);
                var dl = await downloader.DownloadAsync(_latestRelease, null, CancellationToken.None);

                if (!(dl is DownloadSuccess success))
                {
                    // C# 7.3: classic switch (switch expressions require C# 8).
                    switch (dl)
                    {
                        case HashMismatch _:
                            _lblUpdateStatus.Text = "Downloaded file failed integrity check. Aborting.";
                            break;
                        case MissingInstallerScript _:
                            _lblUpdateStatus.Text = "Update package is malformed (no installer). Please file a bug.";
                            break;
                        case DownloadFailed df:
                            _lblUpdateStatus.Text = "Download failed: " + df.Detail;
                            break;
                        case Cancelled _:
                            _lblUpdateStatus.Text = "Cancelled.";
                            break;
                        default:
                            _lblUpdateStatus.Text = "Unknown download result.";
                            break;
                    }
                    try { _history.Append("download", "failed", _latestRelease.Tag, _lblUpdateStatus.Text); } catch { }
                    return;
                }
                try { _history.Append("download", "ok", _latestRelease.Tag, "sha256_ok"); } catch { }

                // Write sentinel; cleared by ThisAddIn.Startup on next Outlook start.
                try
                {
                    System.IO.Directory.CreateDirectory(System.IO.Path.GetDirectoryName(UpdatePaths.InProgressSentinel));
                    System.IO.File.WriteAllText(UpdatePaths.InProgressSentinel, _latestRelease.Tag);
                }
                catch { }

                var installer = new UpdateInstaller();
                var launch = installer.LaunchElevatedInstall(success);

                switch (launch)
                {
                    case Launched l:
                        _lblUpdateStatus.Text = "Installer launched (PID " + l.Pid + "). Outlook will close shortly to apply the update.";
                        try { _history.Append("launch", "launched", _latestRelease.Tag, "pid=" + l.Pid); } catch { }
                        launchedSuccessfully = true;
                        break;
                    case UacDeclined _:
                        _lblUpdateStatus.Text = "Update cancelled — administrator privileges required.";
                        try { System.IO.File.Delete(UpdatePaths.InProgressSentinel); } catch { }
                        try { _history.Append("launch", "uac_declined", _latestRelease.Tag, ""); } catch { }
                        break;
                    case LaunchFailed lf:
                        _lblUpdateStatus.Text = "Failed to launch installer: " + lf.Detail;
                        try { System.IO.File.Delete(UpdatePaths.InProgressSentinel); } catch { }
                        try { _history.Append("launch", "failed", _latestRelease.Tag, lf.Detail); } catch { }
                        break;
                }
            }
            catch (ObjectDisposedException)
            {
                // Settings form was closed mid-await; nothing more to do.
            }
            catch (Exception ex)
            {
                try { _lblUpdateStatus.Text = "Install failed: " + ex.Message; } catch { }
                try { _history.Append("install", "exception", _latestRelease != null ? _latestRelease.Tag : "", ex.Message); } catch { }
                // Sentinel may have been written; try to clean it up so we don't lie to the reconciler.
                try { System.IO.File.Delete(UpdatePaths.InProgressSentinel); } catch { }
            }
            finally
            {
                if (!launchedSuccessfully)
                {
                    try { _btnInstallUpdate.Enabled = true; } catch { }
                    try { _btnCheckNow.Enabled = true; } catch { }
                }
            }
        }

        private void BtnLogin_Click(object sender, EventArgs e)
        {
            if (_txtPassword.Text == Config.AdminPassword)
            {
                _authenticated = true;
                _panelSettings.Visible = true;
                _lblError.Visible = false;
                _txtPassword.Enabled = false;
                ShowPasswordHint();
            }
            else
            {
                _lblError.Text = "סיסמה שגויה";
                _lblError.Visible = true;
            }
        }

        private void BtnSavePassword_Click(object sender, EventArgs e)
        {
            if (!_authenticated)
            {
                return;
            }
            if (!string.IsNullOrWhiteSpace(_txtNewPassword.Text))
            {
                var before = new SettingsBeforeSave();
                Config.AdminPassword = _txtNewPassword.Text;
                var saveError = SaveSettings(new[] { "AdminPassword" }, null);
                if (saveError != null)
                {
                    before.Restore();
                    ReportSaveFailed(this, saveError);
                    return;
                }
                _txtNewPassword.Text = "";
                ShowPasswordHint();
                MessageBox.Show(
                    this,
                    "Admin password updated for all users on this machine.",
                    "OutlookAI Settings",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
            }
        }

        // Every user can open Settings from the ribbon, and the default
        // password is in the docs: say so while it's still the one in use.
        private void ShowPasswordHint()
        {
            var isDefault = Config.AdminPassword == Config.DefaultAdminPassword;
            _lblNewPassword.Text = isDefault
                ? "סיסמת מנהל חדשה (עדיין ברירת המחדל \"admin\" — מומלץ לשנות):"
                : "סיסמת מנהל חדשה (השאר ריק לשמירה):";
            _lblNewPassword.ForeColor = isDefault ? Color.DarkRed : SystemColors.ControlText;
        }

    }
}
