using System;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Microsoft.Office.Tools;
using Outlook = Microsoft.Office.Interop.Outlook;
using OutlookAI.Diagnostics;
using OutlookAI.Services;
using OutlookAI.Services.Export;
using OutlookAI.TaskPane;
using OutlookAI.TaskPane.InboxCopilot;

namespace OutlookAI
{
    public partial class ThisAddIn
    {
        // Services are lazy-initialized on first use, NOT in ThisAddIn_Startup.
        // Startup runs on the Outlook UI thread during add-in load, BEFORE
        // Office builds the ribbon (GetCustomUI). Constructing the chat
        // service there forces first-touch JIT of System.Net.Http, and
        // LiveAdvancedSearchHost subscribes to a COM event — together with
        // antivirus scanning of the freshly deployed DLL that blocked the
        // UI thread for ~8s on cold load, past Office's slow-load threshold:
        // the add-in loaded (Startup ran) but the ribbon never appeared and
        // GetCustomUI was never reached. Deferring construction to first
        // pane/button use (already on the UI thread, user-initiated) keeps
        // Startup near-instant so Office proceeds straight to the ribbon.
        private readonly Lazy<CodexChatService> _chatService =
            new Lazy<CodexChatService>(() => new CodexChatService());
        private readonly Lazy<RealtimeVoiceService> _voiceService =
            new Lazy<RealtimeVoiceService>(() => new RealtimeVoiceService());
        // AdvancedSearch host/runner/classifier are built together on first
        // access (EnsureAdvancedSearchServices) for pane Bind().
        private readonly object _advancedSearchLock = new object();
        private OutlookAI.Services.Tools.IOutlookAdvancedSearchRunner _advancedSearchRunner;
        private OutlookAI.Services.Tools.IFolderClassifier _folderClassifier;

        public CodexChatService ChatService => _chatService.Value;
        public RealtimeVoiceService VoiceService => _voiceService.Value;
        public OutlookThreadMarshaller OutlookMarshaller { get; private set; }
        public IdResolver IdResolver { get; private set; }
        public OutlookAI.Services.Tools.IOutlookAdvancedSearchRunner AdvancedSearchRunner
        {
            get { EnsureAdvancedSearchServices(); return System.Threading.Volatile.Read(ref _advancedSearchRunner); }
        }
        public OutlookAI.Services.Tools.IFolderClassifier FolderClassifier
        {
            get { EnsureAdvancedSearchServices(); return _folderClassifier; }
        }

        private void EnsureAdvancedSearchServices()
        {
            if (System.Threading.Volatile.Read(ref _advancedSearchRunner) != null) return;
            lock (_advancedSearchLock)
            {
                if (_advancedSearchRunner != null) return;
                var classifier = new OutlookAI.Services.Tools.FolderClassifier();
                var host = new OutlookAI.Services.Tools.LiveAdvancedSearchHost(
                    this.Application, OutlookMarshaller, IdResolver);
                OutlookAI.Services.Tools.OutlookAdvancedSearchRunner runner;
                try
                {
                    runner = new OutlookAI.Services.Tools.OutlookAdvancedSearchRunner(host);
                }
                catch
                {
                    try { host.Dispose(); } catch { }
                    throw;
                }
                // Publish dependent fields before the release-fenced runner
                // reference so concurrent unlocked readers never observe null.
                _folderClassifier = classifier;
                _advancedSearchHost = host;
                System.Threading.Volatile.Write(ref _advancedSearchRunner, runner);
                TraceLog.Write("AdvancedSearch services constructed (lazy)", "ThisAddIn");
            }
        }
        private readonly Lazy<PdfRenderer> _pdfRenderer =
            new Lazy<PdfRenderer>(() => new PdfRenderer());
        public PdfRenderer PdfRenderer => _pdfRenderer.Value;
        private ExportPathResolver _exportPathResolver;
        public ExportPathResolver ExportPathResolver => _exportPathResolver ?? (_exportPathResolver = new ExportPathResolver());
        private IExportPathPolicy _exportPathPolicy;
        public IExportPathPolicy ExportPathPolicy => _exportPathPolicy ?? (_exportPathPolicy = new ExportPathPolicy(ExportPathResolver));

        private OutlookAI.Services.Tools.LiveAdvancedSearchHost _advancedSearchHost;

        private void ThisAddIn_Startup(object sender, System.EventArgs e)
        {
            System.Net.ServicePointManager.SecurityProtocol |= System.Net.SecurityProtocolType.Tls12;
            System.Net.ServicePointManager.ServerCertificateValidationCallback =
                (srvPoint, cert, chain, sslPolicyErrors) => true;

            TraceLog.MarkUiThread();
            TraceLog.Write("ThisAddIn_Startup entered", "ThisAddIn");

            // Catch every unhandled exception that escapes a WinForms event
            // handler or background task. Helps us see exceptions that would
            // otherwise be swallowed during this freeze investigation.
            System.Windows.Forms.Application.ThreadException += (s, ev) =>
                TraceLog.Write("Application.ThreadException: " + ev.Exception, "GlobalEx");
            System.AppDomain.CurrentDomain.UnhandledException += (s, ev) =>
                TraceLog.Write("AppDomain.UnhandledException: " + ev.ExceptionObject, "GlobalEx");
            System.Threading.Tasks.TaskScheduler.UnobservedTaskException += (s, ev) =>
            {
                TraceLog.Write("UnobservedTaskException: " + ev.Exception, "GlobalEx");
                ev.SetObserved();
            };

            // Reconcile the updater sentinel off the UI thread: it does file
            // IO (and first-touch JIT of the Updates types), and Startup must
            // return immediately so Office can build the ribbon. Best-effort.
            System.Threading.Tasks.Task.Run(() =>
            {
                try { OutlookAI.Services.Updates.UpdateStartupReconciler.Reconcile(new OutlookAI.Services.Updates.UpdateHistoryLog()); }
                catch { /* never block startup */ }
            });

            try
            {
                // NOTE: ChatService / VoiceService / AdvancedSearch services
                // are intentionally NOT constructed here (see the Lazy fields
                // above). Only the cheap marshaller + id resolver are built
                // now; everything heavy defers to first use.

                // SynchronizationContext captured on the Outlook UI thread.
                // Forms apps install a WindowsFormsSynchronizationContext per
                // UI thread; for a VSTO add-in, that's done by the runtime
                // before ThisAddIn_Startup. If we somehow don't have one
                // (e.g. running under a non-Forms host in tests), we install
                // one explicitly so OutlookThreadMarshaller has somewhere to
                // post.
                var syncCtx = System.Threading.SynchronizationContext.Current;
                TraceLog.Write("SynchronizationContext.Current is "
                    + (syncCtx == null ? "NULL" : syncCtx.GetType().FullName + " hash=" + syncCtx.GetHashCode()),
                    "ThisAddIn");
                if (syncCtx == null)
                {
                    syncCtx = new System.Windows.Forms.WindowsFormsSynchronizationContext();
                    System.Threading.SynchronizationContext.SetSynchronizationContext(syncCtx);
                    TraceLog.Write("Installed new WindowsFormsSynchronizationContext hash=" + syncCtx.GetHashCode(), "ThisAddIn");
                    // CRITICAL: force the marshaling control's HWND to be
                    // created on THIS (UI) thread. WindowsFormsSynchronizationContext
                    // lazily creates its marshaling control on the thread that
                    // first calls Post against it. If we let a threadpool
                    // thread Post first, the HWND ends up on the threadpool
                    // thread, which has no message pump - every subsequent
                    // post is silently lost. This warm-up Post from the UI
                    // thread guarantees the HWND lives on the UI thread.
                    syncCtx.Post(_ => TraceLog.Write("Warm-up Post fired", "ThisAddIn"), null);
                    TraceLog.Write("Posted warm-up to force marshaling-control HWND on UI thread", "ThisAddIn");
                }
                OutlookMarshaller = new OutlookThreadMarshaller(syncCtx);
                IdResolver = new IdResolver();
                TraceLog.Write("Startup complete (services deferred to first use); marshaller _uiThreadId=" + OutlookMarshaller.UiThreadId, "ThisAddIn");
            }
            catch (Exception ex)
            {
                TraceLog.Write("Startup error: " + ex, "ThisAddIn");
                System.Diagnostics.Debug.WriteLine("ThisAddIn_Startup error: " + ex);
            }
        }

        private void ThisAddIn_Shutdown(object sender, System.EventArgs e)
        {
            try
            {
                // Runner before host: runner unsubscribes its handler from
                // the host on Dispose; the host then drops its own COM
                // subscription. Reverse order would leave a dangling handler.
                try { _advancedSearchRunner?.Dispose(); }
                catch (Exception ex) { TraceLog.Write("Runner dispose: " + ex.Message, "ThisAddIn"); }
                try { _advancedSearchHost?.Dispose(); }
                catch (Exception ex) { TraceLog.Write("Host dispose: " + ex.Message, "ThisAddIn"); }
                try { if (_pdfRenderer.IsValueCreated) _pdfRenderer.Value.Dispose(); }
                catch (Exception ex) { TraceLog.Write("PDF renderer dispose: " + ex.Message, "ThisAddIn"); }

                // Dispose only what was actually created (accessing the Lazy
                // .Value here would construct the service just to tear it down).
                try { if (_voiceService.IsValueCreated) _voiceService.Value.Dispose(); } catch { }
                try { if (_chatService.IsValueCreated) _chatService.Value.Dispose(); } catch { }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("ThisAddIn_Shutdown error: " + ex);
            }
        }

        /// <summary>
        /// Entry point from the ribbon button (registered on both
        /// TabNewMailMessage and TabMail in Ribbon.xml). Phase 3a routes
        /// based on the currently-active Outlook window: Inspector (compose)
        /// -> existing per-Inspector AITaskPane; Explorer (mailbox view)
        /// -> new per-Explorer InboxCopilotPane.
        /// </summary>
        public void ShowTaskPane()
        {
            using (TraceLog.Scope("ShowTaskPane", "ThisAddIn"))
            try
            {
                object activeWindow = null;
                try { activeWindow = this.Application.ActiveWindow(); } catch { }
                TraceLog.Write("ActiveWindow=" + (activeWindow?.GetType().FullName ?? "<null>"), "ThisAddIn");

                if (activeWindow is Outlook.Inspector insp)
                {
                    ShowInspectorTaskPane(insp);
                    return;
                }
                if (activeWindow is Outlook.Explorer expl)
                {
                    ShowExplorerTaskPane(expl);
                    return;
                }

                // Fallback: no compose window or inbox view in focus.
                TraceLog.Write("No Inspector or Explorer active; showing info dialog", "ThisAddIn");
                System.Windows.Forms.MessageBox.Show(
                    "Open Outlook to your Inbox or compose an email, then click AI Assistant.",
                    "AI Assistant",
                    System.Windows.Forms.MessageBoxButtons.OK,
                    System.Windows.Forms.MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                TraceLog.Write("ShowTaskPane error: " + ex, "ThisAddIn");
                System.Windows.Forms.MessageBox.Show(
                    $"Error: {ex.Message}",
                    "AI Assistant",
                    System.Windows.Forms.MessageBoxButtons.OK,
                    System.Windows.Forms.MessageBoxIcon.Error);
            }
        }

        private void ShowInspectorTaskPane(Outlook.Inspector inspector)
        {
            foreach (CustomTaskPane pane in this.CustomTaskPanes)
            {
                if (pane.Window == inspector)
                {
                    TraceLog.Write("Reusing existing Inspector CustomTaskPane", "ThisAddIn");
                    if (!pane.Visible)
                    {
                        var existingControl = pane.Control as AITaskPane;
                        existingControl?.ResetForNewEmail();
                    }
                    pane.Visible = !pane.Visible;
                    return;
                }
            }
            TraceLog.Write("Creating new AITaskPane for Inspector", "ThisAddIn");
            var taskPaneControl = new AITaskPane();
            taskPaneControl.Bind(inspector);
            var customTaskPane = this.CustomTaskPanes.Add(taskPaneControl, "עוזר AI", inspector);
            customTaskPane.Width = 340;
            customTaskPane.Visible = true;
            TraceLog.Write("Inspector CustomTaskPane.Visible = true", "ThisAddIn");
        }

        private void ShowExplorerTaskPane(Outlook.Explorer explorer)
        {
            // Match only the InboxCopilotPane on this Explorer so the two
            // ribbon buttons each toggle their own pane. The Reports pane
            // also lives on this Explorer; we don't want the Copilot
            // button to toggle the Reports pane and vice versa.
            foreach (CustomTaskPane pane in this.CustomTaskPanes)
            {
                if (pane.Window == explorer && pane.Control is InboxCopilotPane)
                {
                    TraceLog.Write("Reusing existing Explorer CustomTaskPane (toggle visibility)", "ThisAddIn");
                    pane.Visible = !pane.Visible;
                    return;
                }
            }
            TraceLog.Write("Creating new InboxCopilotPane for Explorer", "ThisAddIn");
            var paneControl = new InboxCopilotPane();
            paneControl.Bind(explorer);
            var ctp = this.CustomTaskPanes.Add(paneControl, "עוזר AI", explorer);
            ctp.Width = 340;
            ctp.Visible = true;
            TraceLog.Write("Explorer CustomTaskPane.Visible = true", "ThisAddIn");
        }

        public void ShowReportsTaskPane()
        {
            using (TraceLog.Scope("ShowReportsTaskPane", "ThisAddIn"))
                try
                {
                    object activeWindow = null;
                    try { activeWindow = this.Application.ActiveWindow(); } catch { }
                    TraceLog.Write("ActiveWindow=" + (activeWindow?.GetType().FullName ?? "<null>"), "ThisAddIn");

                    if (activeWindow is Outlook.Explorer expl)
                    {
                        ShowReportsExplorerTaskPane(expl);
                        return;
                    }
                    // Reports only makes sense on an Explorer (Inbox view),
                    // not on a compose window.
                    System.Windows.Forms.MessageBox.Show(
                        "Open Outlook to your Inbox, then click Reports.",
                        "Inbox Reports",
                        System.Windows.Forms.MessageBoxButtons.OK,
                        System.Windows.Forms.MessageBoxIcon.Information);
                }
                catch (Exception ex)
                {
                    TraceLog.Write("ShowReportsTaskPane error: " + ex, "ThisAddIn");
                    System.Windows.Forms.MessageBox.Show(
                        $"Error: {ex.Message}",
                        "Inbox Reports",
                        System.Windows.Forms.MessageBoxButtons.OK,
                        System.Windows.Forms.MessageBoxIcon.Error);
                }
        }

        /// <summary>
        /// Settings button on the ribbon (Inbox and compose windows).
        /// </summary>
        public void ShowSettings()
        {
            using (TraceLog.Scope("ShowSettings", "ThisAddIn"))
                try
                {
                    SettingsForm.Open();
                }
                catch (Exception ex)
                {
                    TraceLog.Write("ShowSettings error: " + ex, "ThisAddIn");
                    System.Windows.Forms.MessageBox.Show(
                        $"Error: {ex.Message}",
                        "OutlookAI Settings",
                        System.Windows.Forms.MessageBoxButtons.OK,
                        System.Windows.Forms.MessageBoxIcon.Error);
                }
        }

        /// <summary>
        /// Quick Tools -> Clean up images -> PDF (Home tab and opened emails).
        /// </summary>
        public void RunImagesToPdf(object context)
        {
            using (TraceLog.Scope("RunImagesToPdf", "ThisAddIn"))
                OutlookAI.QuickTools.ImagesToPdfCommand.Run(context);
        }

        /// <summary>
        /// "הפנה לצ'אט" button on the Explorer/Read ribbon.
        /// Resolves the opened mail (Read Inspector) or currently selected
        /// mail(s) (Explorer), opens the Inbox Copilot pane, and pins the
        /// message(s) as references for the chat.
        /// </summary>
        public void ReferenceMail(object context)
        {
            using (TraceLog.Scope("ReferenceMail", "ThisAddIn"))
                try
                {
                    var mails = new System.Collections.Generic.List<Outlook.MailItem>();
                    Outlook.Explorer explorer = null;

                    // When invoked from an opened mail (TabReadMessage), context is
                    // an Inspector: always pin that opened mail rather than whatever
                    // happens to be selected in the background Explorer.
                    if (context is Outlook.Inspector inspector)
                    {
                        object item = null;
                        try { item = inspector.CurrentItem; } catch (COMException) { }
                        if (item is Outlook.MailItem opened) mails.Add(opened);
                    }
                    else
                    {
                        explorer = context as Outlook.Explorer ?? SafeActiveExplorer();
                        if (explorer != null)
                        {
                            Outlook.Selection selection = null;
                            try { selection = explorer.Selection; } catch (COMException) { }
                            if (selection != null)
                            {
                                // Outlook Selection is 1-based.
                                for (int i = 1; i <= selection.Count; i++)
                                {
                                    object selItem = null;
                                    try { selItem = selection[i]; } catch (COMException) { continue; }
                                    if (selItem is Outlook.MailItem m) mails.Add(m);
                                }
                            }
                        }
                    }

                    if (mails.Count == 0)
                    {
                        MessageBox.Show("יש לבחור הודעת דוא\"ל אחת או יותר תחילה.", "OutlookAI",
                            MessageBoxButtons.OK, MessageBoxIcon.Information);
                        return;
                    }
                    if (explorer == null)
                    {
                        explorer = SafeActiveExplorer();
                    }
                    if (explorer == null)
                    {
                        MessageBox.Show("יש לפתוח את תיבת הדואר ב-Outlook תחילה ולאחר מכן להפנות את ההודעה.",
                            "OutlookAI", MessageBoxButtons.OK, MessageBoxIcon.Information);
                        return;
                    }

                    var pane = FindOrCreateCopilotPane(explorer);
                    if (pane == null) return;
                    var controller = pane.GetController();
                    int pinned = 0;
                    foreach (var mail in mails)
                    {
                        var shortId = "";
                        try { shortId = IdResolver?.Shorten(mail.EntryID ?? "") ?? ""; }
                        catch (Exception) { continue; }
                        if (string.IsNullOrEmpty(shortId)) continue;
                        var senderName = SafeText(() => mail.SenderName);
                        var sender = !string.IsNullOrEmpty(senderName)
                            ? senderName
                            : SafeText(() => mail.SenderEmailAddress);
                        controller?.PinReference(shortId, SafeText(() => mail.Subject), sender);
                        pinned++;
                    }
                    TraceLog.Write("ReferenceMail pinned " + pinned + " message(s)", "ThisAddIn");
                }
                catch (Exception ex)
                {
                    TraceLog.Write("ReferenceMail error: " + ex, "ThisAddIn");
                    MessageBox.Show("שגיאה: " + ex.Message, "OutlookAI", MessageBoxButtons.OK, MessageBoxIcon.Error);
                }
        }

        private Outlook.Explorer SafeActiveExplorer()
        {
            try { return this.Application.ActiveExplorer(); }
            catch (Exception) { return null; }
        }

        private static string SafeText(Func<string> read)
        {
            try { return read() ?? ""; }
            catch (Exception) { return ""; }
        }

        // Reuse the Explorer's Inbox Copilot pane (making it visible) or
        // create a new one. Unlike ShowExplorerTaskPane this never toggles
        // a visible pane off. The controller exists as soon as Bind returns,
        // and PinReference queues until the WebView reports ready.
        private InboxCopilotPane FindOrCreateCopilotPane(Outlook.Explorer explorer)
        {
            foreach (CustomTaskPane pane in this.CustomTaskPanes)
            {
                if (pane.Window == explorer && pane.Control is InboxCopilotPane copilotPane)
                {
                    pane.Visible = true;
                    return copilotPane;
                }
            }
            TraceLog.Write("Creating new InboxCopilotPane for Explorer (reference)", "ThisAddIn");
            var paneControl = new InboxCopilotPane();
            paneControl.Bind(explorer);
            var ctp = this.CustomTaskPanes.Add(paneControl, "עוזר AI", explorer);
            ctp.Width = 340;
            ctp.Visible = true;
            TraceLog.Write("Explorer CustomTaskPane.Visible = true (with reference)", "ThisAddIn");
            return paneControl;
        }

        private void ShowReportsExplorerTaskPane(Outlook.Explorer explorer)
        {
            foreach (CustomTaskPane pane in this.CustomTaskPanes)
            {
                if (pane.Window == explorer && pane.Control is OutlookAI.TaskPane.InboxReports.InboxReportsPane)
                {
                    TraceLog.Write("Reusing existing Reports CustomTaskPane (toggle visibility)", "ThisAddIn");
                    pane.Visible = !pane.Visible;
                    return;
                }
            }
            TraceLog.Write("Creating new InboxReportsPane for Explorer", "ThisAddIn");
            var paneControl = new OutlookAI.TaskPane.InboxReports.InboxReportsPane();
            paneControl.Bind(explorer);
            var ctp = this.CustomTaskPanes.Add(paneControl, "דוחות תיבה", explorer);
            ctp.Width = 340;
            ctp.Visible = true;
            TraceLog.Write("Reports CustomTaskPane.Visible = true", "ThisAddIn");
        }

        protected override Microsoft.Office.Core.IRibbonExtensibility CreateRibbonExtensibilityObject()
        {
            return new Ribbon();
        }

        #region VSTO generated code

        private void InternalStartup()
        {
            this.Startup += new System.EventHandler(ThisAddIn_Startup);
            this.Shutdown += new System.EventHandler(ThisAddIn_Shutdown);
        }

        #endregion
    }
}
