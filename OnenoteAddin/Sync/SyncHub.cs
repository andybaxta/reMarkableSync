using RemarkableSync.Sync;
using System;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using Application = Microsoft.Office.Interop.OneNote.Application;

namespace RemarkableSync.OnenoteAddin.Sync
{
    /// <summary>
    /// Shared sync state and background worker for the add-in process. One sync, import or
    /// upload runs at a time (Busy), so the timer never collides with something the user started.
    /// </summary>
    internal static class SyncHub
    {
        private static readonly NLog.Logger Logger = NLog.LogManager.GetCurrentClassLogger();
        private static readonly AutoResetEvent Wake = new AutoResetEvent(false);
        private static Thread _worker;
        private static volatile bool _stop;
        private static volatile bool _runRequested;
        private static CancellationTokenSource _cts;
        private static string _status = "Waiting for first sync";

        public static Application Application { get; private set; }
        public static string SettingsRegPath { get; private set; }
        public static SyncState State { get; private set; } = SyncState.Load();
        public static readonly SemaphoreSlim Busy = new SemaphoreSlim(1, 1);
        public static DateTime? NextRun { get; private set; }

        public static event Action<string> StatusChanged;

        public static string Status
        {
            get { return _status; }
        }

        public static void Start(Application application, string settingsRegPath)
        {
            Application = application;
            SettingsRegPath = settingsRegPath;
            if (_worker != null)
            {
                return;
            }
            _stop = false;
            _worker = new Thread(Loop) { IsBackground = true, Name = "reMarkable sync" };
            _worker.SetApartmentState(ApartmentState.STA);
            _worker.Start();
        }

        public static void Stop()
        {
            _stop = true;
            _cts?.Cancel();
            Wake.Set();
        }

        /// <summary>Run a sync as soon as possible (ribbon "Sync now", window button).</summary>
        public static void SyncNow()
        {
            _runRequested = true;
            Wake.Set();
        }

        /// <summary>Re-read the interval / auto-sync setting without running a sync.</summary>
        public static void SettingsChanged()
        {
            State.Save();
            Wake.Set();
        }

        private static void Loop()
        {
            bool first = true;
            while (!_stop)
            {
                bool auto = State.Settings.AutoSync;
                int waitMs = first ? 45000 : Math.Max(1, State.Settings.IntervalMinutes) * 60000;
                NextRun = auto ? DateTime.Now.AddMilliseconds(waitMs) : (DateTime?)null;
                RaiseStatus();

                bool woken = Wake.WaitOne(auto ? waitMs : Timeout.Infinite);
                if (_stop)
                {
                    break;
                }
                if (woken && !_runRequested)
                {
                    continue; // settings changed: recompute the wait
                }
                first = false;
                _runRequested = false;
                if (!woken && !State.Settings.AutoSync)
                {
                    continue;
                }
                RunOnce();
            }
        }

        private static void RunOnce()
        {
            if (!Busy.Wait(0))
            {
                SetStatus("Another reMarkable operation is running; will sync later");
                return;
            }
            try
            {
                _cts = new CancellationTokenSource();
                SetStatus("Syncing…");
                var engine = new SyncEngine(Application, SettingsRegPath);
                string result = engine.RunAsync(State, _cts.Token, new ActionProgress(SetStatus)).GetAwaiter().GetResult();
                SetStatus($"Last sync {DateTime.Now:HH:mm}: {result}");
            }
            catch (OperationCanceledException)
            {
                SetStatus("Sync cancelled");
            }
            catch (Exception err)
            {
                Logger.Error($"Sync failed: {err}");
                State.Log("Sync failed: " + err.Message, "error");
                State.Save();
                SetStatus("Sync failed: " + err.Message);
            }
            finally
            {
                Busy.Release();
            }
        }

        /// <summary>
        /// Publishes a OneNote page (or section) as PDF and uploads it to the reMarkable folder
        /// chosen in settings. Annotations made on the tablet come back to the page on later syncs.
        /// </summary>
        public static async Task<string> SendToRemarkableAsync(string hierarchyId, bool isPage, Action<string> progress)
        {
            if (!await Busy.WaitAsync(TimeSpan.FromMinutes(3)))
            {
                throw new Exception("Another reMarkable operation is still running. Try again in a moment.");
            }
            string pdfPath = null;
            try
            {
                var helper = new OneNoteHelper(Application);
                string title = isPage ? helper.GetPageTitle(hierarchyId) : "OneNote section";
                if (string.IsNullOrWhiteSpace(title))
                {
                    title = "OneNote page";
                }

                progress?.Invoke($"Exporting “{title}” as PDF…");
                string folder = Path.Combine(Path.GetTempPath(), "remarkableSync");
                Directory.CreateDirectory(folder);
                pdfPath = Path.Combine(folder, Guid.NewGuid().ToString("N") + ".pdf");
                helper.PublishPdf(hierarchyId, pdfPath);
                byte[] pdf = File.ReadAllBytes(pdfPath);

                progress?.Invoke($"Uploading “{title}” to reMarkable…");
                using (RmCloudDataSource source = new SyncEngine(Application, SettingsRegPath).CreateDataSource())
                {
                    RmCloudWriter writer = await source.GetWriterAsync();
                    RmUploadResult result = await writer.UploadDocumentAsync(title, State.Settings.SendFolderId, "pdf", pdf, CancellationToken.None);
                    lock (State)
                    {
                        State.Docs[result.Id] = new SyncedDoc
                        {
                            RmDocId = result.Id,
                            Name = title,
                            Hash = result.Hash,
                            Kind = "sent",
                            SourcePageId = isPage ? hierarchyId : "",
                            LastSynced = DateTime.Now
                        };
                    }
                }

                string message = $"Sent “{title}” to reMarkable › {State.Settings.SendFolderName}";
                State.Log(message);
                State.Save();
                SetStatus(message);
                return message;
            }
            finally
            {
                if (pdfPath != null)
                {
                    try { File.Delete(pdfPath); } catch { }
                }
                Busy.Release();
            }
        }

        /// <summary>Runs work on its own STA thread so ribbon callbacks return immediately.</summary>
        public static void RunInBackground(Action work)
        {
            var thread = new Thread(() =>
            {
                try
                {
                    work();
                }
                catch (Exception err)
                {
                    Logger.Error(err.ToString());
                    Notify("reMarkable", err.Message, true);
                }
            })
            { IsBackground = true };
            thread.SetApartmentState(ApartmentState.STA);
            thread.Start();
        }

        public static void Notify(string title, string message, bool error = false)
        {
            MessageBox.Show(message, title, MessageBoxButtons.OK,
                error ? MessageBoxIcon.Warning : MessageBoxIcon.Information,
                MessageBoxDefaultButton.Button1, MessageBoxOptions.DefaultDesktopOnly);
        }

        private static void SetStatus(string status)
        {
            _status = status;
            RaiseStatus();
        }

        private static void RaiseStatus()
        {
            try
            {
                StatusChanged?.Invoke(_status);
            }
            catch (Exception err)
            {
                Logger.Debug($"Status listener failed: {err.Message}");
            }
        }

        private class ActionProgress : IProgress<string>
        {
            private readonly Action<string> _action;
            public ActionProgress(Action<string> action) { _action = action; }
            public void Report(string value) { _action(value); }
        }
    }
}
