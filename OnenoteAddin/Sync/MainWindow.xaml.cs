using RemarkableSync.document;
using RemarkableSync.Sync;
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Navigation;
using System.Windows.Threading;

namespace RemarkableSync.OnenoteAddin.Sync
{
    public partial class MainWindow : Window
    {
        private static readonly NLog.Logger Logger = NLog.LogManager.GetCurrentClassLogger();
        private static readonly int[] Intervals = { 1, 5, 15, 30, 60 };

        private readonly Action _openClassicImport;
        private readonly Action _openClassicSettings;
        private readonly DispatcherTimer _refreshTimer;
        private RmCloudDataSource _source;
        private List<RmItem> _tree = new List<RmItem>();
        private Dictionary<string, RmItem> _all = new Dictionary<string, RmItem>();
        private bool _loading;

        public MainWindow(Action openClassicImport, Action openClassicSettings)
        {
            _openClassicImport = openClassicImport;
            _openClassicSettings = openClassicSettings;
            InitializeComponent();

            _loading = true;
            IntervalCombo.ItemsSource = Intervals.Select(i => i == 1 ? "1 minute" : $"{i} minutes").ToList();
            ZoomCombo.ItemsSource = Enumerable.Range(3, 8).Select(i => $"{i * 10}%").ToList();
            _loading = false;

            Loaded += async (s, e) => await InitialiseAsync();
            SyncHub.StatusChanged += OnHubStatus;
            Closed += (s, e) =>
            {
                SyncHub.StatusChanged -= OnHubStatus;
                _refreshTimer.Stop();
                _source?.Dispose();
            };

            _refreshTimer = new DispatcherTimer { Interval = TimeSpan.FromSeconds(4) };
            _refreshTimer.Tick += (s, e) =>
            {
                RefreshSyncPage();
                RefreshActivity();
            };
            _refreshTimer.Start();
        }

        private SyncState State => SyncHub.State;

        // ------------------------------------------------------------------
        // Loading
        // ------------------------------------------------------------------

        private async Task InitialiseAsync()
        {
            _loading = true;
            var settings = State.Settings;
            AutoSyncCheck.IsChecked = settings.AutoSync;
            int idx = Array.IndexOf(Intervals, settings.IntervalMinutes);
            IntervalCombo.SelectedIndex = idx >= 0 ? idx : 1;
            ZoomCombo.SelectedIndex = Math.Max(0, Math.Min(7, (int)Math.Round(settings.Zoom * 10) - 3));
            ReturnAnnotationsCheck.IsChecked = settings.ReturnAnnotations;
            _loading = false;

            RefreshSyncPage();
            RefreshActivity();
            RefreshSent();
            RefreshLinkStatus();
            LoadSections();
            await LoadRemarkableAsync();
        }

        private void LoadSections()
        {
            try
            {
                var helper = new OneNoteHelper(SyncHub.Application);
                RuleSectionCombo.ItemsSource = helper.GetSections();
                string current = helper.GetCurrentSectionId();
                RuleSectionCombo.SelectedItem = (RuleSectionCombo.ItemsSource as List<OneNoteHelper.SectionInfo>)?.FirstOrDefault(s => s.Id == current);
            }
            catch (Exception err)
            {
                Logger.Error($"Loading OneNote sections failed: {err}");
            }
        }

        private async Task LoadRemarkableAsync()
        {
            NavStatus.Text = "Loading your reMarkable…";
            try
            {
                _source?.Dispose();
                _source = new SyncEngine(SyncHub.Application, SyncHub.SettingsRegPath).CreateDataSource();
                var source = _source;
                _tree = await Task.Run(() => source.GetItemHierarchy(CancellationToken.None, new Progress<string>(_ => { })));
                _all = SyncEngine.Flatten(_tree);
                FillFolderCombos();
                FillBrowseTree();
                NavStatus.Text = SyncHub.Status;
            }
            catch (Exception err)
            {
                Logger.Error($"Loading reMarkable failed: {err}");
                NavStatus.Text = "Could not reach your reMarkable: " + err.Message;
                SelectedDocInfo.Text = err.Message;
            }
        }

        private class FolderOption
        {
            public string Id { get; set; }
            public string Path { get; set; }
        }

        private List<FolderOption> FolderOptions()
        {
            var options = new List<FolderOption> { new FolderOption { Id = "", Path = "My files (top level)" } };
            foreach (var folder in _all.Values.Where(i => i.Type == RmItem.CollectionType && i.Parent != "trash"))
            {
                options.Add(new FolderOption { Id = folder.ID, Path = FolderPath(folder.ID) });
            }
            return options.OrderBy(o => o.Id == "" ? "" : o.Path, StringComparer.CurrentCultureIgnoreCase).ToList();
        }

        private string FolderPath(string id)
        {
            var names = new List<string>();
            int guard = 0;
            while (!string.IsNullOrEmpty(id) && _all.TryGetValue(id, out RmItem item) && guard++ < 64)
            {
                names.Insert(0, item.VissibleName);
                id = item.Parent;
            }
            return string.Join(" › ", names);
        }

        private void FillFolderCombos()
        {
            _loading = true;
            var options = FolderOptions();
            RuleFolderCombo.ItemsSource = options;
            SendFolderCombo.ItemsSource = options;
            SendFolderCombo.SelectedItem = options.FirstOrDefault(o => o.Id == (State.Settings.SendFolderId ?? "")) ?? options[0];
            _loading = false;
        }

        // ------------------------------------------------------------------
        // Navigation and status
        // ------------------------------------------------------------------

        private void Nav_Checked(object sender, RoutedEventArgs e)
        {
            if (Pages != null && sender is RadioButton rb && int.TryParse(rb.Tag as string, out int index))
            {
                Pages.SelectedIndex = index;
                if (index == 3) RefreshActivity();
                if (index == 2) RefreshSent();
            }
        }

        private void OnHubStatus(string status)
        {
            Dispatcher.BeginInvoke(new Action(() =>
            {
                NavStatus.Text = status;
                RefreshSyncPage();
            }));
        }

        private void RefreshSyncPage()
        {
            SyncStatusText.Text = SyncHub.Status;
            var next = SyncHub.NextRun;
            string last = State.LastSyncCompleted.HasValue
                ? $"Last completed {State.LastSyncCompleted.Value:ddd d MMM HH:mm} · {State.LastSyncResult}. "
                : "";
            SyncNextText.Text = last + (State.Settings.AutoSync
                ? (next.HasValue ? $"Next automatic sync around {next.Value:HH:mm}." : "")
                : "Automatic sync is off.");

            List<SyncRule> rules;
            lock (State)
            {
                rules = State.Rules.ToList();
            }
            RulesList.ItemsSource = rules.Select(r => new
            {
                r.Id,
                r.RmFolderName,
                r.SectionName,
                Description = r.IncludeSubfolders ? "Includes subfolders" : "This folder only"
            }).ToList();
            NoRulesText.Visibility = rules.Count == 0 ? Visibility.Visible : Visibility.Collapsed;
        }

        private void RefreshActivity()
        {
            List<ActivityEntry> entries;
            lock (State)
            {
                entries = State.Activity.ToList();
            }
            entries.Reverse();
            ActivityList.ItemsSource = entries.Take(200).Select(a => new
            {
                When = a.Time.ToString("d MMM HH:mm"),
                a.Message,
                Dot = (Brush)new SolidColorBrush(a.Level == "error" ? Color.FromRgb(0xE0, 0x31, 0x31)
                    : a.Level == "warning" ? Color.FromRgb(0xF5, 0x9F, 0x00) : Color.FromRgb(0x2F, 0x6F, 0xED))
            }).ToList();
        }

        private void RefreshSent()
        {
            List<SyncedDoc> sent;
            lock (State)
            {
                sent = State.Docs.Values.Where(d => d.Kind == "sent").OrderByDescending(d => d.LastSynced).ToList();
            }
            SentList.ItemsSource = sent;
            NoSentText.Visibility = sent.Count == 0 ? Visibility.Visible : Visibility.Collapsed;
        }

        // ------------------------------------------------------------------
        // Sync page
        // ------------------------------------------------------------------

        private void SyncNow_Click(object sender, RoutedEventArgs e)
        {
            SyncHub.SyncNow();
            SyncStatusText.Text = "Sync requested…";
        }

        private void AutoSync_Changed(object sender, RoutedEventArgs e)
        {
            if (_loading) return;
            State.Settings.AutoSync = AutoSyncCheck.IsChecked == true;
            SyncHub.SettingsChanged();
            RefreshSyncPage();
        }

        private void Interval_Changed(object sender, SelectionChangedEventArgs e)
        {
            if (_loading || IntervalCombo.SelectedIndex < 0) return;
            State.Settings.IntervalMinutes = Intervals[IntervalCombo.SelectedIndex];
            SyncHub.SettingsChanged();
        }

        private void AddRule_Click(object sender, RoutedEventArgs e)
        {
            var folder = RuleFolderCombo.SelectedItem as FolderOption;
            var section = RuleSectionCombo.SelectedItem as OneNoteHelper.SectionInfo;
            if (folder == null || section == null)
            {
                MessageBox.Show(this, "Choose a reMarkable folder and a OneNote section first.", "Add rule");
                return;
            }
            lock (State)
            {
                if (State.Rules.Any(r => r.RmFolderId == folder.Id && r.SectionId == section.Id))
                {
                    return;
                }
                State.Rules.Add(new SyncRule
                {
                    RmFolderId = folder.Id,
                    RmFolderName = folder.Path,
                    SectionId = section.Id,
                    SectionName = section.Path,
                    IncludeSubfolders = RuleSubfoldersCheck.IsChecked == true
                });
            }
            State.Log($"New rule: {folder.Path} → {section.Path}");
            State.Save();
            RefreshSyncPage();
            SyncHub.SyncNow();
        }

        private void RemoveRule_Click(object sender, RoutedEventArgs e)
        {
            string id = (sender as Button)?.Tag as string;
            SyncRule rule;
            lock (State)
            {
                rule = State.Rules.FirstOrDefault(r => r.Id == id);
                if (rule == null) return;
                State.Rules.Remove(rule);
            }
            State.Log($"Removed rule: {rule.RmFolderName} → {rule.SectionName} (pages already in OneNote are kept)");
            State.Save();
            RefreshSyncPage();
        }

        // ------------------------------------------------------------------
        // Browse page
        // ------------------------------------------------------------------

        public class TreeNodeVm
        {
            public string Id { get; set; }
            public string Name { get; set; }
            public string Icon { get; set; }
            public bool IsFolder { get; set; }
            public List<TreeNodeVm> Children { get; set; } = new List<TreeNodeVm>();
        }

        private void FillBrowseTree()
        {
            string filter = SearchBox.Text?.Trim() ?? "";
            BrowseTree.ItemsSource = BuildNodes(_tree, filter);
        }

        private List<TreeNodeVm> BuildNodes(IEnumerable<RmItem> items, string filter)
        {
            var nodes = new List<TreeNodeVm>();
            foreach (var item in items.Where(i => i.Parent != "trash")
                                      .OrderBy(i => i.Type == RmItem.CollectionType ? 0 : 1)
                                      .ThenBy(i => i.VissibleName, StringComparer.CurrentCultureIgnoreCase))
            {
                bool folder = item.Type == RmItem.CollectionType;
                var children = folder ? BuildNodes(item.Children, filter) : new List<TreeNodeVm>();
                bool matches = filter.Length == 0 || (item.VissibleName ?? "").IndexOf(filter, StringComparison.CurrentCultureIgnoreCase) >= 0;
                if (matches || children.Count > 0)
                {
                    nodes.Add(new TreeNodeVm
                    {
                        Id = item.ID,
                        Name = item.VissibleName,
                        Icon = folder ? "\U0001F4C1" : "\U0001F4C4",
                        IsFolder = folder,
                        Children = matches && filter.Length > 0 && folder ? BuildNodes(item.Children, "") : children
                    });
                }
            }
            return nodes;
        }

        private void Search_Changed(object sender, TextChangedEventArgs e)
        {
            FillBrowseTree();
        }

        private async void Refresh_Click(object sender, RoutedEventArgs e)
        {
            await LoadRemarkableAsync();
        }

        private void BrowseTree_Selected(object sender, RoutedPropertyChangedEventArgs<object> e)
        {
            var node = BrowseTree.SelectedItem as TreeNodeVm;
            if (node == null || node.IsFolder)
            {
                SelectedDocName.Text = node?.Name ?? "Select a notebook";
                SelectedDocInfo.Text = node != null ? "Folders are synced with a rule on the Sync page." : "";
                ImportButton.IsEnabled = false;
                return;
            }
            SelectedDocName.Text = node.Name;
            SyncedDoc record;
            lock (State)
            {
                State.Docs.TryGetValue(node.Id, out record);
            }
            SelectedDocInfo.Text = record != null
                ? $"Already in OneNote (last synced {record.LastSynced:d MMM HH:mm}). Importing again adds a new copy."
                : "Not in OneNote yet.";
            ImportButton.IsEnabled = true;
        }

        private async void Import_Click(object sender, RoutedEventArgs e)
        {
            var node = BrowseTree.SelectedItem as TreeNodeVm;
            if (node == null || node.IsFolder || _source == null) return;
            if (!await SyncHub.Busy.WaitAsync(0))
            {
                MessageBox.Show(this, "A sync is running. Try again in a moment.", "Import");
                return;
            }
            ImportButton.IsEnabled = false;
            try
            {
                SelectedDocInfo.Text = "Downloading…";
                var source = _source;
                RmDocument doc = await Task.Run(() => source.DownloadDocument(node.Id, CancellationToken.None, new Progress<string>(_ => { })));
                using (doc)
                {
                    SelectedDocInfo.Text = "Adding to OneNote…";
                    var helper = new OneNoteHelper(SyncHub.Application);
                    string sectionId = helper.GetCurrentSectionId();
                    string pageId = helper.CreatePage(sectionId, node.Name);
                    List<string> ids = SyncEngine.AppendDocument(helper, pageId, doc, State.Settings.Zoom, out int fallbackPages);
                    _all.TryGetValue(node.Id, out RmItem item);
                    lock (State)
                    {
                        State.Docs[node.Id] = new SyncedDoc
                        {
                            RmDocId = node.Id,
                            Name = node.Name,
                            Hash = item != null ? SyncEngine.DocHash(item) : "",
                            PageId = pageId,
                            ObjectIds = ids,
                            LastSynced = DateTime.Now,
                            Kind = "import"
                        };
                    }
                    State.Log($"Imported “{node.Name}”");
                    State.Save();
                    helper.NavigateTo(pageId);
                    SelectedDocInfo.Text = fallbackPages == 0
                        ? "Imported as OneNote ink."
                        : $"Imported; {fallbackPages} page(s) were added as images.";
                }
            }
            catch (Exception err)
            {
                Logger.Error($"Import failed: {err}");
                SelectedDocInfo.Text = "Import failed: " + err.Message;
            }
            finally
            {
                SyncHub.Busy.Release();
                ImportButton.IsEnabled = true;
            }
        }

        private void ClassicImport_Click(object sender, RoutedEventArgs e)
        {
            _openClassicImport?.Invoke();
        }

        // ------------------------------------------------------------------
        // Send page
        // ------------------------------------------------------------------

        private async void SendPage_Click(object sender, RoutedEventArgs e)
        {
            string pageId = new OneNoteHelper(SyncHub.Application).GetCurrentPageId();
            if (string.IsNullOrEmpty(pageId))
            {
                SendStatus.Text = "Open the page you want to send in OneNote first.";
                return;
            }
            await SendAsync(pageId, true);
        }

        private async void SendSection_Click(object sender, RoutedEventArgs e)
        {
            string sectionId = new OneNoteHelper(SyncHub.Application).GetCurrentSectionId();
            if (string.IsNullOrEmpty(sectionId))
            {
                SendStatus.Text = "Open the section you want to send in OneNote first.";
                return;
            }
            await SendAsync(sectionId, false);
        }

        private async Task SendAsync(string hierarchyId, bool isPage)
        {
            SendPageButton.IsEnabled = SendSectionButton.IsEnabled = false;
            try
            {
                string message = await SyncHub.SendToRemarkableAsync(hierarchyId, isPage, s => SendStatus.Text = s);
                SendStatus.Text = message;
                RefreshSent();
            }
            catch (Exception err)
            {
                Logger.Error($"Send failed: {err}");
                SendStatus.Text = "Could not send: " + err.Message;
            }
            finally
            {
                SendPageButton.IsEnabled = SendSectionButton.IsEnabled = true;
            }
        }

        private void SendFolder_Changed(object sender, SelectionChangedEventArgs e)
        {
            if (_loading) return;
            if (SendFolderCombo.SelectedItem is FolderOption folder)
            {
                State.Settings.SendFolderId = folder.Id;
                State.Settings.SendFolderName = folder.Path;
                State.Save();
            }
        }

        private void ReturnAnnotations_Changed(object sender, RoutedEventArgs e)
        {
            if (_loading) return;
            State.Settings.ReturnAnnotations = ReturnAnnotationsCheck.IsChecked == true;
            State.Save();
        }

        private async void CreateFolder_Click(object sender, RoutedEventArgs e)
        {
            string name = NewFolderName.Text?.Trim();
            if (string.IsNullOrEmpty(name) || _source == null) return;
            var parent = SendFolderCombo.SelectedItem as FolderOption;
            string parentId = parent?.Id ?? "";
            if (!await SyncHub.Busy.WaitAsync(TimeSpan.FromSeconds(30)))
            {
                SendStatus.Text = "A sync is running. Try again in a moment.";
                return;
            }
            try
            {
                SendStatus.Text = $"Creating folder “{name}” on your reMarkable…";
                var source = _source;
                string id = await Task.Run(async () =>
                {
                    RmCloudWriter writer = await source.GetWriterAsync();
                    return await writer.CreateFolderAsync(name, parentId, CancellationToken.None);
                });
                State.Log($"Created reMarkable folder “{name}”");
                State.Settings.SendFolderId = id;
                State.Save();
                await LoadRemarkableAsync();
                State.Settings.SendFolderName = FolderPath(id);
                State.Save();
                SendStatus.Text = $"Created “{name}”; sent pages will go there.";
            }
            catch (Exception err)
            {
                Logger.Error($"Create folder failed: {err}");
                SendStatus.Text = "Could not create the folder: " + err.Message;
            }
            finally
            {
                SyncHub.Busy.Release();
            }
        }

        // ------------------------------------------------------------------
        // Activity and settings
        // ------------------------------------------------------------------

        private void OpenLogs_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                Process.Start("explorer.exe", Path.GetDirectoryName(SyncState.FilePath));
            }
            catch (Exception err)
            {
                Logger.Debug(err.Message);
            }
        }

        private void RefreshLinkStatus()
        {
            string token = null;
            try
            {
                using (var store = new WinRegistryConfigStore(SyncHub.SettingsRegPath))
                {
                    token = store.GetConfig("rmdevicetoken");
                }
            }
            catch (Exception) { }
            bool linked = !string.IsNullOrEmpty(token) && token != "****";
            LinkStatusText.Text = linked ? "✔  Linked to your reMarkable account." : "Not linked yet.";
            LinkStatusText.Foreground = linked ? new SolidColorBrush(Color.FromRgb(0x2F, 0x9E, 0x44)) : new SolidColorBrush(Color.FromRgb(0xE0, 0x31, 0x31));
        }

        private async void Link_Click(object sender, RoutedEventArgs e)
        {
            string code = OneTimeCodeBox.Text?.Trim();
            if (string.IsNullOrEmpty(code) || code.Length != 8)
            {
                MessageBox.Show(this, "The one-time code is 8 letters.", "Link tablet");
                return;
            }
            LinkButton.IsEnabled = false;
            LinkStatusText.Text = "Linking… (this takes 10 to 30 seconds)";
            try
            {
                bool ok;
                using (var source = new SyncEngine(SyncHub.Application, SyncHub.SettingsRegPath).CreateDataSource())
                {
                    ok = await Task.Run(() => source.RegisterWithOneTimeCode(code));
                }
                OneTimeCodeBox.Text = "";
                RefreshLinkStatus();
                if (ok)
                {
                    State.Log("Linked to the reMarkable account");
                    State.Save();
                    await LoadRemarkableAsync();
                }
                else
                {
                    LinkStatusText.Text = "That code was not accepted. Get a fresh code from my.remarkable.com/device/browser/connect and try again.";
                }
            }
            finally
            {
                LinkButton.IsEnabled = true;
            }
        }

        private void Hyperlink_Navigate(object sender, RequestNavigateEventArgs e)
        {
            try
            {
                Process.Start(new ProcessStartInfo(e.Uri.AbsoluteUri) { UseShellExecute = true });
            }
            catch (Exception err)
            {
                Logger.Debug(err.Message);
            }
            e.Handled = true;
        }

        private void Zoom_Changed(object sender, SelectionChangedEventArgs e)
        {
            if (_loading || ZoomCombo.SelectedIndex < 0) return;
            State.Settings.Zoom = (ZoomCombo.SelectedIndex + 3) / 10.0;
            State.Save();
        }

        private void ClassicSettings_Click(object sender, RoutedEventArgs e)
        {
            _openClassicSettings?.Invoke();
        }
    }
}
