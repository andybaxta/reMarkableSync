using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.Json;

namespace RemarkableSync.Sync
{
    /// <summary>A reMarkable folder that is kept in sync with a OneNote section.</summary>
    public class SyncRule
    {
        public string Id { get; set; } = Guid.NewGuid().ToString();
        public string RmFolderId { get; set; } = "";
        public string RmFolderName { get; set; } = "";
        public string SectionId { get; set; } = "";
        public string SectionName { get; set; } = "";
        public bool IncludeSubfolders { get; set; } = true;
        public bool Enabled { get; set; } = true;
    }

    /// <summary>What we know about one reMarkable document we have put into OneNote.</summary>
    public class SyncedDoc
    {
        public string RmDocId { get; set; } = "";
        public string Name { get; set; } = "";
        /** Cloud content hash at the last successful sync. */
        public string Hash { get; set; } = "";
        public string PageId { get; set; } = "";
        /** OneNote object ids we added (ink drawings, outlines, images), so updates replace only our content. */
        public List<string> ObjectIds { get; set; } = new List<string>();
        public DateTime LastSynced { get; set; }
        /** "import" for tablet notebooks, "sent" for OneNote pages sent to the tablet. */
        public string Kind { get; set; } = "import";
        /** For sent documents: the OneNote page the PDF was made from. */
        public string SourcePageId { get; set; } = "";
    }

    public class ActivityEntry
    {
        public DateTime Time { get; set; }
        public string Level { get; set; } = "info";
        public string Message { get; set; } = "";
    }

    public class SyncSettings
    {
        public bool AutoSync { get; set; } = true;
        public int IntervalMinutes { get; set; } = 5;
        /** reMarkable folder that "Send to reMarkable" uploads into ("" = top level). */
        public string SendFolderId { get; set; } = "";
        public string SendFolderName { get; set; } = "My files (top level)";
        /** Bring annotations made on sent PDFs back onto the original OneNote page. */
        public bool ReturnAnnotations { get; set; } = true;
        public double Zoom { get; set; } = 0.5;
    }

    /// <summary>
    /// Persistent sync state, stored as JSON in %LOCALAPPDATA%\remarkableSync\sync-state.json.
    /// All access goes through the lock so the background sync and the window can share it.
    /// </summary>
    public class SyncState
    {
        private const int MaxActivity = 300;
        private static readonly object FileLock = new object();

        public SyncSettings Settings { get; set; } = new SyncSettings();
        public List<SyncRule> Rules { get; set; } = new List<SyncRule>();
        public Dictionary<string, SyncedDoc> Docs { get; set; } = new Dictionary<string, SyncedDoc>();
        public List<ActivityEntry> Activity { get; set; } = new List<ActivityEntry>();
        public DateTime? LastSyncCompleted { get; set; }
        public string LastSyncResult { get; set; } = "";

        public static string FilePath
        {
            get
            {
                return Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                    "remarkableSync", "sync-state.json");
            }
        }

        public static SyncState Load()
        {
            lock (FileLock)
            {
                try
                {
                    if (File.Exists(FilePath))
                    {
                        var state = JsonSerializer.Deserialize<SyncState>(File.ReadAllText(FilePath));
                        if (state != null)
                        {
                            state.Settings = state.Settings ?? new SyncSettings();
                            state.Rules = state.Rules ?? new List<SyncRule>();
                            state.Docs = state.Docs ?? new Dictionary<string, SyncedDoc>();
                            state.Activity = state.Activity ?? new List<ActivityEntry>();
                            return state;
                        }
                    }
                }
                catch (Exception)
                {
                    // A damaged file must not stop OneNote; keep a copy and start fresh.
                    try { File.Copy(FilePath, FilePath + ".bad", true); } catch { }
                }
                return new SyncState();
            }
        }

        public void Save()
        {
            lock (this) lock (FileLock)
            {
                if (Activity.Count > MaxActivity)
                {
                    Activity = Activity.Skip(Activity.Count - MaxActivity).ToList();
                }
                Directory.CreateDirectory(Path.GetDirectoryName(FilePath));
                string tmp = FilePath + ".tmp";
                File.WriteAllText(tmp, JsonSerializer.Serialize(this, new JsonSerializerOptions { WriteIndented = true }));
                if (File.Exists(FilePath))
                {
                    File.Replace(tmp, FilePath, null);
                }
                else
                {
                    File.Move(tmp, FilePath);
                }
            }
        }

        public void Log(string message, string level = "info")
        {
            lock (this)
            {
                Activity.Add(new ActivityEntry { Time = DateTime.Now, Level = level, Message = message });
            }
        }
    }
}
