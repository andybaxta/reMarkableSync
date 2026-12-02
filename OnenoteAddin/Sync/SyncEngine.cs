using RemarkableSync.document;
using RemarkableSync.document.v6.SceneItems;
using RemarkableSync.Sync;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using Application = Microsoft.Office.Interop.OneNote.Application;

namespace RemarkableSync.OnenoteAddin.Sync
{
    /// <summary>
    /// One pass of reMarkable -> OneNote sync:
    /// - every document under a rule's folder becomes a OneNote page in the rule's section;
    /// - a document whose cloud hash changed is re-rendered on the same page, replacing only the
    ///   objects the sync added earlier (anything typed on the page in OneNote is left alone);
    /// - pages the user deleted in OneNote stay deleted until the notebook changes on the tablet;
    /// - for PDFs sent from OneNote, new annotations are brought back onto the original page.
    /// Nothing is ever deleted on the tablet.
    /// </summary>
    internal class SyncEngine
    {
        private readonly Application _application;
        private readonly string _settingsRegPath;
        private static readonly NLog.Logger Logger = NLog.LogManager.GetCurrentClassLogger();

        public SyncEngine(Application application, string settingsRegPath)
        {
            _application = application;
            _settingsRegPath = settingsRegPath;
        }

        public RmCloudDataSource CreateDataSource()
        {
            return new RmCloudDataSource(new WinRegistryConfigStore(_settingsRegPath), new WinRegistryConfigStore(_settingsRegPath, false));
        }

        public async Task<string> RunAsync(SyncState state, CancellationToken cancellationToken, IProgress<string> progress)
        {
            List<SyncRule> rules;
            bool returnAnnotations;
            lock (state)
            {
                rules = state.Rules.Where(r => r.Enabled).ToList();
                returnAnnotations = state.Settings.ReturnAnnotations && state.Docs.Values.Any(d => d.Kind == "sent");
            }
            if (rules.Count == 0 && !returnAnnotations)
            {
                return "No sync rules yet";
            }

            int created = 0, updated = 0, unchanged = 0, failed = 0, annotated = 0;
            double zoom = state.Settings.Zoom > 0 ? state.Settings.Zoom : 0.5;
            var helper = new OneNoteHelper(_application);

            using (RmCloudDataSource source = CreateDataSource())
            {
                progress?.Report("Checking reMarkable for changes...");
                List<RmItem> tree = await source.GetItemHierarchy(cancellationToken, new Progress<string>(_ => { }));
                Dictionary<string, RmItem> all = Flatten(tree);

                foreach (SyncRule rule in rules)
                {
                    if (!string.IsNullOrEmpty(rule.RmFolderId) && !all.ContainsKey(rule.RmFolderId))
                    {
                        Log(state, $"Folder “{rule.RmFolderName}” is no longer on the reMarkable; rule skipped.", "warning");
                        continue;
                    }

                    foreach (RmItem doc in DocumentsUnder(rule, all))
                    {
                        cancellationToken.ThrowIfCancellationRequested();
                        SyncedDoc record;
                        lock (state)
                        {
                            state.Docs.TryGetValue(doc.ID, out record);
                        }
                        if (record != null && record.Kind == "sent")
                        {
                            continue; // our own upload; handled as annotations below
                        }

                        string hash = DocHash(doc);
                        if (record != null && record.Hash == hash)
                        {
                            unchanged++;
                            continue;
                        }

                        try
                        {
                            progress?.Report($"Syncing “{doc.VissibleName}”...");
                            bool pageExists = record != null && helper.PageExists(record.PageId);
                            using (RmDocument rmDoc = await source.DownloadDocument(doc.ID, cancellationToken, new Progress<string>(_ => { })))
                            {
                                string pageId;
                                if (pageExists)
                                {
                                    helper.DeletePageObjects(record.PageId, record.ObjectIds);
                                    helper.SetPageTitle(record.PageId, doc.VissibleName);
                                    pageId = record.PageId;
                                }
                                else
                                {
                                    pageId = helper.CreatePage(rule.SectionId, doc.VissibleName);
                                }

                                List<string> objectIds = AppendDocument(helper, pageId, rmDoc, zoom, out int fallbackPages);
                                lock (state)
                                {
                                    state.Docs[doc.ID] = new SyncedDoc
                                    {
                                        RmDocId = doc.ID,
                                        Name = doc.VissibleName,
                                        Hash = hash,
                                        PageId = pageId,
                                        ObjectIds = objectIds,
                                        LastSynced = DateTime.Now,
                                        Kind = "import"
                                    };
                                }
                                if (pageExists)
                                {
                                    updated++;
                                    Log(state, $"Updated “{doc.VissibleName}”");
                                }
                                else
                                {
                                    created++;
                                    Log(state, $"Added “{doc.VissibleName}” to {rule.SectionName}");
                                }
                                if (fallbackPages > 0)
                                {
                                    Log(state, $"{fallbackPages} page(s) of “{doc.VissibleName}” were added as images because OneNote refused the ink.", "warning");
                                }
                                state.Save();
                            }
                        }
                        catch (OperationCanceledException)
                        {
                            throw;
                        }
                        catch (Exception err)
                        {
                            failed++;
                            Logger.Error($"Sync of {doc.ID} failed: {err}");
                            Log(state, $"Could not sync “{doc.VissibleName}”: {err.Message}. It will be retried when it changes on the tablet.", "error");
                            if (record == null || string.IsNullOrEmpty(record.PageId))
                            {
                                // Remember the failure so it is not retried (and logged) every few minutes;
                                // a change on the tablet gives it a new hash and another try.
                                lock (state)
                                {
                                    state.Docs[doc.ID] = new SyncedDoc
                                    {
                                        RmDocId = doc.ID,
                                        Name = doc.VissibleName,
                                        Hash = hash,
                                        LastSynced = DateTime.Now,
                                        Kind = "failed"
                                    };
                                }
                                state.Save();
                            }
                        }
                    }
                }

                if (returnAnnotations)
                {
                    annotated = await ReturnAnnotationsAsync(state, source, helper, all, zoom, cancellationToken, progress);
                }
            }

            string summary = Summary(created, updated, unchanged, failed, annotated);
            lock (state)
            {
                state.LastSyncCompleted = DateTime.Now;
                state.LastSyncResult = summary;
            }
            if (created + updated + failed + annotated > 0)
            {
                Log(state, "Sync finished: " + summary, failed > 0 ? "warning" : "info");
            }
            state.Save();
            return summary;
        }

        /// <summary>Brings new annotations on sent PDFs back onto the original OneNote page.</summary>
        private async Task<int> ReturnAnnotationsAsync(SyncState state, RmCloudDataSource source, OneNoteHelper helper,
            Dictionary<string, RmItem> all, double zoom, CancellationToken cancellationToken, IProgress<string> progress)
        {
            List<SyncedDoc> sent;
            lock (state)
            {
                sent = state.Docs.Values.Where(d => d.Kind == "sent" && !string.IsNullOrEmpty(d.SourcePageId)).ToList();
            }

            int count = 0;
            foreach (SyncedDoc record in sent)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (!all.TryGetValue(record.RmDocId, out RmItem item))
                {
                    continue; // deleted on the tablet
                }
                string hash = DocHash(item);
                if (hash == record.Hash)
                {
                    continue;
                }
                if (!helper.PageExists(record.SourcePageId))
                {
                    lock (state) { record.Hash = hash; }
                    continue;
                }

                try
                {
                    progress?.Report($"Checking annotations on “{record.Name}”...");
                    using (RmDocument rmDoc = await source.DownloadDocument(record.RmDocId, cancellationToken, new Progress<string>(_ => { })))
                    {
                        var annotatedPages = Enumerable.Range(0, rmDoc.PageCount)
                            .Where(i => rmDoc.GetPageInk(i).Strokes.Count > 0)
                            .ToList();

                        if (annotatedPages.Count > 0)
                        {
                            helper.DeletePageObjects(record.SourcePageId, record.ObjectIds);
                            HashSet<string> before = helper.GetPageObjectIds(record.SourcePageId);

                            var header = new PageText();
                            var paragraph = new TextParagraph { Style = ParagraphStyle.BOLD };
                            paragraph.Spans.Add(new TextSpan { Text = $"✎ Annotations from reMarkable · {DateTime.Now:d MMM yyyy HH:mm}" });
                            header.Paragraphs.Add(paragraph);
                            helper.AppendTypedText(record.SourcePageId, header);

                            foreach (int i in annotatedPages)
                            {
                                int pageIndex = i;
                                helper.AppendPageInk(record.SourcePageId, rmDoc.GetPageInk(pageIndex), SafeText(rmDoc, pageIndex), zoom,
                                    () => rmDoc.GetPageAsImage(pageIndex));
                            }

                            HashSet<string> after = helper.GetPageObjectIds(record.SourcePageId);
                            lock (state)
                            {
                                record.ObjectIds = after.Except(before).ToList();
                            }
                            count++;
                            Log(state, $"Brought back annotations on “{record.Name}” ({annotatedPages.Count} page(s))");
                        }

                        lock (state)
                        {
                            record.Hash = hash;
                            record.LastSynced = DateTime.Now;
                        }
                        state.Save();
                    }
                }
                catch (OperationCanceledException)
                {
                    throw;
                }
                catch (Exception err)
                {
                    Logger.Error($"Annotation return for {record.RmDocId} failed: {err}");
                    Log(state, $"Could not bring back annotations on “{record.Name}”: {err.Message}", "error");
                }
            }
            return count;
        }

        /// <summary>Renders every page of a document onto a OneNote page; returns the ids of the objects added.</summary>
        public static List<string> AppendDocument(OneNoteHelper helper, string pageId, RmDocument rmDoc, double zoom, out int fallbackPages)
        {
            fallbackPages = 0;
            HashSet<string> before = helper.GetPageObjectIds(pageId);
            for (int i = 0; i < rmDoc.PageCount; i++)
            {
                int pageIndex = i;
                if (!helper.AppendPageInk(pageId, rmDoc.GetPageInk(pageIndex), SafeText(rmDoc, pageIndex), zoom, () => rmDoc.GetPageAsImage(pageIndex)))
                {
                    fallbackPages++;
                }
            }
            HashSet<string> after = helper.GetPageObjectIds(pageId);
            return after.Except(before).ToList();
        }

        private static PageText SafeText(RmDocument doc, int pageIndex)
        {
            try
            {
                return doc.GetPageTypedText(pageIndex);
            }
            catch (Exception)
            {
                return null;
            }
        }

        public static string DocHash(RmItem item)
        {
            return string.IsNullOrEmpty(item.Hash) ? "v" + item.Version : item.Hash;
        }

        public static Dictionary<string, RmItem> Flatten(List<RmItem> tree)
        {
            var result = new Dictionary<string, RmItem>();
            void Walk(IEnumerable<RmItem> items)
            {
                foreach (var item in items)
                {
                    result[item.ID] = item;
                    Walk(item.Children);
                }
            }
            Walk(tree);
            return result;
        }

        private static IEnumerable<RmItem> DocumentsUnder(SyncRule rule, Dictionary<string, RmItem> all)
        {
            foreach (RmItem item in all.Values)
            {
                if (item.Type != RmItem.DocumentType || item.Parent == "trash")
                {
                    continue;
                }
                string parent = item.Parent ?? "";
                if (parent == (rule.RmFolderId ?? ""))
                {
                    yield return item;
                    continue;
                }
                if (!rule.IncludeSubfolders)
                {
                    continue;
                }
                // walk up the folder chain
                int guard = 0;
                while (!string.IsNullOrEmpty(parent) && all.TryGetValue(parent, out RmItem folder) && guard++ < 64)
                {
                    parent = folder.Parent ?? "";
                    if (parent == (rule.RmFolderId ?? ""))
                    {
                        yield return item;
                        break;
                    }
                }
            }
        }

        private static string Summary(int created, int updated, int unchanged, int failed, int annotated)
        {
            var parts = new List<string>();
            if (created > 0) parts.Add($"{created} added");
            if (updated > 0) parts.Add($"{updated} updated");
            if (annotated > 0) parts.Add($"{annotated} annotated");
            if (failed > 0) parts.Add($"{failed} failed");
            if (parts.Count == 0) parts.Add(unchanged > 0 ? "everything up to date" : "nothing to sync");
            return string.Join(", ", parts);
        }

        private static void Log(SyncState state, string message, string level = "info")
        {
            state.Log(message, level);
            Logger.Info(message);
        }
    }
}
