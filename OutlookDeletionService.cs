using EmailArchiveApp.Core.Data;
using EmailArchiveApp.Core.Models;
using Microsoft.Data.Sqlite;
using Microsoft.Office.Interop.Outlook;
using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using OutlookApplication = Microsoft.Office.Interop.Outlook.Application;

namespace EmailArchiveApp.Core.Services
{
    public class OutlookDeletionService
    {
        private readonly OutlookApplication _outlookApp;
        private readonly IActionStatusRepository _actionStatusRepo;
        private readonly IFolderRepository _folderRepo;
        private readonly string _mainDbConnectionString;

        private readonly HashSet<string> _builtInFolderIds = new HashSet<string>();

        private readonly HashSet<string> _protectedFolderNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "Inbox", "Sent Items", "Deleted Items", "Drafts", "Outbox", "Junk Email",
            "Calendar", "Contacts", "Journal", "Notes", "Tasks", "RSS Feeds",
            "Search Folders", "Sync Issues", "Conflicts", "Local Failures", "Server Failures",
            "Conversation History", "Archive", "Clutter", "Yammer Root", "Files",
            "ExternalContacts", "PersonMetadata", "Quick Step Settings", "Conversation Action Settings"
        };

        private const int EMAIL_BATCH_SIZE = 250;

        // FOLDER THROTTLING SETTINGS
        private const int MAX_FOLDERS_PER_BATCH = 10;
        private const int DELAY_BETWEEN_BATCHES_MS = 2000;
        private const int DELAY_BETWEEN_DELETIONS_MS = 500;
        private const int DELAY_AFTER_RENAME_MS = 300;

        private ConcurrentDictionary<string, string> _folderStoreIdCache = new ConcurrentDictionary<string, string>();
        private readonly OutlookItemLocator _locator;
        private static readonly SemaphoreSlim _folderOperationLock = new SemaphoreSlim(1, 1);

        public OutlookDeletionService(OutlookApplication app, IActionStatusRepository repo, IFolderRepository frepo)
        {
            _outlookApp = app;
            _actionStatusRepo = repo;
            _folderRepo = frepo;
            _mainDbConnectionString = DatabaseManager.GetMainConnectionString();
            _locator = new OutlookItemLocator(app);
            CacheBuiltInFolders();
        }

        private void CacheBuiltInFolders()
        {
            try
            {
                var types = new[] {
                    OlDefaultFolders.olFolderInbox, OlDefaultFolders.olFolderSentMail, OlDefaultFolders.olFolderDeletedItems,
                    OlDefaultFolders.olFolderDrafts, OlDefaultFolders.olFolderOutbox, OlDefaultFolders.olFolderJunk,
                    OlDefaultFolders.olFolderCalendar, OlDefaultFolders.olFolderContacts, OlDefaultFolders.olFolderJournal,
                    OlDefaultFolders.olFolderNotes, OlDefaultFolders.olFolderTasks, OlDefaultFolders.olFolderRssFeeds,
                    OlDefaultFolders.olFolderSyncIssues, OlDefaultFolders.olFolderLocalFailures, OlDefaultFolders.olFolderServerFailures,
                    OlDefaultFolders.olFolderConflicts, OlDefaultFolders.olFolderToDo, OlDefaultFolders.olFolderManagedEmail,
                    OlDefaultFolders.olPublicFoldersAllPublicFolders, (OlDefaultFolders)22
                };

                foreach (var t in types)
                {
                    try
                    {
                        var f = _outlookApp.Session.GetDefaultFolder(t);
                        if (f != null) { _builtInFolderIds.Add(f.EntryID); Marshal.ReleaseComObject(f); }
                    }
                    catch { }
                }
            }
            catch { }
        }

        // =========================================================================================
        // 1. EMAIL DELETION (Parallel & Strict)
        // =========================================================================================
        public async Task DeleteEmailsPermanentlyFromOutlookAsync(List<EmailModel> emails, IProgress<ProgressDetailViewModel> progress, CancellationToken token, Action<bool> counters)
        {
            AppLogger.Info("Permanent Deletion Started (Strict Mode)");
            var batches = emails.Select((x, i) => new { x, i }).GroupBy(x => x.i / EMAIL_BATCH_SIZE).Select(g => g.Select(x => x.x).ToList()).ToList();
            _folderStoreIdCache.Clear();
            var semaphore = new SemaphoreSlim(4);

            for (int i = 0; i < batches.Count; i++)
            {
                var batch = batches[i];
                token.ThrowIfCancellationRequested();
                var successfulItems = new ConcurrentBag<EmailModel>();
                var tasks = new List<Task>();

                foreach (var email in batch)
                {
                    tasks.Add(Task.Run(async () =>
                    {
                        await semaphore.WaitAsync(token);
                        bool success = false;
                        object item = null;
                        var report = new ProgressDetailViewModel { OutlookEntryID = email.OutlookEntryID, Status = "Processing" };

                        try
                        {
                            string storeId = GetStoreIdForFolder(email.FolderID);
                            item = _locator.FindItem(email.OutlookEntryID, storeId, email.FolderID, email.SearchKey);

                            if (item != null)
                            {
                                DeleteItemSafely(item);
                                success = true;
                                report.Status = "Deleted";
                            }
                            else
                            {
                                bool confirmedGone = await VerifyItemGoneAsync(email.OutlookEntryID, storeId);
                                if (confirmedGone) { success = true; report.Status = "Already Deleted"; }
                                else
                                {
                                    success = false;
                                    report.Status = "Verification Failed";
                                    await _actionStatusRepo.AddOrUpdateStatusAsync(new ActionStatusModel
                                    {
                                        EmailID = email.OutlookEntryID,
                                        ActionType = "DELETE_PERMANENT",
                                        Status = "FAILED",
                                        ErrorMessage = "Item not found, connection failed"
                                    });
                                }
                            }

                            if (success)
                            {
                                successfulItems.Add(email);
                                await _actionStatusRepo.AddOrUpdateStatusAsync(new ActionStatusModel
                                {
                                    EmailID = email.OutlookEntryID,
                                    ActionType = "DELETE_PERMANENT",
                                    Status = "SUCCESS"
                                });
                            }
                        }
                        catch (System.Exception ex)
                        {
                            report.Status = "Failed"; report.Details = ex.Message;
                            await _actionStatusRepo.AddOrUpdateStatusAsync(new ActionStatusModel { EmailID = email.OutlookEntryID, ActionType = "DELETE_PERMANENT", Status = "FAILED", ErrorMessage = ex.Message });
                        }
                        finally
                        {
                            counters?.Invoke(success);
                            if (item != null) Marshal.ReleaseComObject(item);
                            progress?.Report(report);
                            semaphore.Release();
                        }
                    }));
                }

                await Task.WhenAll(tasks);
                await UpdateDatabaseBatchAsync(successfulItems.ToList());
                if (i < batches.Count - 1) await Task.Delay(1000, token);
            }
            AppLogger.Info("Deletion Completed");
        }

        // =========================================================================================
        // 2. DELETE EMPTY FOLDERS (Renamed & Tagged)
        // =========================================================================================
        public async Task DeleteAllEmptyFoldersAsync(IProgress<ProgressReport> progress)
        {
            if (!await _folderOperationLock.WaitAsync(0))
            {
                progress?.Report(new ProgressReport { Message = "Folder operation already running.", Percentage = 0 });
                return;
            }

            try
            {
                AppLogger.Info("Starting Empty Folder Cleanup...");
                progress?.Report(new ProgressReport { Message = "Refreshing folder counts...", Percentage = 0 });
                await RefreshFolderCountsFromOutlookAsync();

                bool pendingPurge = false;

                await Task.Run(async () =>
                {
                    bool deletedSomething = true;
                    int pass = 0;
                    int totalDeletedInSession = 0;

                    while (deletedSomething && pass < 20)
                    {
                        pass++;
                        deletedSomething = false;

                        var candidateFolders = await GetTrulyEmptyFoldersFromDbAsync();
                        var sortedFolders = candidateFolders
                            .OrderByDescending(f => f.FolderPath.Split(new[] { '\\', '/' }).Length)
                            .ToList();

                        int totalInPass = sortedFolders.Count;
                        if (totalInPass == 0) break;

                        progress?.Report(new ProgressReport { Message = $"Pass {pass}: Checking {totalInPass} folders...", Percentage = 50 });

                        // BATCH LOOP
                        for (int i = 0; i < sortedFolders.Count; i += MAX_FOLDERS_PER_BATCH)
                        {
                            var batch = sortedFolders.Skip(i).Take(MAX_FOLDERS_PER_BATCH).ToList();

                            foreach (var f in batch)
                            {
                                if (_builtInFolderIds.Contains(f.OutlookFolderID) || _protectedFolderNames.Contains(f.FolderName)) continue;

                                MAPIFolder mapi = null;
                                string originalName = f.FolderName;

                                try
                                {
                                    try { mapi = _outlookApp.Session.GetFolderFromID(f.OutlookFolderID); }
                                    catch
                                    {
                                        await _folderRepo.MarkFoldersAsDeletedAsync(new List<string> { f.OutlookFolderID });
                                        await _actionStatusRepo.AddFolderActionAsync(new ActionStatusModel { FolderID = f.OutlookFolderID, ActionType = "DELETE_FOLDER_MANUAL", Status = "ALREADY_DELETED", ErrorMessage = "Sync Clean", FolderName = f.FolderName, FolderPath = f.FolderPath });
                                        continue;
                                    }

                                    if (mapi.Folders.Count == 0 && mapi.Items.Count == 0)
                                    {
                                        bool deleteSuccess = false;
                                        try
                                        {
                                            // 1. Rename to Tag (This is the marker)
                                            string purgeName = $"{originalName}_DEL_{Guid.NewGuid().ToString("N").Substring(0, 5)}";
                                            mapi.Name = purgeName;

                                            // 2. Wait for Rename Sync
                                            System.Threading.Thread.Sleep(DELAY_AFTER_RENAME_MS);

                                            // 3. Delete (Moves to Trash)
                                            mapi.Delete();

                                            deleteSuccess = true;
                                            pendingPurge = true;
                                        }
                                        catch (System.Exception delEx)
                                        {
                                            AppLogger.Warn($"Rename/Delete failed for {f.FolderName}: {delEx.Message}");
                                            // Rollback Name
                                            try { mapi.Name = originalName; } catch { }
                                            deleteSuccess = false;
                                        }

                                        if (deleteSuccess)
                                        {
                                            await _folderRepo.MarkFoldersAsDeletedAsync(new List<string> { f.OutlookFolderID });
                                            if (!string.IsNullOrEmpty(f.ParentFolderID)) await _folderRepo.DecrementSubFoldersCountAsync(f.ParentFolderID, 1);

                                            totalDeletedInSession++;
                                            deletedSomething = true;

                                            int currentOverall = i + batch.IndexOf(f) + 1;
                                            progress?.Report(new ProgressReport { Message = $"Deleted: {f.FolderName}", Percentage = (int)((double)currentOverall / totalInPass * 100) });

                                            await _actionStatusRepo.AddFolderActionAsync(new ActionStatusModel
                                            {
                                                FolderID = f.OutlookFolderID,
                                                ActionType = "DELETE_FOLDER_MANUAL",
                                                Status = "SUCCESS",
                                                FolderName = f.FolderName,
                                                FolderPath = f.FolderPath
                                            });

                                            System.Threading.Thread.Sleep(DELAY_BETWEEN_DELETIONS_MS);
                                        }
                                    }
                                }
                                catch (System.Exception ex)
                                {
                                    await _actionStatusRepo.AddFolderActionAsync(new ActionStatusModel { FolderID = f.OutlookFolderID, ActionType = "DELETE_FOLDER_MANUAL", Status = "FAILED", ErrorMessage = ex.Message, FolderName = f.FolderName, FolderPath = f.FolderPath });
                                }
                                finally { if (mapi != null) Marshal.ReleaseComObject(mapi); }
                            }

                            // Batch Pause
                            if (i + MAX_FOLDERS_PER_BATCH < sortedFolders.Count)
                            {
                                System.Threading.Thread.Sleep(DELAY_BETWEEN_BATCHES_MS);
                                GC.Collect(); GC.WaitForPendingFinalizers();
                            }
                        }
                    }

                    progress?.Report(new ProgressReport { Message = $"Moved {totalDeletedInSession} folders to Trash.", Percentage = 90 });
                });

                // === PHASE 2: PURGE TAGGED FOLDERS ===
                if (pendingPurge)
                {
                    progress?.Report(new ProgressReport { Message = "Permanently purging Add-in folders...", Percentage = 95 });
                    await Task.Delay(3000);
                    await PurgeTaggedFoldersFromTrashAsync();
                }

                progress?.Report(new ProgressReport { Message = "Cleanup Complete.", Percentage = 100 });
            }
            finally
            {
                _folderOperationLock.Release();
            }
        }

        // =========================================================================================
        // 3. CLEANUP ADD-IN TRASH (Formerly EmptyDeletedItems)
        // =========================================================================================
        public async Task EmptyDeletedItemsFolderAsync(IProgress<ProgressReport> progress)
        {
            if (!await _folderOperationLock.WaitAsync(0))
            {
                progress?.Report(new ProgressReport { Message = "Operation already running.", Percentage = 0 });
                return;
            }

            try
            {
                AppLogger.Info("Cleaning Add-in Trash (Targeted)...");
                await Task.Run(async () =>
                {
                    // === UPDATED LOGIC: DO NOT TOUCH USER EMAILS ===
                    // We only look for tagged folders to finish the job.

                    progress?.Report(new ProgressReport { Message = "Scanning Trash for Add-in folders...", Percentage = 20 });
                    await PurgeTaggedFoldersFromTrashAsync();

                    // Optional: Update DB counts (but do not force to 0 anymore, since user items remain)
                    MAPIFolder trash = null;
                    try
                    {
                        trash = _outlookApp.Session.GetDefaultFolder(OlDefaultFolders.olFolderDeletedItems);
                        int realItemCount = trash.Items.Count;
                        int realSubCount = trash.Folders.Count;
                        await SyncFolderCountsToDb(trash.EntryID, realItemCount, realSubCount);
                    }
                    catch { }
                    finally { if (trash != null) Marshal.ReleaseComObject(trash); }

                    progress?.Report(new ProgressReport { Message = "Add-in cleanup complete.", Percentage = 100 });
                });
            }
            finally { _folderOperationLock.Release(); }
        }

        // =========================================================================================
        // HELPERS
        // =========================================================================================

        private async Task PurgeTaggedFoldersFromTrashAsync()
        {
            await Task.Run(() =>
            {
                MAPIFolder trash = null;
                Folders trashFolders = null;
                try
                {
                    trash = _outlookApp.Session.GetDefaultFolder(OlDefaultFolders.olFolderDeletedItems);
                    trashFolders = trash.Folders;

                    // Loop backwards
                    for (int i = trashFolders.Count; i >= 1; i--)
                    {
                        MAPIFolder sub = null;
                        try
                        {
                            sub = trashFolders[i];

                            // === STRICT CHECK: ONLY DELETE IF TAGGED ===
                            if (sub.Name.Contains("_DEL_"))
                            {
                                sub.Delete(); // Hard Delete
                            }
                        }
                        catch { }
                        finally { if (sub != null) Marshal.ReleaseComObject(sub); }
                    }
                }
                catch { }
                finally
                {
                    if (trashFolders != null) Marshal.ReleaseComObject(trashFolders);
                    if (trash != null) Marshal.ReleaseComObject(trash);
                }
            });
        }

        // ... [Include remaining helpers: RefreshFolderCounts, GetTrulyEmpty, DeleteItemSafely, VerifyItemGoneAsync, RetryRetrieval, GetStoreId, UpdateDatabaseBatch, UpdateFolderCounts, SyncFolderCounts] ...
        // (Copy these unchanged from previous version)

        private async Task RefreshFolderCountsFromOutlookAsync()
        {
            var allFolders = await _folderRepo.GetAllFoldersFromDbAsync();
            await Task.Run(async () =>
            {
                foreach (var f in allFolders)
                {
                    if (f.IsDeleted) continue;
                    MAPIFolder mapi = null;
                    try
                    {
                        try { mapi = _outlookApp.Session.GetFolderFromID(f.OutlookFolderID); } catch { continue; }
                        if (mapi == null) continue;
                        int liveSub = mapi.Folders.Count;
                        int liveItem = mapi.Items.Count;
                        if (liveSub != f.SubFoldersCount || liveItem != f.ItemsCount)
                        {
                            await UpdateFolderCountsInDb(f.OutlookFolderID, liveSub, liveItem);
                        }
                    }
                    catch { }
                    finally { if (mapi != null) Marshal.ReleaseComObject(mapi); }
                }
            });
        }

        private async Task<List<FolderModel>> GetTrulyEmptyFoldersFromDbAsync()
        {
            var emptyFolders = new List<FolderModel>();
            using (var conn = new SqliteConnection(_mainDbConnectionString))
            {
                await conn.OpenAsync();
                var cmd = conn.CreateCommand();
                cmd.CommandText = @"SELECT OutlookFolderID, FolderName, ParentFolderID, FolderPath, SubFoldersCount, ItemsCount, IsDeleted, LastModified, SearchKey FROM Folders WHERE IsDeleted = 0 AND SubFoldersCount = 0 AND ItemsCount = 0";
                using (var reader = await cmd.ExecuteReaderAsync())
                {
                    while (await reader.ReadAsync())
                    {
                        emptyFolders.Add(new FolderModel
                        {
                            OutlookFolderID = reader.GetString(0),
                            FolderName = reader.GetString(1),
                            ParentFolderID = reader.IsDBNull(2) ? null : reader.GetString(2),
                            FolderPath = reader.GetString(3),
                            SubFoldersCount = reader.GetInt32(4),
                            ItemsCount = reader.GetInt32(5),
                            IsDeleted = reader.GetInt32(6) == 1,
                            LastModified = reader.GetString(7),
                            SearchKey = reader.IsDBNull(8) ? null : reader.GetString(8)
                        });
                    }
                }
            }
            return emptyFolders;
        }

        private void DeleteItemSafely(object item)
        {
            try
            {
                var deletedFolder = _outlookApp.Session.GetDefaultFolder(OlDefaultFolders.olFolderDeletedItems);
                object moved = ((dynamic)item).Move(deletedFolder);
                ((dynamic)moved).Delete();
                Marshal.ReleaseComObject(moved);
                Marshal.ReleaseComObject(deletedFolder);
            }
            catch { ((dynamic)item).Delete(); }
        }

        private async Task<bool> VerifyItemGoneAsync(string entryId, string storeId)
        {
            if (string.IsNullOrEmpty(storeId)) return false;
            try
            {
                await Task.Delay(500);
                object item = _outlookApp.Session.GetItemFromID(entryId, storeId);
                if (item != null) { Marshal.ReleaseComObject(item); return false; }
            }
            catch (COMException comEx) when (comEx.HResult == unchecked((int)0x8004010F)) { return true; }
            catch { }
            return false;
        }

        private async Task<bool> RetryRetrievalAsync(string entryId, string storeId)
        {
            if (string.IsNullOrEmpty(storeId)) return false;
            try
            {
                await Task.Delay(500);
                object retryItem = _outlookApp.Session.GetItemFromID(entryId, storeId);
                if (retryItem != null) { DeleteItemSafely(retryItem); Marshal.ReleaseComObject(retryItem); return true; }
            }
            catch (COMException comEx) when (comEx.HResult == unchecked((int)0x8004010F)) { return true; }
            catch { }
            return true;
        }

        private string GetStoreIdForFolder(string folderId)
        {
            if (string.IsNullOrEmpty(folderId)) return null;
            if (_folderStoreIdCache.TryGetValue(folderId, out string cachedStoreId)) return cachedStoreId;
            lock (_folderStoreIdCache)
            {
                if (_folderStoreIdCache.TryGetValue(folderId, out string doubleCheck)) return doubleCheck;
                MAPIFolder folder = null;
                try
                {
                    folder = _outlookApp.Session.GetFolderFromID(folderId);
                    if (folder != null) { string id = folder.StoreID; _folderStoreIdCache[folderId] = id; return id; }
                }
                catch { }
                finally { if (folder != null) Marshal.ReleaseComObject(folder); }
            }
            return null;
        }

        private async Task UpdateDatabaseBatchAsync(List<EmailModel> successItems)
        {
            if (!successItems.Any()) return;
            using (var conn = new SqliteConnection(_mainDbConnectionString))
            {
                await conn.OpenAsync();
                using (var tran = conn.BeginTransaction())
                {
                    var cmd = conn.CreateCommand(); cmd.Transaction = tran;
                    var ids = successItems.Select(e => e.OutlookEntryID).ToList();
                    var paramsList = string.Join(",", ids.Select((s, i) => $"@p{i}"));
                    cmd.CommandText = $"UPDATE Emails SET IsEmailDeleted = 1, LastModified = datetime('now', 'utc') WHERE OutlookEntryID IN ({paramsList})";
                    for (int i = 0; i < ids.Count; i++) cmd.Parameters.AddWithValue($"@p{i}", ids[i]);
                    await cmd.ExecuteNonQueryAsync();

                    var grouped = successItems.GroupBy(e => e.FolderID);
                    foreach (var g in grouped)
                    {
                        var folderCmd = conn.CreateCommand(); folderCmd.Transaction = tran;
                        folderCmd.CommandText = "UPDATE Folders SET ItemsCount = MAX(0, ItemsCount - @Cnt), LastModified = datetime('now', 'utc') WHERE OutlookFolderID = @FID";
                        folderCmd.Parameters.AddWithValue("@Cnt", g.Count());
                        folderCmd.Parameters.AddWithValue("@FID", g.Key);
                        await folderCmd.ExecuteNonQueryAsync();
                    }
                    tran.Commit();
                }
            }
        }

        private async Task UpdateFolderCountsInDb(string folderId, int subCount, int itemCount)
        {
            try
            {
                using (var conn = new SqliteConnection(_mainDbConnectionString))
                {
                    await conn.OpenAsync();
                    var cmd = conn.CreateCommand();
                    cmd.CommandText = "UPDATE Folders SET SubFoldersCount = @S, ItemsCount = @I, LastModified = datetime('now', 'utc') WHERE OutlookFolderID = @ID";
                    cmd.Parameters.AddWithValue("@S", subCount);
                    cmd.Parameters.AddWithValue("@I", itemCount);
                    cmd.Parameters.AddWithValue("@ID", folderId);
                    await cmd.ExecuteNonQueryAsync();
                }
            }
            catch { }
        }

        private async Task SyncFolderCountsToDb(string folderId, int items, int subs)
        {
            await UpdateFolderCountsInDb(folderId, subs, items);
        }
    }
}