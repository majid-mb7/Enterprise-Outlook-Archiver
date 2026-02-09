using EmailArchiveApp.Core.Data;
using EmailArchiveApp.Core.Helpers;
using EmailArchiveApp.Core.Models;
using EmailArchiveApp.Core.Services;
using Microsoft.Data.Sqlite;
using Microsoft.Office.Interop.Outlook;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;

namespace EmailArchiveApp.Core.Services
{
    public class DesktopArchiveService : IArchiveService
    {
        private readonly Application _outlookApp;
        private readonly IFolderRepository _folderRepository;
        private readonly IEmailRepository _emailRepository;
        private readonly IActionStatusRepository _actionStatusRepository;
        private Dictionary<string, string> _folderStoreIdCache = new Dictionary<string, string>();
        private readonly OutlookItemLocator _locator;

        public DesktopArchiveService(Application outlookApp)
        {
            _outlookApp = outlookApp;
            var mainDb = DatabaseManager.GetMainConnectionString();
            _folderRepository = new FolderRepository(mainDb);
            _emailRepository = new EmailRepository(mainDb);
            _actionStatusRepository = new ActionStatusRepository(mainDb);
            _locator = new OutlookItemLocator(outlookApp);
        }

        public async Task<List<EmailModel>> ArchiveEmailsAsync(List<EmailModel> emails, string root, IProgress<ProgressDetailViewModel> p, CancellationToken t, Action<bool> c, PerformanceLogger l, object creds = null)
        {
            var successList = new List<EmailModel>();
            _folderStoreIdCache.Clear();
            AppLogger.Info("Desktop Archive operation started (Smart Match Mode)");
            try
            {
                var allFolders = await _folderRepository.GetAllFoldersFromDbAsync();
                var lookup = allFolders.ToDictionary(f => f.OutlookFolderID, f => f.FolderPath);
                var sem = new SemaphoreSlim(4);
                var tasks = emails.Select(e => Task.Run(async () =>
                {
                    await sem.WaitAsync(t);
                    try { if (await ProcessSingleEmailAsync(e, root, lookup, p, t, l)) { c(true); lock (successList) successList.Add(e); } else c(false); }
                    finally { sem.Release(); }
                }, t));
                await Task.WhenAll(tasks);
                return successList;
            }
            finally { AppLogger.Info("Desktop Archive operation completed"); }
        }

        private async Task<bool> ProcessSingleEmailAsync(EmailModel email, string root, Dictionary<string, string> lookup, IProgress<ProgressDetailViewModel> p, CancellationToken t, PerformanceLogger l)
        {
            var retry = new RetryLogicService();
            return await retry.ExecuteWithRetryAsync(email, async (e) => await ExportEmailToDesktopAsync(e, root, lookup, p, t, l),
                (e, attempt, err) => { p?.Report(new ProgressDetailViewModel { OutlookEntryID = e.OutlookEntryID, Status = $"Retry {attempt}/3", Details = err }); }, t);
        }

        private async Task<bool> ExportEmailToDesktopAsync(EmailModel email, string root, Dictionary<string, string> lookup, IProgress<ProgressDetailViewModel> p, CancellationToken t, PerformanceLogger l)
        {
            var report = new ProgressDetailViewModel { OutlookEntryID = email.OutlookEntryID, Status = "Exporting" };
            object item = null;
            var timerId = l.StartStage();
            try
            {
                if (!lookup.TryGetValue(email.FolderID, out string path)) throw new InvalidOperationException("Folder path not found.");
                string dir = Path.Combine(root, LocalExportService.SanitizeFolderPath(path));
                Directory.CreateDirectory(dir);

                // SMART MATCH
                string safeSubject = string.IsNullOrWhiteSpace(email.Subject) ? "NoSubject" : PathHelper.SanitizeFileName(email.Subject);
                string safeDate = DateTime.Parse(email.CreationDate).ToString("yyyy-MM-dd_HH-mm-ss");
                if (Directory.GetFiles(dir, $"{safeDate}_{safeSubject}_*.msg").Any())
                {
                    long size = new FileInfo(Directory.GetFiles(dir, $"{safeDate}_{safeSubject}_*.msg").First()).Length;
                    await UpdateDbAsArchived(email.OutlookEntryID, size);
                    await _actionStatusRepository.AddOrUpdateStatusAsync(new ActionStatusModel { EmailID = email.OutlookEntryID, ActionType = "EXPORT_DESKTOP", Status = "SUCCESS", ErrorMessage = "Smart Matched" });
                    report.Status = "Skipped"; report.Details = "File exists"; p?.Report(report); return true;
                }

                string storeId = GetStoreIdForFolder(email.FolderID);
                item = _locator.FindItem(email.OutlookEntryID, storeId, email.FolderID, email.SearchKey);
                if (item == null)
                {
                    await _actionStatusRepository.AddOrUpdateStatusAsync(new ActionStatusModel { EmailID = email.OutlookEntryID, ActionType = "EXPORT_DESKTOP", Status = "FAILED", ErrorMessage = "Item not found" });
                    return false;
                }

                string subject = "Unknown"; try { subject = ((dynamic)item).Subject; } catch { subject = safeSubject; }
                email.Subject = subject;
                string file = Path.Combine(dir, LocalExportService.CreateSafeFileName(email));
                if (File.Exists(file)) File.Delete(file);
                ((dynamic)item).SaveAs(file, OlSaveAsType.olMSG);
                await Task.Delay(50);
                l.StopStage(timerId, PerformanceLogger.ArchiveStage.Export);
                t.ThrowIfCancellationRequested();
                await UpdateDbAsArchived(email.OutlookEntryID, new FileInfo(file).Length);
                await _actionStatusRepository.AddOrUpdateStatusAsync(new ActionStatusModel { EmailID = email.OutlookEntryID, ActionType = "EXPORT_DESKTOP", Status = "SUCCESS" });
                report.Status = "Success"; report.Details = "Archived";
                return true;
            }
            catch (System.Exception ex)
            {
                report.Status = "Failed"; report.Details = ex.Message;
                await _actionStatusRepository.AddOrUpdateStatusAsync(new ActionStatusModel { EmailID = email.OutlookEntryID, ActionType = "EXPORT_DESKTOP", Status = "FAILED", ErrorMessage = ex.Message });
                return false;
            }
            finally { p?.Report(report); if (item != null) Marshal.ReleaseComObject(item); }
        }

        private async Task UpdateDbAsArchived(string id, long size)
        {
            await _emailRepository.UpdateEmailDesktopSizeAsync(id, size);
            using (var conn = new SqliteConnection(DatabaseManager.GetMainConnectionString()))
            {
                await conn.OpenAsync(); var cmd = conn.CreateCommand();
                cmd.CommandText = "UPDATE Emails SET IsArchived = 1, LastModified = datetime('now', 'utc') WHERE OutlookEntryID = @ID";
                cmd.Parameters.AddWithValue("@ID", id); await cmd.ExecuteNonQueryAsync();
            }
        }

        private string GetStoreIdForFolder(string id)
        {
            if (string.IsNullOrEmpty(id)) return null;
            if (_folderStoreIdCache.TryGetValue(id, out string cache)) return cache;
            MAPIFolder f = null; try { f = _outlookApp.Session.GetFolderFromID(id); if (f != null) { string sId = f.StoreID; _folderStoreIdCache[id] = sId; return sId; } } catch { } finally { if (f != null) Marshal.ReleaseComObject(f); }
            return null;
        }
    }
}