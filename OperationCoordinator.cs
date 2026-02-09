using EmailArchiveApp.Core.Data;
using EmailArchiveApp.Core.Models;
using EmailArchiveApp.Core.Helpers;
using Microsoft.Data.Sqlite;
using Microsoft.Office.Interop.Outlook;
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;

namespace EmailArchiveApp.Core.Services
{
    public class OperationCoordinator
    {
        private readonly Application _outlookApp;
        private static readonly SemaphoreSlim _operationLock = new SemaphoreSlim(1, 1);
        private bool _isOperationInProgress = false;

        public OperationCoordinator(Application outlookApp)
        {
            _outlookApp = outlookApp ?? throw new ArgumentNullException(nameof(outlookApp));
        }

        private async Task<OperationContext> BeginOperationAsync(string operationName)
        {
            await _operationLock.WaitAsync();
            if (_isOperationInProgress) { _operationLock.Release(); throw new InvalidOperationException("Busy."); }
            _isOperationInProgress = true;
            SqliteConnection.ClearAllPools();
            return new OperationContext { OperationName = operationName, StartTime = DateTime.UtcNow, Stopwatch = Stopwatch.StartNew() };
        }

        private async Task EndOperationAsync(OperationContext context, bool success)
        {
            try { context.Stopwatch.Stop(); AppLogger.Info($"{context.OperationName} Completed. Duration: {context.Stopwatch.Elapsed}"); }
            finally { _isOperationInProgress = false; _operationLock.Release(); }
        }

        public async Task<bool> ExecuteDatabaseLoadAsync(List<string> accounts, IProgress<ProgressReport> p, CancellationToken t)
        {
            OperationContext context = null;
            string scanDbConnectionString = null;
            try
            {
                context = await BeginOperationAsync("DATABASE LOAD");
                p?.Report(new ProgressReport { Message = "Creating scan database...", Percentage = 5 });
                scanDbConnectionString = DatabaseManager.CreateScanDatabase();
                new DataManager().CreateDatabaseSchema(scanDbConnectionString, DataManager.DbType.Scan);
                await SaveManagedAccountsAsync(accounts);
                p?.Report(new ProgressReport { Message = "Scanning Outlook data...", Percentage = 10 });
                var folderRepo = new FolderRepository(scanDbConnectionString);
                var emailRepo = new EmailRepository(scanDbConnectionString);
                var outlookService = new OutlookDataService(folderRepo, emailRepo);
                await Task.Run(() => outlookService.SyncOutlookDataToDatabaseAsync(_outlookApp, accounts, p, t), t);
                SqliteConnection.ClearAllPools();
                GC.Collect(); GC.WaitForPendingFinalizers();
                p?.Report(new ProgressReport { Message = "Migrating data...", Percentage = 95 });
                var migrationService = new MigrationService(_outlookApp);
                await migrationService.MigrateScanToMainAsync(scanDbConnectionString);
                scanDbConnectionString = null;
                p?.Report(new ProgressReport { Message = "Finalizing...", Percentage = 100 });
                await EndOperationAsync(context, true);
                return true;
            }
            catch (System.Exception ex)
            {
                AppLogger.Error("Database load failed", ex);
                if (context != null) await EndOperationAsync(context, false);
                throw; 
            }
            finally { if (scanDbConnectionString != null) try { DatabaseManager.DeleteScanDatabase(scanDbConnectionString); } catch { } }
        }

        public async Task<(bool success, List<EmailModel> archivedEmails)> ExecuteArchiveAsync(
            List<EmailModel> emails, IArchiveService service, string path, IProgress<ProgressDetailViewModel> p, CancellationToken t, Action<bool> c)
        {
            OperationContext context = null;
            try
            {
                context = await BeginOperationAsync("ARCHIVE OPERATION");
                AppLogger.Info("Validating Exchange connection before archiving...");
                bool isConnected = await ConnectionValidator.ValidateWithRetryAsync(_outlookApp);
                if (!isConnected) { AppLogger.Error("Archive aborted: Unstable Exchange Connection"); throw new InvalidOperationException("Cannot establish stable connection."); }
                var perfLogger = new PerformanceLogger();
                perfLogger.StartMainTimer();
                GC.Collect(); GC.WaitForPendingFinalizers();
                var archivedEmails = await service.ArchiveEmailsAsync(emails, path, p, t, c, perfLogger);
                perfLogger.LogSummary("ARCHIVE", emails.Count);
                await EndOperationAsync(context, true);
                return (true, archivedEmails);
            }
            catch (System.Exception ex)
            {
                AppLogger.Error("Archive failed", ex);
                if (context != null) await EndOperationAsync(context, false);
                throw;
            }
        }

        public async Task<bool> ExecutePermanentDeletionAsync(
            List<EmailModel> emailsToDelete, IProgress<ProgressDetailViewModel> progress, CancellationToken cancellationToken, Action<bool> updateCounters)
        {
            OperationContext context = null;
            try
            {
                context = await BeginOperationAsync("PERMANENT DELETION");
                bool isConnected = await ConnectionValidator.ValidateWithRetryAsync(_outlookApp);
                if (!isConnected) throw new InvalidOperationException("Cannot establish stable connection.");
                var deletionService = new OutlookDeletionService(_outlookApp, new ActionStatusRepository(DatabaseManager.GetMainConnectionString()), new FolderRepository(DatabaseManager.GetMainConnectionString()));
                await deletionService.DeleteEmailsPermanentlyFromOutlookAsync(emailsToDelete, progress, cancellationToken, updateCounters);

                var folderProgress = new Progress<ProgressReport>(r => { AppLogger.Info($"Auto-Cleanup: {r.Message}"); });
                await deletionService.DeleteAllEmptyFoldersAsync(folderProgress);

                await EndOperationAsync(context, true);
                return true;
            }
            catch (System.Exception ex)
            {
                AppLogger.Error("Deletion failed", ex);
                if (context != null) await EndOperationAsync(context, false);
                throw;
            }
        }

        private async Task SaveManagedAccountsAsync(List<string> managedAccounts)
        {
            using (var conn = new SqliteConnection(DatabaseManager.GetMainConnectionString()))
            {
                await conn.OpenAsync();
                var cmd = conn.CreateCommand(); cmd.CommandText = "DELETE FROM ManagedAccounts;"; await cmd.ExecuteNonQueryAsync();
                using (var transaction = conn.BeginTransaction())
                {
                    var insertCmd = conn.CreateCommand(); insertCmd.Transaction = transaction;
                    insertCmd.CommandText = @"INSERT INTO ManagedAccounts (AccountFolderPath, DeletedItemsID) VALUES (@Path, @DeletedItemsID);";
                    Stores stores = null;
                    try
                    {
                        stores = _outlookApp.Session.Stores;
                        foreach (Store store in stores)
                        {
                            MAPIFolder root = null;
                            try
                            {
                                root = store.GetRootFolder();
                                if (managedAccounts.Contains(root.FolderPath))
                                {
                                    string dId = null;
                                    try { var d = store.GetDefaultFolder(OlDefaultFolders.olFolderDeletedItems); dId = d.EntryID; Marshal.ReleaseComObject(d); } catch { }
                                    insertCmd.Parameters.Clear();
                                    insertCmd.Parameters.AddWithValue("@Path", root.FolderPath);
                                    insertCmd.Parameters.AddWithValue("@DeletedItemsID", (object)dId ?? DBNull.Value);
                                    await insertCmd.ExecuteNonQueryAsync();
                                }
                            }
                            finally { if (root != null) System.Runtime.InteropServices.Marshal.ReleaseComObject(root); }
                        }
                    }
                    finally { if (stores != null) System.Runtime.InteropServices.Marshal.ReleaseComObject(stores); }
                    transaction.Commit();
                }
            }
        }
    }
    internal class OperationContext { public string OperationName { get; set; } public DateTime StartTime { get; set; } public DateTime EndTime { get; set; } public Stopwatch Stopwatch { get; set; } }
}