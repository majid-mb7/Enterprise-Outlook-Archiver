using EmailArchiveApp.Core.Services;
using Microsoft.Data.Sqlite;
using SQLitePCL;
using System;

namespace EmailArchiveApp.Core.Data
{
    public class DataManager
    {
        private static bool _isInitialized = false;
        private static readonly object _lock = new object();

        public void Initialize()
        {
            lock (_lock)
            {
                if (_isInitialized) return;
                try
                {
                    Batteries.Init();
                    CreateDatabaseSchema(DatabaseManager.GetMainConnectionString(), DbType.Main);
                    _isInitialized = true;
                    AppLogger.Info("Database Schema Initialized.");
                }
                catch (Exception ex) { AppLogger.Error("DB Init Fatal", ex); throw; }
            }
        }

        public void CreateDatabaseSchema(string connectionString, DbType dbType)
        {
            string sql = @"
                CREATE TABLE IF NOT EXISTS Folders (
                    OutlookFolderID TEXT PRIMARY KEY NOT NULL, SearchKey TEXT, FolderName TEXT NOT NULL, ParentFolderID TEXT, FolderPath TEXT NOT NULL,
                    SubFoldersCount INTEGER DEFAULT 0, ItemsCount INTEGER DEFAULT 0, IsDeleted INTEGER DEFAULT 0, LastModified TEXT DEFAULT CURRENT_TIMESTAMP
                );
                CREATE TABLE IF NOT EXISTS Emails (
                    OutlookEntryID TEXT PRIMARY KEY NOT NULL, SearchKey TEXT, FolderID TEXT NOT NULL, Subject TEXT, SenderEmail TEXT, RecipientEmail TEXT,
                    EmailType TEXT, CreationDate TEXT NOT NULL, EmailOutlookSize INTEGER DEFAULT 0, EmailOneDriveSize INTEGER, EmailGoogleDriveSize INTEGER, 
                    EmailDesktopSize INTEGER, IsArchived INTEGER DEFAULT 0, IsEmailDeleted INTEGER DEFAULT 0, LastModified TEXT DEFAULT CURRENT_TIMESTAMP
                );
                CREATE INDEX IF NOT EXISTS idx_folders_parent ON Folders(ParentFolderID);
                CREATE INDEX IF NOT EXISTS idx_emails_folder ON Emails(FolderID);
                CREATE INDEX IF NOT EXISTS idx_emails_date ON Emails(CreationDate);
                CREATE INDEX IF NOT EXISTS idx_emails_archived ON Emails(IsArchived, IsEmailDeleted);
                CREATE INDEX IF NOT EXISTS idx_emails_searchkey ON Emails(SearchKey); 
            ";

            string mainOnly = @"
                CREATE TABLE IF NOT EXISTS ActionStatus (
                    ActionID INTEGER PRIMARY KEY AUTOINCREMENT, EmailID TEXT, FolderID TEXT, ActionType TEXT, Status TEXT, LastUpdated TEXT, ErrorMessage TEXT,
                    FolderName TEXT, FolderPath TEXT
                );
                CREATE TABLE IF NOT EXISTS Credentials_OneDrive (Id INTEGER PRIMARY KEY, ClientId TEXT UNIQUE, TenantId TEXT, UserEmail TEXT);
                CREATE TABLE IF NOT EXISTS Credentials_GoogleDrive (Id INTEGER PRIMARY KEY, ClientId TEXT UNIQUE, ProjectId TEXT, AuthUri TEXT, TokenUri TEXT, AuthProviderCertUrl TEXT, ClientSecret TEXT, RedirectUri TEXT);
                CREATE TABLE IF NOT EXISTS ManagedAccounts (Id INTEGER PRIMARY KEY, AccountFolderPath TEXT UNIQUE, DeletedItemsID TEXT);
            ";

            try
            {
                using (var c = new SqliteConnection(connectionString))
                {
                    c.Open();
                    using (var cmd = c.CreateCommand()) { cmd.CommandText = "PRAGMA journal_mode=WAL; PRAGMA synchronous=NORMAL;"; cmd.ExecuteNonQuery(); }
                    using (var cmd = c.CreateCommand()) { cmd.CommandText = sql; cmd.ExecuteNonQuery(); }

                    if (dbType == DbType.Main)
                    {
                        using (var cmd = c.CreateCommand()) { cmd.CommandText = mainOnly; cmd.ExecuteNonQuery(); }
                        // Migrations
                        try { var cmd = c.CreateCommand(); cmd.CommandText = "ALTER TABLE Emails ADD COLUMN SearchKey TEXT;"; cmd.ExecuteNonQuery(); } catch { }
                        try { var cmd = c.CreateCommand(); cmd.CommandText = "ALTER TABLE Folders ADD COLUMN SearchKey TEXT;"; cmd.ExecuteNonQuery(); } catch { }
                        try { var cmd = c.CreateCommand(); cmd.CommandText = "ALTER TABLE ActionStatus ADD COLUMN FolderName TEXT; ALTER TABLE ActionStatus ADD COLUMN FolderPath TEXT;"; cmd.ExecuteNonQuery(); } catch { }

                        bool migrateManaged = false;
                        using (var cmd = c.CreateCommand()) { cmd.CommandText = "PRAGMA table_info(ManagedAccounts)"; using (var r = cmd.ExecuteReader()) { bool hasCol = false; while (r.Read()) { if (r.GetString(1) == "DeletedItemsID") hasCol = true; } migrateManaged = !hasCol; } }
                        if (migrateManaged) { using (var cmd = c.CreateCommand()) { cmd.CommandText = "ALTER TABLE ManagedAccounts ADD COLUMN DeletedItemsID TEXT"; cmd.ExecuteNonQuery(); } }
                    }
                }
            }
            catch (Exception ex) { throw new InvalidOperationException($"Schema create failed: {ex.Message}"); }
        }
        public enum DbType { Main, Scan }
    }
}