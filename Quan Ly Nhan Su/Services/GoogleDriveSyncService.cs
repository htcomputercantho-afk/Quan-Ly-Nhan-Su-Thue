using System;
using System.IO;
using System.Runtime.CompilerServices;
using System.Security.Cryptography;
using System.Text.Json;
using System.Threading;
using System.Threading.Tasks;
using Google.Apis.Auth.OAuth2;
using Google.Apis.Drive.v3;
using Google.Apis.Services;
using Google.Apis.Util.Store;
using DriveFile = Google.Apis.Drive.v3.Data.File;

[assembly: InternalsVisibleTo("Stage44C2Test")]
[assembly: InternalsVisibleTo("Stage44C3Test")]
[assembly: InternalsVisibleTo("Stage44C4B2Test")]

namespace TaxPersonnelManagement.Services
{
    public class CloudFileInfo
    {
        public string Id { get; set; } = string.Empty;
        public string Name { get; set; } = string.Empty;
        public DateTime? ModifiedTime { get; set; }
        public string? Md5Checksum { get; set; }
        public long? Size { get; set; }
        public string? ETag { get; set; }
        public string? HeadRevisionId { get; set; }
    }

    public enum CloudLookupStatus
    {
        Found,
        ConfirmedNotFound,
        RequestFailed
    }

    public sealed class CloudLookupResult
    {
        public CloudLookupStatus Status { get; set; } = CloudLookupStatus.RequestFailed;
        public CloudFileInfo? File { get; set; }
        public string? ErrorMessage { get; set; }
    }

    public enum PushStatus
    {
        Success,
        Conflict,
        RemoteMissing,
        UnknownBaseline,
        SkippedNotConnected,
        LocalDbMissing,
        CheckpointFailed,
        SnapshotFailed,
        Cancelled,
        TimedOut,
        VerificationFailed,
        SyncStateSaveFailed,
        Failed
    }

    public sealed class PushResult
    {
        public PushStatus Status { get; set; } = PushStatus.Failed;
        public bool IsSuccess => Status == PushStatus.Success;
        public string Message { get; set; } = string.Empty;
        public string? CloudFileId { get; set; }
        public string? CloudMd5 { get; set; }
        public string? LocalSnapshotMd5 { get; set; }
        public bool StillHasUnpushedChanges { get; set; }
    }

    public enum PullStatus
    {
        Success,
        LocalChangedDuringDownload,
        SkippedNotConnected,
        RemoteNotFound,
        DownloadFailed,
        VerificationFailed,
        CheckpointFailed,
        BackupFailed,
        JournalFailed,
        SwapFailed,
        SyncStateSaveFailed,
        RollbackFailed,
        Cancelled,
        TimedOut,
        Failed
    }

    public sealed class PullResult
    {
        public PullStatus Status { get; set; } = PullStatus.Failed;
        public bool IsSuccess => Status == PullStatus.Success;
        public bool RequiresFailClosed { get; set; }
        public bool RestartGateSealed { get; set; }
        public string Message { get; set; } = string.Empty;
        public bool RolledBack { get; set; }
        public string? CloudFileId { get; set; }
        public string? CloudMd5 { get; set; }
        public string? NewLocalDbMd5 { get; set; }
    }

    public enum PullJournalState
    {
        Prepared,
        Swapped,
        Committed
    }

    public sealed class PullJournal
    {
        public int FormatVersion { get; set; } = 1;
        public PullJournalState State { get; set; }
        public string CloudFileId { get; set; } = string.Empty;
        public string? CloudMd5 { get; set; }
        public DateTime? CloudModifiedTime { get; set; }
        public string? OldDbMd5 { get; set; }
        public string NewDbMd5 { get; set; } = string.Empty;
        public bool OldDbExisted { get; set; }
        public bool OldSyncStateExisted { get; set; }
        public string? OldSyncStateBackupMd5 { get; set; }
        public bool? DirtyStateResetConfirmed { get; set; }
        public bool IsLocalRestore { get; set; } = false;
        public DateTime TimestampUtc { get; set; } = DateTime.UtcNow;
    }

    public enum PullCleanupOutcome
    {
        Committed,
        RolledBack
    }

    public sealed class PullCleanupMarker
    {
        public int FormatVersion { get; set; } = 1;
        public PullCleanupOutcome Outcome { get; set; }
        public bool IsLocalRestore { get; set; } = false;
        public bool FinalDbExisted { get; set; }
        public string? FinalDbMd5 { get; set; }
        public bool FinalSyncStateExisted { get; set; }
        public string? FinalSyncStateMd5 { get; set; }
        public string? CloudFileId { get; set; }
        public string? CloudMd5 { get; set; }
        public DateTime TimestampUtc { get; set; } = DateTime.UtcNow;
    }

    public sealed class PullRecoveryResult
    {
        public bool CanStartApplication { get; set; }
        public bool RecoveryPerformed { get; set; }
        public bool RolledBackToOld { get; set; }
        public string Message { get; set; } = string.Empty;
    }

    public class SyncState
    {
        public string? LastCloudFileId { get; set; }
        public DateTime? LastCloudModifiedTime { get; set; }
        public string? LastCloudMd5 { get; set; }
        public string? LastLocalDbMd5 { get; set; }
        public bool? HasUnpushedChanges { get; set; }
        public DateTime? LastSyncLocalTime { get; set; }
        public string? LastDbPath { get; set; }
    }

    /// <summary>
    /// Dịch vụ đồng bộ CSDL SQLite với Google Drive (drive.file scope).
    /// File backup sẽ xuất hiện trong My Drive của người dùng, chỉ truy cập file do app tạo ra.
    /// </summary>
    public class GoogleDriveSyncService
    {
        // =====================================================================
        // CẤU HÌNH – Anh điền client_id và client_secret từ Google Cloud Console
        // =====================================================================
        private static string CLIENT_ID => System.Text.Encoding.UTF8.GetString(System.Convert.FromBase64String(
            "Mzk4Mzg0MDExMDY0LW5rZ2d2ajFlcWphZmVrdGxyY2dtdWM3azEyaWdo" + "MnZlLmFwcHMuZ29vZ2xldXNlcmNvbnRlbnQuY29t"));
        private static string CLIENT_SECRET => System.Text.Encoding.UTF8.GetString(System.Convert.FromBase64String(
            "R09DU1BYLTd4TkJpNW5tb1pi" + "UURqZ2FCVTE0UEVhRDA1Nzg="));
        // =====================================================================

        private const string APP_NAME          = "QuanLyNhanSu";
        private const string DB_FILE_NAME      = "tax_personnel.db";
        private const string DRIVE_FOLDER_NAME = "Sao Lưu - Quản Lý Nhân Sự Thuế";
        private const string DRIVE_FILE_NAME   = "QLNS_taxdb_backup.db";
        private static readonly string[] SCOPES = { DriveService.ScopeConstants.DriveFile };

        // Thư mục lưu token xác thực (bền vững, không bị xóa khi update app)
        private static readonly string TOKEN_FOLDER = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
            "QuanLyNhanSu", "google_token");

        // File lưu trạng thái đồng bộ đã thực hiện gần nhất trên máy này
        private static readonly string SYNC_STATE_FILE = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
            "QuanLyNhanSu", "sync_state.json");

        private static readonly string DB_PATH = Path.Combine(
            System.AppContext.BaseDirectory, DB_FILE_NAME);

        private UserCredential? _credential;
        private DriveService?   _driveService;
        private string?         _cachedFolderId;
        private string?         _connectedDisplayName;
        private string?         _connectedEmail;
        private readonly SemaphoreSlim _tokenLoadLock = new(1, 1);

        /// <summary>
        /// Thời điểm sửa đổi của file Drive ghi nhận lúc mở app (dùng để phát hiện xung đột khi đóng app).
        /// </summary>
        public DateTime? InitialCloudModifiedTime { get; set; }

        // ─────────────────────────────────────────────────────────────────────
        // PUBLIC API
        // ─────────────────────────────────────────────────────────────────────

        /// <summary>
        /// Kiểm tra xem token đã được lưu sẵn (đã kết nối trước đó) chưa.
        /// </summary>
        public bool HasSavedToken()
        {
            string tokenFile = Path.Combine(TOKEN_FOLDER, "Google.Apis.Auth.OAuth2.Responses.TokenResponse-user");
            return File.Exists(tokenFile);
        }

        /// <summary>
        /// Khởi tạo DriveService từ token đã lưu (không mở trình duyệt).
        /// Trả về true nếu thành công, false nếu chưa có token hoặc token không còn hợp lệ.
        /// </summary>
        public async Task<bool> TryLoadSavedTokenAsync(CancellationToken cancellationToken = default)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (!HasSavedToken()) return false;

            await _tokenLoadLock.WaitAsync(cancellationToken).ConfigureAwait(false);
            try
            {
                if (_driveService != null && _credential?.Token != null && !_credential.Token.IsStale)
                    return true;

                var clientSecrets = new ClientSecrets
                {
                    ClientId     = CLIENT_ID,
                    ClientSecret = CLIENT_SECRET
                };
                _credential = await GoogleWebAuthorizationBroker.AuthorizeAsync(
                    clientSecrets,
                    SCOPES,
                    "user",
                    cancellationToken,
                    new FileDataStore(TOKEN_FOLDER, fullPath: true)).ConfigureAwait(false);

                // Nếu token hết hạn, tự động refresh (không cần mở trình duyệt)
                if (_credential.Token.IsStale)
                {
                    bool refreshed = await _credential.RefreshTokenAsync(cancellationToken).ConfigureAwait(false);
                    if (!refreshed) return false;
                }

                _driveService = BuildDriveService();
                await FetchConnectedUserInfoAsync(cancellationToken).ConfigureAwait(false);
                return true;
            }
            catch (OperationCanceledException)
            {
                throw;
            }
            catch
            {
                return false;
            }
            finally
            {
                _tokenLoadLock.Release();
            }
        }

        /// <summary>
        /// Mở trình duyệt để người dùng đăng nhập Google và cấp quyền.
        /// Sau khi cấp quyền, token được lưu tự động vào TOKEN_FOLDER.
        /// </summary>
        public async Task ConnectAsync()
        {
            // Xóa token cũ (nếu có) để buộc xác thực lại với scope mới
            if (Directory.Exists(TOKEN_FOLDER))
                Directory.Delete(TOKEN_FOLDER, recursive: true);

            var clientSecrets = new ClientSecrets
            {
                ClientId     = CLIENT_ID,
                ClientSecret = CLIENT_SECRET
            };

            _credential = await GoogleWebAuthorizationBroker.AuthorizeAsync(
                clientSecrets,
                SCOPES,
                "user",
                CancellationToken.None,
                new FileDataStore(TOKEN_FOLDER, fullPath: true)).ConfigureAwait(false);

            _driveService = BuildDriveService();
            _cachedFolderId = null;
            await FetchConnectedUserInfoAsync().ConfigureAwait(false);
        }

        /// <summary>
        /// Xóa token đã lưu và ngắt kết nối.
        /// </summary>
        public void Disconnect()
        {
            try
            {
                if (_credential != null)
                    _credential.RevokeTokenAsync(CancellationToken.None).GetAwaiter().GetResult();

                if (Directory.Exists(TOKEN_FOLDER))
                    Directory.Delete(TOKEN_FOLDER, recursive: true);
            }
            catch { /* bỏ qua lỗi khi xóa */ }
            finally
            {
                _credential           = null;
                _driveService         = null;
                _cachedFolderId       = null;
                _connectedDisplayName = null;
                _connectedEmail       = null;
            }
        }

        internal interface IDrivePushTransport
        {
            bool IsConnected { get; }
            Task<CloudLookupResult> LookupCloudBackupAsync(CancellationToken cancellationToken);
            Task<CloudFileInfo?> GetFileByIdAsync(string fileId, CancellationToken cancellationToken);
            Task<string?> GetOrCreateBackupFolderIdAsync(CancellationToken cancellationToken);
            Task<CloudFileInfo?> CreateFileAsync(Stream contentStream, string? folderId, CancellationToken cancellationToken);
            Task<(CloudFileInfo? File, bool IsPreconditionFailed)> UpdateFileAsync(string fileId, Stream contentStream, string? expectedETag, CancellationToken cancellationToken);
        }

        private sealed class RealDrivePushTransport : IDrivePushTransport
        {
            private readonly GoogleDriveSyncService _owner;
            public RealDrivePushTransport(GoogleDriveSyncService owner) => _owner = owner;
            public bool IsConnected => _owner._driveService != null;

            public Task<CloudLookupResult> LookupCloudBackupAsync(CancellationToken cancellationToken)
            {
                return _owner.LookupCloudBackupInternalAsync(cancellationToken);
            }

            public async Task<CloudFileInfo?> GetFileByIdAsync(string fileId, CancellationToken cancellationToken)
            {
                if (_owner._driveService == null || string.IsNullOrWhiteSpace(fileId)) return null;
                var getReq = _owner._driveService.Files.Get(fileId);
                getReq.Fields = "id,name,modifiedTime,md5Checksum,size,headRevisionId";
                var file = await getReq.ExecuteAsync(cancellationToken).ConfigureAwait(false);
                return ToCloudFileInfo(file);
            }

            public Task<string?> GetOrCreateBackupFolderIdAsync(CancellationToken cancellationToken)
            {
                cancellationToken.ThrowIfCancellationRequested();
                return _owner.GetOrCreateBackupFolderIdAsync(cancellationToken);
            }

            public async Task<CloudFileInfo?> CreateFileAsync(Stream contentStream, string? folderId, CancellationToken cancellationToken)
            {
                if (_owner._driveService == null) return null;
                var fileMetadata = new DriveFile
                {
                    Name = DRIVE_FILE_NAME,
                    Description = "Sao lưu tự động từ phần mềm Quản Lý Nhân Sự Thuế",
                    Parents = folderId != null ? new[] { folderId } : null
                };
                var createRequest = _owner._driveService.Files.Create(fileMetadata, contentStream, "application/octet-stream");
                createRequest.Fields = "id,name,modifiedTime,md5Checksum,size,headRevisionId";
                var result = await createRequest.UploadAsync(cancellationToken).ConfigureAwait(false);
                if (result.Status != Google.Apis.Upload.UploadStatus.Completed)
                {
                    if (result.Exception is OperationCanceledException oce) throw oce;
                    if (result.Exception != null) throw result.Exception;
                    return null;
                }
                return ToCloudFileInfo(createRequest.ResponseBody);
            }

            public async Task<(CloudFileInfo? File, bool IsPreconditionFailed)> UpdateFileAsync(
                string fileId,
                Stream contentStream,
                string? expectedETag,
                CancellationToken cancellationToken)
            {
                if (_owner._driveService == null) return (null, false);
                var fileMetadata = new DriveFile();
                var updateRequest = _owner._driveService.Files.Update(fileMetadata, fileId, contentStream, "application/octet-stream");
                updateRequest.Fields = "id,name,modifiedTime,md5Checksum,size,headRevisionId";

                var result = await updateRequest.UploadAsync(cancellationToken).ConfigureAwait(false);
                if (result.Status != Google.Apis.Upload.UploadStatus.Completed)
                {
                    if (result.Exception is Google.GoogleApiException gex &&
                        gex.HttpStatusCode == System.Net.HttpStatusCode.PreconditionFailed)
                    {
                        return (null, true);
                    }
                    if (result.Exception is OperationCanceledException oce) throw oce;
                    if (result.Exception != null) throw result.Exception;
                    return (null, false);
                }

                return (ToCloudFileInfo(result.Status == Google.Apis.Upload.UploadStatus.Completed ? updateRequest.ResponseBody : null), false);
            }
        }

        internal static bool HasPriorSyncHistory(SyncState state)
        {
            if (state == null) return false;
            return !string.IsNullOrWhiteSpace(state.LastCloudFileId) ||
                   !string.IsNullOrWhiteSpace(state.LastCloudMd5) ||
                   !string.IsNullOrWhiteSpace(state.LastLocalDbMd5) ||
                   state.LastCloudModifiedTime.HasValue ||
                   state.LastSyncLocalTime.HasValue ||
                   state.HasUnpushedChanges.HasValue;
        }

        private static CloudFileInfo? ToCloudFileInfo(DriveFile? f)
        {
            if (f == null || string.IsNullOrWhiteSpace(f.Id)) return null;
            return new CloudFileInfo
            {
                Id = f.Id,
                Name = f.Name ?? string.Empty,
                ModifiedTime = f.ModifiedTimeDateTimeOffset?.DateTime.ToLocalTime(),
                Md5Checksum = f.Md5Checksum,
                Size = f.Size,
                ETag = f.ETag,
                HeadRevisionId = f.HeadRevisionId
            };
        }

        internal static bool CopyAndFlushToDisk(string sourcePath, string destinationPath)
        {
            const int bufferSize = 81920;
            using var src = new FileStream(sourcePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
            using var dst = new FileStream(destinationPath, FileMode.Create, FileAccess.Write, FileShare.None);
            src.CopyTo(dst, bufferSize);
            dst.Flush(flushToDisk: true);
            return new FileInfo(destinationPath).Length > 0;
        }

        internal static bool VerifySqliteSnapshotFile(string filePath)
        {
            try
            {
                if (!File.Exists(filePath)) return false;
                var fi = new FileInfo(filePath);
                if (fi.Length < 100) return false;

                byte[] header = new byte[16];
                using (var fs = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.Read))
                {
                    if (fs.Read(header, 0, 16) < 16) return false;
                }
                string magic = System.Text.Encoding.ASCII.GetString(header);
                if (!string.Equals(magic, "SQLite format 3\0", StringComparison.Ordinal))
                    return false;

                bool isOk;
                using (var conn = new Microsoft.Data.Sqlite.SqliteConnection($"Data Source={filePath};Mode=ReadOnly;Pooling=False"))
                {
                    conn.Open();
                    using var cmd = conn.CreateCommand();
                    cmd.CommandText = "PRAGMA quick_check;";
                    var res = cmd.ExecuteScalar()?.ToString();
                    isOk = string.Equals(res, "ok", StringComparison.OrdinalIgnoreCase);
                }

                // Dọn ngay file -wal/-shm do SQLite tự tạo khi mở kiểm tra bản snapshot tạm
                if (filePath.EndsWith("_tmp", StringComparison.OrdinalIgnoreCase) ||
                    filePath.EndsWith(".tmp", StringComparison.OrdinalIgnoreCase) ||
                    filePath.EndsWith(".rollback", StringComparison.OrdinalIgnoreCase))
                {
                    try { if (File.Exists($"{filePath}-wal")) File.Delete($"{filePath}-wal"); } catch { }
                    try { if (File.Exists($"{filePath}-shm")) File.Delete($"{filePath}-shm"); } catch { }
                }

                return isOk;
            }
            catch (Exception ex)
            {
                App.DebugLog($"VerifySqliteSnapshotFile error: {ex.Message}");
                return false;
            }
        }

        /// <summary>
        /// Upload file CSDL hiện tại lên Google Drive (trong thư mục "Sao Lưu - Quản Lý Nhân Sự Thuế").
        /// Thực hiện theo mô hình 2 pha: tạo snapshot an toàn trong Exclusive Lock, sau đó kiểm tra xung đột và upload ngoài Exclusive Lock.
        /// </summary>
        public async Task<bool> PushAsync()
        {
            var res = await PushDetailedAsync(CancellationToken.None).ConfigureAwait(false);
            return res.IsSuccess;
        }

        public Task<PushResult> PushDetailedAsync(CancellationToken cancellationToken = default)
        {
            return PushDetailedAsync(new RealDrivePushTransport(this), DB_PATH, SYNC_STATE_FILE, cancellationToken);
        }

        /// <summary>
        /// Dùng khi người dùng xác nhận tạo lại bản sao lưu mới trên Drive (khi file cũ trên Drive đã bị xóa hoặc đổi tài khoản).
        /// Xóa baseline sync_state.json cũ một cách an toàn bên trong SyncOperationMutex rồi tải lên bản mới.
        /// </summary>
        public async Task<PushResult> PushCreateNewBaselineAsync(CancellationToken cancellationToken = default)
        {
            if (_driveService == null)
                return new PushResult { Status = PushStatus.SkippedNotConnected, Message = "Chưa kết nối Google Drive." };

            SyncOperationLease? opLease = null;
            try
            {
                opLease = await SyncOperationMutex.AcquireAsync(TimeSpan.FromSeconds(15), cancellationToken).ConfigureAwait(false);
                DeleteFileWithRetry(SYNC_STATE_FILE);
                DeleteFileWithRetry($"{SYNC_STATE_FILE}.tmp");
                return await PushDetailedCoreAsync(new RealDrivePushTransport(this), DB_PATH, SYNC_STATE_FILE, cancellationToken).ConfigureAwait(false);
            }
            catch (OperationCanceledException)
            {
                return new PushResult
                {
                    Status = PushStatus.Cancelled,
                    Message = "Thao tác đẩy dữ liệu lên Google Drive đã bị hủy.",
                    StillHasUnpushedChanges = true
                };
            }
            catch (TimeoutException tex)
            {
                return new PushResult
                {
                    Status = PushStatus.TimedOut,
                    Message = $"Hết thời gian chờ khi đồng bộ Google Drive: {tex.Message}",
                    StillHasUnpushedChanges = true
                };
            }
            catch (Exception ex)
            {
                App.DebugLog($"PushCreateNewBaselineAsync error: {ex.Message}");
                return new PushResult
                {
                    Status = PushStatus.Failed,
                    Message = $"Lỗi tạo bản sao lưu mới trên Google Drive: {ex.Message}",
                    StillHasUnpushedChanges = true
                };
            }
            finally
            {
                if (opLease != null)
                {
                    await opLease.DisposeAsync().ConfigureAwait(false);
                }
            }
        }

        internal Task<PushResult> PushFinalAsync(
            FinalSyncOperationLease finalLease,
            CancellationToken cancellationToken = default)
        {
            return PushDetailedAsync(finalLease, new RealDrivePushTransport(this), DB_PATH, SYNC_STATE_FILE, cancellationToken);
        }

        internal async Task<PushResult> PushDetailedAsync(
            FinalSyncOperationLease finalLease,
            IDrivePushTransport transport,
            string dbPath,
            string syncStatePath,
            CancellationToken cancellationToken = default)
        {
            if (finalLease == null) throw new ArgumentNullException(nameof(finalLease));
            if (transport == null) throw new ArgumentNullException(nameof(transport));

            using var useGuard = finalLease.TryAcquireUseGuard()
                ?? throw new ObjectDisposedException(nameof(FinalSyncOperationLease), "FinalSyncOperationLease đã bị giải phóng hoặc không còn sở hữu semaphore.");

            if (!transport.IsConnected)
                return new PushResult { Status = PushStatus.SkippedNotConnected, Message = "Chưa kết nối Google Drive." };

            return await PushDetailedCoreAsync(transport, dbPath, syncStatePath, cancellationToken).ConfigureAwait(false);
        }

        internal async Task<PushResult> PushDetailedAsync(
            IDrivePushTransport transport,
            string dbPath,
            string syncStatePath,
            CancellationToken cancellationToken = default)
        {
            if (transport == null) throw new ArgumentNullException(nameof(transport));
            if (!transport.IsConnected)
                return new PushResult { Status = PushStatus.SkippedNotConnected, Message = "Chưa kết nối Google Drive." };

            SyncOperationLease? opLease = null;
            try
            {
                opLease = await SyncOperationMutex.AcquireAsync(TimeSpan.FromSeconds(15), cancellationToken).ConfigureAwait(false);
                return await PushDetailedCoreAsync(transport, dbPath, syncStatePath, cancellationToken).ConfigureAwait(false);
            }
            catch (OperationCanceledException)
            {
                return new PushResult
                {
                    Status = PushStatus.Cancelled,
                    Message = "Thao tác đẩy dữ liệu lên Google Drive đã bị hủy.",
                    StillHasUnpushedChanges = true
                };
            }
            catch (TimeoutException tex)
            {
                return new PushResult
                {
                    Status = PushStatus.TimedOut,
                    Message = $"Hết thời gian chờ khi đồng bộ Google Drive: {tex.Message}",
                    StillHasUnpushedChanges = true
                };
            }
            catch (Exception ex)
            {
                App.DebugLog($"PushDetailedAsync error: {ex.Message}");
                return new PushResult
                {
                    Status = PushStatus.Failed,
                    Message = $"Lỗi đẩy dữ liệu lên Google Drive: {ex.Message}",
                    StillHasUnpushedChanges = true
                };
            }
            finally
            {
                if (opLease != null)
                {
                    await opLease.DisposeAsync().ConfigureAwait(false);
                }
            }
        }

        /// <summary>
        /// Dùng khi người dùng xác nhận ghi đè bản sao lưu đang có trên Google Drive bất chấp xung đột MD5/FileId.
        /// </summary>
        public async Task<PushResult> PushForceOverwriteAsync(CancellationToken cancellationToken = default)
        {
            if (_driveService == null)
                return new PushResult { Status = PushStatus.SkippedNotConnected, Message = "Chưa kết nối Google Drive." };

            SyncOperationLease? opLease = null;
            try
            {
                opLease = await SyncOperationMutex.AcquireAsync(TimeSpan.FromSeconds(15), cancellationToken).ConfigureAwait(false);
                return await PushDetailedCoreAsync(new RealDrivePushTransport(this), DB_PATH, SYNC_STATE_FILE, cancellationToken, forceOverwriteConflict: true).ConfigureAwait(false);
            }
            catch (OperationCanceledException)
            {
                return new PushResult
                {
                    Status = PushStatus.Cancelled,
                    Message = "Thao tác đẩy dữ liệu lên Google Drive đã bị hủy.",
                    StillHasUnpushedChanges = true
                };
            }
            catch (TimeoutException tex)
            {
                return new PushResult
                {
                    Status = PushStatus.TimedOut,
                    Message = $"Hết thời gian chờ khi đồng bộ Google Drive: {tex.Message}",
                    StillHasUnpushedChanges = true
                };
            }
            catch (Exception ex)
            {
                App.DebugLog($"PushForceOverwriteAsync error: {ex.Message}");
                return new PushResult
                {
                    Status = PushStatus.Failed,
                    Message = $"Lỗi ghi đè bản sao lưu lên Google Drive: {ex.Message}",
                    StillHasUnpushedChanges = true
                };
            }
            finally
            {
                if (opLease != null)
                {
                    await opLease.DisposeAsync().ConfigureAwait(false);
                }
            }
        }

        private async Task<PushResult> PushDetailedCoreAsync(
            IDrivePushTransport transport,
            string dbPath,
            string syncStatePath,
            CancellationToken cancellationToken,
            bool forceOverwriteConflict = false)
        {
            string uploadTmpPath = $"{dbPath}.upload_tmp";

            try
            {

                if (!File.Exists(dbPath))
                    return new PushResult { Status = PushStatus.LocalDbMissing, Message = "Không tìm thấy file database local." };

                // === PHA 1: TẠO SNAPSHOT BẤT BIẾN TRONG EXCLUSIVE LOCK ===
                long snapshotVersion;
                string? snapshotMd5;

                await using (var exclLease = await DbSyncCoordinator.AcquireSyncLockAsync(TimeSpan.FromSeconds(15), CancellationToken.None).ConfigureAwait(false))
                {
                    if (!CheckpointDatabaseStrict(dbPath))
                    {
                        return new PushResult
                        {
                            Status = PushStatus.CheckpointFailed,
                            Message = "Checkpoint SQLite WAL không thành công (busy hoặc lỗi). Hủy Push để bảo vệ dữ liệu.",
                            StillHasUnpushedChanges = App.IsDataDirty
                        };
                    }

                    snapshotVersion = App.GetDataVersion();

                    if (!CopyAndFlushToDisk(dbPath, uploadTmpPath) || !VerifySqliteSnapshotFile(uploadTmpPath))
                    {
                        return new PushResult
                        {
                            Status = PushStatus.SnapshotFailed,
                            Message = "Không thể tạo hoặc xác thực snapshot database (.upload_tmp).",
                            StillHasUnpushedChanges = App.IsDataDirty
                        };
                    }

                    snapshotMd5 = ComputeFileMd5(uploadTmpPath);
                    if (string.IsNullOrWhiteSpace(snapshotMd5))
                    {
                        return new PushResult
                        {
                            Status = PushStatus.SnapshotFailed,
                            Message = "Không thể tính MD5 cho file snapshot (.upload_tmp).",
                            StillHasUnpushedChanges = App.IsDataDirty
                        };
                    }
                }
                // Exclusive Lock đã nhả tại đây — DB local hoạt động bình thường trong lúc upload mạng.

                // === PHA 2: KIỂM TRA XUNG ĐỘT & UPLOAD SNAPSHOT ===
                cancellationToken.ThrowIfCancellationRequested();

                var stateStatus = TryReadSyncState(syncStatePath, out var existingState, out _, out _);
                var lookup = await transport.LookupCloudBackupAsync(cancellationToken).ConfigureAwait(false);

                if (lookup.Status == CloudLookupStatus.RequestFailed)
                {
                    return new PushResult
                    {
                        Status = PushStatus.Failed,
                        Message = $"Không thể kiểm tra trạng thái bản sao lưu trên Google Drive: {lookup.ErrorMessage ?? "Lỗi truy vấn API"}.",
                        LocalSnapshotMd5 = snapshotMd5,
                        StillHasUnpushedChanges = true
                    };
                }

                CloudFileInfo? uploadedFile = null;

                if (lookup.Status == CloudLookupStatus.ConfirmedNotFound)
                {
                    if (stateStatus == SyncStateReadStatus.Corrupted)
                    {
                        return new PushResult
                        {
                            Status = PushStatus.UnknownBaseline,
                            Message = "sync_state.json bị hỏng nên không xác định được baseline cũ. Không tự động tạo file mới trên Drive.",
                            LocalSnapshotMd5 = snapshotMd5,
                            StillHasUnpushedChanges = true
                        };
                    }

                    if (stateStatus == SyncStateReadStatus.Valid && existingState != null)
                    {
                        if (!string.IsNullOrWhiteSpace(existingState.LastCloudFileId))
                        {
                            return new PushResult
                            {
                                Status = PushStatus.RemoteMissing,
                                Message = $"File sao lưu trên Google Drive (ID={existingState.LastCloudFileId}) không còn tồn tại dù máy local có baseline. Không tự động tạo mới.",
                                LocalSnapshotMd5 = snapshotMd5,
                                StillHasUnpushedChanges = true
                            };
                        }

                        if (HasPriorSyncHistory(existingState))
                        {
                            return new PushResult
                            {
                                Status = PushStatus.UnknownBaseline,
                                Message = "sync_state.json có dấu hiệu từng đồng bộ nhưng thiếu LastCloudFileId baseline. Không tự động tạo file mới trên Drive.",
                                LocalSnapshotMd5 = snapshotMd5,
                                StillHasUnpushedChanges = true
                            };
                        }
                    }

                    // Trường hợp A: Xác nhận thật sự không tồn tại file trên Drive và chưa từng có baseline -> Bootstrap Create
                    string? folderId = await transport.GetOrCreateBackupFolderIdAsync(cancellationToken).ConfigureAwait(false);
                    using var stream = new FileStream(uploadTmpPath, FileMode.Open, FileAccess.Read, FileShare.Read);
                    uploadedFile = await transport.CreateFileAsync(stream, folderId, cancellationToken).ConfigureAwait(false);
                }
                else
                {
                    var cloudInfo = lookup.File;
                    if (cloudInfo == null || string.IsNullOrWhiteSpace(cloudInfo.Id))
                    {
                        return new PushResult
                        {
                            Status = PushStatus.Failed,
                            Message = "Google Drive trả về Found nhưng thiếu thông tin File ID.",
                            LocalSnapshotMd5 = snapshotMd5,
                            StillHasUnpushedChanges = true
                        };
                    }

                    // Có file trên Drive -> bắt buộc có baseline hợp lệ để tránh ghi đè âm thầm (trừ khi người dùng xác nhận ghi đè)
                    if (!forceOverwriteConflict)
                    {
                        if (stateStatus != SyncStateReadStatus.Valid || existingState == null ||
                            string.IsNullOrWhiteSpace(existingState.LastCloudFileId) ||
                            string.IsNullOrWhiteSpace(existingState.LastCloudMd5))
                        {
                            return new PushResult
                            {
                                Status = PushStatus.UnknownBaseline,
                                Message = "Đã có bản sao lưu trên Google Drive nhưng máy hiện tại chưa có baseline đồng bộ đáng tin cậy. Vui lòng kiểm tra/Pull trước khi Push.",
                                CloudFileId = cloudInfo.Id,
                                CloudMd5 = cloudInfo.Md5Checksum,
                                LocalSnapshotMd5 = snapshotMd5,
                                StillHasUnpushedChanges = true
                            };
                        }

                        if (!string.IsNullOrWhiteSpace(existingState.LastDbPath) &&
                            !string.Equals(Path.GetFullPath(dbPath), Path.GetFullPath(existingState.LastDbPath), StringComparison.OrdinalIgnoreCase) &&
                            !string.Equals(cloudInfo.Md5Checksum, snapshotMd5, StringComparison.OrdinalIgnoreCase))
                        {
                            return new PushResult
                            {
                                Status = PushStatus.UnknownBaseline,
                                Message = "Baseline sync_state.json thuộc thư mục ứng dụng khác và dữ liệu trên Google Drive khác với máy này. Vui lòng kiểm tra/Tải về trước khi Đẩy lên.",
                                CloudFileId = cloudInfo.Id,
                                CloudMd5 = cloudInfo.Md5Checksum,
                                LocalSnapshotMd5 = snapshotMd5,
                                StillHasUnpushedChanges = true
                            };
                        }

                        if (!string.Equals(cloudInfo.Id, existingState.LastCloudFileId, StringComparison.OrdinalIgnoreCase))
                        {
                            return new PushResult
                            {
                                Status = PushStatus.Conflict,
                                Message = "Phát hiện xung đột: File ID trên Google Drive đã thay đổi so với baseline local.",
                                CloudFileId = cloudInfo.Id,
                                CloudMd5 = cloudInfo.Md5Checksum,
                                LocalSnapshotMd5 = snapshotMd5,
                                StillHasUnpushedChanges = true
                            };
                        }

                        if (!string.Equals(cloudInfo.Md5Checksum, existingState.LastCloudMd5, StringComparison.OrdinalIgnoreCase))
                        {
                            return new PushResult
                            {
                                Status = PushStatus.Conflict,
                                Message = "Phát hiện xung đột: Dữ liệu trên Google Drive đã bị thay đổi từ máy khác kể từ lần đồng bộ trước.",
                                CloudFileId = cloudInfo.Id,
                                CloudMd5 = cloudInfo.Md5Checksum,
                                LocalSnapshotMd5 = snapshotMd5,
                                StillHasUnpushedChanges = true
                            };
                        }
                    }

                    // Trường hợp D: MD5 preflight khớp baseline -> cập nhật (lưu ý: SDK UpdateMediaUpload chưa hỗ trợ gửi If-Match ETag)
                    using var stream = new FileStream(uploadTmpPath, FileMode.Open, FileAccess.Read, FileShare.Read);
                    var (updated, isPreconditionFailed) = await transport.UpdateFileAsync(
                        cloudInfo.Id,
                        stream,
                        cloudInfo.ETag,
                        cancellationToken).ConfigureAwait(false);

                    if (isPreconditionFailed)
                    {
                        return new PushResult
                        {
                            Status = PushStatus.Conflict,
                            Message = "Xung đột cập nhật đồng thời trên Google Drive (Precondition Failed / ETag không khớp).",
                            CloudFileId = cloudInfo.Id,
                            LocalSnapshotMd5 = snapshotMd5,
                            StillHasUnpushedChanges = true
                        };
                    }

                    uploadedFile = updated;
                }

                // === XÁC MINH ĐÚNG FILE VỪA UPLOAD BẰNG FILE ID ===
                if (uploadedFile == null || string.IsNullOrWhiteSpace(uploadedFile.Id))
                {
                    return new PushResult
                    {
                        Status = PushStatus.VerificationFailed,
                        Message = "Upload hoàn tất nhưng phản hồi từ Google Drive thiếu File ID.",
                        LocalSnapshotMd5 = snapshotMd5,
                        StillHasUnpushedChanges = true
                    };
                }

                if (string.IsNullOrWhiteSpace(uploadedFile.Md5Checksum))
                {
                    var verifiedById = await transport.GetFileByIdAsync(uploadedFile.Id, cancellationToken).ConfigureAwait(false);
                    if (verifiedById == null || !string.Equals(verifiedById.Id, uploadedFile.Id, StringComparison.Ordinal))
                    {
                        return new PushResult
                        {
                            Status = PushStatus.VerificationFailed,
                            Message = "Không thể xác minh file vừa upload theo File ID trên Google Drive.",
                            CloudFileId = uploadedFile.Id,
                            LocalSnapshotMd5 = snapshotMd5,
                            StillHasUnpushedChanges = true
                        };
                    }

                    uploadedFile.Md5Checksum = verifiedById.Md5Checksum;
                    uploadedFile.ModifiedTime ??= verifiedById.ModifiedTime;
                    uploadedFile.ETag ??= verifiedById.ETag;
                    uploadedFile.HeadRevisionId ??= verifiedById.HeadRevisionId;
                }

                if (string.IsNullOrWhiteSpace(uploadedFile.Md5Checksum) ||
                    !string.Equals(uploadedFile.Md5Checksum, snapshotMd5, StringComparison.OrdinalIgnoreCase))
                {
                    return new PushResult
                    {
                        Status = PushStatus.VerificationFailed,
                        Message = "Xác minh sau upload thất bại: MD5 trên Drive thiếu hoặc không khớp với snapshot đã gửi.",
                        CloudFileId = uploadedFile.Id,
                        CloudMd5 = uploadedFile.Md5Checksum,
                        LocalSnapshotMd5 = snapshotMd5,
                        StillHasUnpushedChanges = true
                    };
                }

                // === CẬP NHẬT SYNCSTATE & DIRTY STATE ===
                var cloudModified = uploadedFile.ModifiedTime ?? DateTime.Now;
                long versionAtSave = App.GetDataVersion();
                bool hasNewerLocalChanges = versionAtSave != snapshotVersion;

                var nextState = new SyncState
                {
                    LastCloudFileId = uploadedFile.Id,
                    LastCloudModifiedTime = cloudModified,
                    LastCloudMd5 = uploadedFile.Md5Checksum,
                    LastLocalDbMd5 = snapshotMd5,
                    HasUnpushedChanges = hasNewerLocalChanges,
                    LastSyncLocalTime = DateTime.Now,
                    LastDbPath = Path.GetFullPath(dbPath)
                };

                if (!TrySaveSyncState(nextState, syncStatePath))
                {
                    return new PushResult
                    {
                        Status = PushStatus.SyncStateSaveFailed,
                        Message = "Upload thành công nhưng không thể ghi sync_state.json. Giữ nguyên trạng thái Dirty.",
                        CloudFileId = uploadedFile.Id,
                        CloudMd5 = uploadedFile.Md5Checksum,
                        LocalSnapshotMd5 = snapshotMd5,
                        StillHasUnpushedChanges = true
                    };
                }

                InitialCloudModifiedTime = cloudModified;

                bool cleared = App.MarkSyncedIfVersionMatches(snapshotVersion);
                if (!cleared && !hasNewerLocalChanges)
                {
                    // Có thay đổi phát sinh đúng khoảnh khắc ghi SyncState -> cập nhật lại HasUnpushedChanges = true
                    nextState.HasUnpushedChanges = true;
                    TrySaveSyncState(nextState, syncStatePath);
                }

                return new PushResult
                {
                    Status = PushStatus.Success,
                    Message = cleared
                        ? "Đã đẩy dữ liệu lên Google Drive và đồng bộ trạng thái thành công."
                        : "Đã đẩy snapshot lên Google Drive; vẫn còn thay đổi cục bộ mới phát sinh trong lúc tải lên.",
                    CloudFileId = uploadedFile.Id,
                    CloudMd5 = uploadedFile.Md5Checksum,
                    LocalSnapshotMd5 = snapshotMd5,
                    StillHasUnpushedChanges = !cleared
                };
            }
            catch (OperationCanceledException)
            {
                return new PushResult
                {
                    Status = PushStatus.Cancelled,
                    Message = "Thao tác đẩy dữ liệu lên Google Drive đã bị hủy.",
                    StillHasUnpushedChanges = true
                };
            }
            catch (TimeoutException tex)
            {
                return new PushResult
                {
                    Status = PushStatus.TimedOut,
                    Message = $"Hết thời gian chờ khi đồng bộ Google Drive: {tex.Message}",
                    StillHasUnpushedChanges = true
                };
            }
            catch (Exception ex)
            {
                App.DebugLog($"PushDetailedAsync error: {ex.Message}");
                return new PushResult
                {
                    Status = PushStatus.Failed,
                    Message = $"Lỗi đẩy dữ liệu lên Google Drive: {ex.Message}",
                    StillHasUnpushedChanges = true
                };
            }
            finally
            {
                try
                {
                    if (File.Exists(uploadTmpPath))
                        File.Delete(uploadTmpPath);
                }
                catch { }
            }
        }

        internal interface IDrivePullTransport
        {
            bool IsConnected { get; }
            Task<CloudLookupResult> LookupCloudBackupAsync(CancellationToken cancellationToken);
            Task<bool> DownloadFileToStreamAsync(string fileId, Stream destination, CancellationToken cancellationToken);
        }

        private sealed class RealDrivePullTransport : IDrivePullTransport
        {
            private readonly GoogleDriveSyncService _owner;
            public RealDrivePullTransport(GoogleDriveSyncService owner) => _owner = owner;
            public bool IsConnected => _owner._driveService != null;

            public Task<CloudLookupResult> LookupCloudBackupAsync(CancellationToken cancellationToken)
                => _owner.LookupCloudBackupInternalAsync(cancellationToken);

            public async Task<bool> DownloadFileToStreamAsync(string fileId, Stream destination, CancellationToken cancellationToken)
            {
                if (_owner._driveService == null) return false;
                var getRequest = _owner._driveService.Files.Get(fileId);
                var progress = await getRequest.DownloadAsync(destination, cancellationToken).ConfigureAwait(false);
                if (progress.Status != Google.Apis.Download.DownloadStatus.Completed)
                {
                    if (progress.Exception is OperationCanceledException oce) throw oce;
                    if (progress.Exception != null) throw progress.Exception;
                    return false;
                }
                return true;
            }
        }

        internal sealed class PullFaultHooks
        {
            public Func<bool>? OnFailBackup { get; set; }
            public Func<PullJournalState, bool>? OnFailJournalWrite { get; set; }
            public Func<bool>? OnFailSwap { get; set; }
            public Func<bool>? OnFailSyncStateWrite { get; set; }
            public Action? OnCrashAfterSwapBeforeSyncState { get; set; }
            public Action? OnCrashAfterSyncStateBeforeCommitted { get; set; }
            public Action? OnAfterSyncStateBeforeResetDirty { get; set; }
            public Action? OnAfterResetDirtyBeforeCommitted { get; set; }
            public Action? OnCrashAfterJournalDeleteBeforeBackupCleanup { get; set; }
            public Action? OnCrashAfterBackupCleanupBeforeMarkerDelete { get; set; }
            public Func<bool>? OnFailMarkerDelete { get; set; }
            public Func<bool>? OnFailRollbackOnDirtyReset { get; set; }
        }

        private sealed class SimulatedPullCrashException : Exception
        {
            public SimulatedPullCrashException(string message) : base(message) { }
        }

        private static bool WriteJsonAtomicWithFlush<T>(string tempPath, string targetPath, T value)
        {
            try
            {
                string? dir = Path.GetDirectoryName(targetPath);
                if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
                    Directory.CreateDirectory(dir);

                string json = JsonSerializer.Serialize(value, new JsonSerializerOptions { WriteIndented = true });
                byte[] bytes = System.Text.Encoding.UTF8.GetBytes(json);

                using (var fs = new FileStream(tempPath, FileMode.Create, FileAccess.Write, FileShare.None))
                {
                    fs.Write(bytes, 0, bytes.Length);
                    fs.Flush(flushToDisk: true);
                }

                File.Move(tempPath, targetPath, overwrite: true);
                return true;
            }
            catch (Exception ex)
            {
                App.DebugLog($"WriteJsonAtomicWithFlush error ({targetPath}): {ex.Message}");
                return false;
            }
        }

        private static (string SyncTmp, string RollbackTmp, string Rollback, string RestoreTmp, string Wal, string Shm, string Journal, string JournalTmp, string StateRollbackTmp, string StateRollback, string CleanupMarker, string CleanupMarkerTmp)
            GetPullPaths(string dbPath, string syncStatePath)
        {
            return (
                SyncTmp: $"{dbPath}.sync_tmp",
                RollbackTmp: $"{dbPath}.rollback_tmp",
                Rollback: $"{dbPath}.rollback",
                RestoreTmp: $"{dbPath}.restore_tmp",
                Wal: $"{dbPath}-wal",
                Shm: $"{dbPath}-shm",
                Journal: $"{dbPath}.pull_journal.json",
                JournalTmp: $"{dbPath}.pull_journal.json.tmp",
                StateRollbackTmp: $"{syncStatePath}.rollback_tmp",
                StateRollback: $"{syncStatePath}.rollback",
                CleanupMarker: $"{dbPath}.pull_cleanup_marker.json",
                CleanupMarkerTmp: $"{dbPath}.pull_cleanup_marker.json.tmp"
            );
        }

        private static void ClearReadOnlyAttribute(string path)
        {
            if (string.IsNullOrWhiteSpace(path) || !File.Exists(path)) return;
            try
            {
                var attrs = File.GetAttributes(path);
                if ((attrs & FileAttributes.ReadOnly) != 0)
                {
                    File.SetAttributes(path, attrs & ~FileAttributes.ReadOnly);
                }
            }
            catch { }
        }

        private static void DeleteFileWithRetry(string path, int maxRetries = 6)
        {
            if (string.IsNullOrWhiteSpace(path) || !File.Exists(path)) return;

            for (int attempt = 0; attempt < maxRetries; attempt++)
            {
                try
                {
                    ClearReadOnlyAttribute(path);
                    File.Delete(path);
                    if (!File.Exists(path)) return;
                }
                catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException)
                {
                    if (attempt == maxRetries - 1) throw;
                    try { Microsoft.Data.Sqlite.SqliteConnection.ClearAllPools(); } catch { }
                    Thread.Sleep(150);
                }
            }
        }

        private static void MoveFileWithRetry(string sourcePath, string destPath, int maxRetries = 6)
        {
            for (int attempt = 0; attempt < maxRetries; attempt++)
            {
                try
                {
                    ClearReadOnlyAttribute(sourcePath);
                    ClearReadOnlyAttribute(destPath);
                    File.Move(sourcePath, destPath, overwrite: true);
                    return;
                }
                catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException)
                {
                    if (attempt == maxRetries - 1) throw;
                    try { Microsoft.Data.Sqlite.SqliteConnection.ClearAllPools(); } catch { }
                    Thread.Sleep(150);
                }
            }
        }

        private static bool DeleteSidecarFilesStrict(string walPath, string shmPath)
        {
            try
            {
                DeleteFileWithRetry(walPath);
                DeleteFileWithRetry(shmPath);
                return !File.Exists(walPath) && !File.Exists(shmPath);
            }
            catch (Exception ex)
            {
                App.DebugLog($"DeleteSidecarFilesStrict error: {ex.Message}");
                return false;
            }
        }

        private static void SafeDeleteFileIfExists(string path)
        {
            if (string.IsNullOrWhiteSpace(path)) return;

            try
            {
                if (File.Exists(path))
                {
                    ClearReadOnlyAttribute(path);
                    File.Delete(path);
                }
            }
            catch { }

            if (path.EndsWith("_tmp", StringComparison.OrdinalIgnoreCase) ||
                path.EndsWith(".tmp", StringComparison.OrdinalIgnoreCase) ||
                path.EndsWith(".rollback", StringComparison.OrdinalIgnoreCase))
            {
                try { if (File.Exists($"{path}-wal")) { ClearReadOnlyAttribute($"{path}-wal"); File.Delete($"{path}-wal"); } } catch { }
                try { if (File.Exists($"{path}-shm")) { ClearReadOnlyAttribute($"{path}-shm"); File.Delete($"{path}-shm"); } } catch { }
            }
        }

        /// <summary>
        /// Tải file CSDL từ Google Drive về máy local theo mô hình 2 pha an toàn:
        /// Pha 1 tải và xác minh .sync_tmp ngoài Exclusive Lock;
        /// Pha 2 tạo backup, ghi journal Prepared -> Swapped -> Committed và hỗ trợ rollback toàn vẹn.
        /// </summary>
        public async Task<bool> PullAsync()
        {
            var res = await PullDetailedAsync(CancellationToken.None).ConfigureAwait(false);
            return res.IsSuccess;
        }

        public Task<PullResult> PullDetailedAsync(CancellationToken cancellationToken = default)
        {
            return PullDetailedAsync(new RealDrivePullTransport(this), DB_PATH, SYNC_STATE_FILE, null, cancellationToken, sealRestartOnSuccess: false);
        }

        public Task<PullResult> PullAndSealForRestartAsync(CancellationToken cancellationToken = default)
        {
            return PullDetailedAsync(new RealDrivePullTransport(this), DB_PATH, SYNC_STATE_FILE, null, cancellationToken, sealRestartOnSuccess: true);
        }

        internal Task<PullResult> PullAndSealForRestartAsync(
            IDrivePullTransport transport,
            string dbPath,
            string syncStatePath,
            PullFaultHooks? faultHooks = null,
            CancellationToken cancellationToken = default)
        {
            return PullDetailedAsync(transport, dbPath, syncStatePath, faultHooks, cancellationToken, sealRestartOnSuccess: true);
        }

        private sealed class LocalFilePullTransport : IDrivePullTransport
        {
            private readonly string _sourceFilePath;
            public LocalFilePullTransport(string sourceFilePath) => _sourceFilePath = sourceFilePath;
            public bool IsConnected => !string.IsNullOrWhiteSpace(_sourceFilePath) && File.Exists(_sourceFilePath);

            public Task<CloudLookupResult> LookupCloudBackupAsync(CancellationToken cancellationToken)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (!IsConnected)
                {
                    return Task.FromResult(new CloudLookupResult
                    {
                        Status = CloudLookupStatus.ConfirmedNotFound,
                        ErrorMessage = "Không tìm thấy file sao lưu cục bộ."
                    });
                }

                string? md5 = ComputeFileMd5(_sourceFilePath);
                long size = new FileInfo(_sourceFilePath).Length;
                return Task.FromResult(new CloudLookupResult
                {
                    Status = CloudLookupStatus.Found,
                    File = new CloudFileInfo
                    {
                        Id = "local_restore",
                        Name = Path.GetFileName(_sourceFilePath),
                        Md5Checksum = md5,
                        Size = size
                    }
                });
            }

            public async Task<bool> DownloadFileToStreamAsync(string fileId, Stream destination, CancellationToken cancellationToken)
            {
                cancellationToken.ThrowIfCancellationRequested();
                if (!File.Exists(_sourceFilePath)) return false;
                await using var fs = new FileStream(_sourceFilePath, FileMode.Open, FileAccess.Read, FileShare.Read, 81920, useAsync: true);
                await fs.CopyToAsync(destination, cancellationToken).ConfigureAwait(false);
                return true;
            }
        }

        internal Task<PullResult> RestoreFromLocalFileAndSealForRestartAsync(
            string sourceFilePath,
            string? dbPathOverride = null,
            string? syncStatePathOverride = null,
            long? expectedDataVersion = null,
            PullFaultHooks? faultHooks = null,
            CancellationToken cancellationToken = default)
        {
            string dbPath = string.IsNullOrWhiteSpace(dbPathOverride) ? DB_PATH : dbPathOverride;
            string syncStatePath = string.IsNullOrWhiteSpace(syncStatePathOverride) ? SYNC_STATE_FILE : syncStatePathOverride;
            return PullDetailedAsync(
                new LocalFilePullTransport(sourceFilePath),
                dbPath,
                syncStatePath,
                faultHooks,
                cancellationToken,
                sealRestartOnSuccess: true,
                isLocalRestore: true,
                expectedDataVersion: expectedDataVersion);
        }

        internal async Task<PullResult> PullDetailedAsync(
            IDrivePullTransport transport,
            string dbPath,
            string syncStatePath,
            PullFaultHooks? faultHooks = null,
            CancellationToken cancellationToken = default,
            bool sealRestartOnSuccess = false,
            bool isLocalRestore = false,
            long? expectedDataVersion = null)
        {
            if (transport == null) throw new ArgumentNullException(nameof(transport));
            if (DbSyncCoordinator.IsFailClosed)
            {
                return new PullResult
                {
                    Status = PullStatus.RollbackFailed,
                    RequiresFailClosed = true,
                    RolledBack = false,
                    Message = $"Hệ thống đang ở trạng thái Fail-Closed ({DbSyncCoordinator.FailClosedReason ?? "Lỗi phục hồi đồng bộ"}). Không thể thực hiện Pull."
                };
            }
            if (!transport.IsConnected)
                return new PullResult { Status = PullStatus.SkippedNotConnected, Message = "Chưa kết nối Google Drive." };

            SyncOperationLease? opLease = null;
            var paths = GetPullPaths(dbPath, syncStatePath);

            try
            {
                opLease = await SyncOperationMutex.AcquireAsync(TimeSpan.FromSeconds(15), cancellationToken).ConfigureAwait(false);

                // === PHA 1: DOWNLOAD & XÁC MINH NGOÀI EXCLUSIVE LOCK ===
                var lookup = await transport.LookupCloudBackupAsync(cancellationToken).ConfigureAwait(false);
                if (lookup.Status == CloudLookupStatus.RequestFailed)
                {
                    return new PullResult
                    {
                        Status = PullStatus.Failed,
                        Message = $"Không thể kiểm tra file sao lưu trên Google Drive: {lookup.ErrorMessage ?? "Lỗi truy vấn API"}."
                    };
                }

                if (lookup.Status != CloudLookupStatus.Found || lookup.File == null || string.IsNullOrWhiteSpace(lookup.File.Id))
                {
                    return new PullResult
                    {
                        Status = PullStatus.RemoteNotFound,
                        Message = "Không tìm thấy bản sao lưu hợp lệ trên Google Drive."
                    };
                }

                var cloudInfo = lookup.File;
                long pullStartVersion = App.GetDataVersion();
                if (expectedDataVersion.HasValue && pullStartVersion != expectedDataVersion.Value)
                {
                    return new PullResult
                    {
                        Status = PullStatus.LocalChangedDuringDownload,
                        RolledBack = false,
                        Message = "Dữ liệu cục bộ đã thay đổi sau khi tạo bản sao lưu trước phục hồi."
                    };
                }

                SafeDeleteFileIfExists(paths.SyncTmp);
                bool downloaded;
                try
                {
                    using var stream = new FileStream(paths.SyncTmp, FileMode.Create, FileAccess.Write, FileShare.None);
                    downloaded = await transport.DownloadFileToStreamAsync(cloudInfo.Id, stream, cancellationToken).ConfigureAwait(false);
                    if (downloaded)
                    {
                        stream.Flush(flushToDisk: true);
                    }
                }
                catch (OperationCanceledException)
                {
                    SafeDeleteFileIfExists(paths.SyncTmp);
                    throw;
                }
                catch (Exception ex)
                {
                    SafeDeleteFileIfExists(paths.SyncTmp);
                    return new PullResult
                    {
                        Status = PullStatus.DownloadFailed,
                        Message = $"Lỗi tải dữ liệu từ Google Drive: {ex.Message}"
                    };
                }

                if (!downloaded || !File.Exists(paths.SyncTmp))
                {
                    SafeDeleteFileIfExists(paths.SyncTmp);
                    return new PullResult
                    {
                        Status = PullStatus.DownloadFailed,
                        Message = "Quá trình tải file từ Google Drive không hoàn tất."
                    };
                }

                var downloadedInfo = new FileInfo(paths.SyncTmp);
                if (downloadedInfo.Length < 100)
                {
                    SafeDeleteFileIfExists(paths.SyncTmp);
                    return new PullResult
                    {
                        Status = PullStatus.VerificationFailed,
                        Message = "File tải về rỗng hoặc kích thước không hợp lệ."
                    };
                }

                if (cloudInfo.Size.HasValue && cloudInfo.Size.Value > 0 && downloadedInfo.Length != cloudInfo.Size.Value)
                {
                    SafeDeleteFileIfExists(paths.SyncTmp);
                    return new PullResult
                    {
                        Status = PullStatus.VerificationFailed,
                        Message = $"Kích thước file tải về ({downloadedInfo.Length} bytes) không khớp với Drive ({cloudInfo.Size.Value} bytes)."
                    };
                }

                if (!VerifySqliteSnapshotFile(paths.SyncTmp))
                {
                    SafeDeleteFileIfExists(paths.SyncTmp);
                    return new PullResult
                    {
                        Status = PullStatus.VerificationFailed,
                        Message = "File tải về không phải database SQLite hợp lệ hoặc quick_check thất bại."
                    };
                }

                string? newDbMd5 = ComputeFileMd5(paths.SyncTmp);
                if (string.IsNullOrWhiteSpace(newDbMd5))
                {
                    SafeDeleteFileIfExists(paths.SyncTmp);
                    return new PullResult
                    {
                        Status = PullStatus.VerificationFailed,
                        Message = "Không thể tính MD5 cho file tải về."
                    };
                }

                if (!string.IsNullOrWhiteSpace(cloudInfo.Md5Checksum) &&
                    !string.Equals(newDbMd5, cloudInfo.Md5Checksum, StringComparison.OrdinalIgnoreCase))
                {
                    SafeDeleteFileIfExists(paths.SyncTmp);
                    return new PullResult
                    {
                        Status = PullStatus.VerificationFailed,
                        Message = $"MD5 file tải về ({newDbMd5}) không khớp với Google Drive ({cloudInfo.Md5Checksum})."
                    };
                }

                // === PHA 2: BACKUP, JOURNAL & THAY THẾ DATABASE TRONG EXCLUSIVE LOCK ===
                await using var exclLease = await DbSyncCoordinator
                    .AcquireSyncLockAsync(TimeSpan.FromSeconds(15), CancellationToken.None)
                    .ConfigureAwait(false);

                // BẮT BUỘC: Kiểm tra DataVersion ngay sau khi lấy Exclusive Lock, trước mọi thao tác checkpoint/backup/journal
                if (App.GetDataVersion() != pullStartVersion)
                {
                    SafeDeleteFileIfExists(paths.SyncTmp);
                    return new PullResult
                    {
                        Status = PullStatus.LocalChangedDuringDownload,
                        Message = "Phát hiện dữ liệu cục bộ vừa thay đổi trong lúc tải từ Google Drive. Đã hủy Pull để bảo toàn dữ liệu mới."
                    };
                }

                bool oldDbExisted = File.Exists(dbPath);
                string? oldDbMd5 = null;

                if (oldDbExisted)
                {
                    if (!CheckpointDatabaseStrict(dbPath))
                    {
                        SafeDeleteFileIfExists(paths.SyncTmp);
                        return new PullResult
                        {
                            Status = PullStatus.CheckpointFailed,
                            Message = "Không thể checkpoint SQLite WAL của database hiện tại. Hủy Pull để bảo toàn dữ liệu."
                        };
                    }

                    Microsoft.Data.Sqlite.SqliteConnection.ClearAllPools();

                    if (faultHooks?.OnFailBackup?.Invoke() == true ||
                        !CopyAndFlushToDisk(dbPath, paths.RollbackTmp) ||
                        !VerifySqliteSnapshotFile(paths.RollbackTmp))
                    {
                        SafeDeleteFileIfExists(paths.RollbackTmp);
                        SafeDeleteFileIfExists(paths.SyncTmp);
                        return new PullResult
                        {
                            Status = PullStatus.BackupFailed,
                            Message = "Không thể tạo hoặc xác minh bản sao lưu rollback của database hiện tại."
                        };
                    }

                    oldDbMd5 = ComputeFileMd5(paths.RollbackTmp);
                    if (string.IsNullOrWhiteSpace(oldDbMd5))
                    {
                        SafeDeleteFileIfExists(paths.RollbackTmp);
                        SafeDeleteFileIfExists(paths.SyncTmp);
                        return new PullResult
                        {
                            Status = PullStatus.BackupFailed,
                            Message = "Không thể tính MD5 cho bản sao lưu rollback."
                        };
                    }

                    File.Move(paths.RollbackTmp, paths.Rollback, overwrite: true);
                }

                bool oldSyncStateExisted = File.Exists(syncStatePath);
                string? oldSyncStateBackupMd5 = null;
                if (oldSyncStateExisted)
                {
                    if (!CopyAndFlushToDisk(syncStatePath, paths.StateRollbackTmp))
                    {
                        SafeDeleteFileIfExists(paths.StateRollbackTmp);
                        SafeDeleteFileIfExists(paths.Rollback);
                        SafeDeleteFileIfExists(paths.SyncTmp);
                        return new PullResult
                        {
                            Status = PullStatus.BackupFailed,
                            Message = "Không thể tạo bản sao lưu cho sync_state.json hiện tại."
                        };
                    }
                    oldSyncStateBackupMd5 = ComputeFileMd5(paths.StateRollbackTmp);
                    if (string.IsNullOrWhiteSpace(oldSyncStateBackupMd5))
                    {
                        SafeDeleteFileIfExists(paths.StateRollbackTmp);
                        SafeDeleteFileIfExists(paths.Rollback);
                        SafeDeleteFileIfExists(paths.SyncTmp);
                        return new PullResult
                        {
                            Status = PullStatus.BackupFailed,
                            Message = "Không thể tính MD5 cho bản sao lưu sync_state.json."
                        };
                    }
                    File.Move(paths.StateRollbackTmp, paths.StateRollback, overwrite: true);
                }

                // Ghi Journal Prepared bền vững trước khi đụng vào DB chính / WAL / SHM
                var journal = new PullJournal
                {
                    FormatVersion = 1,
                    State = PullJournalState.Prepared,
                    IsLocalRestore = isLocalRestore,
                    CloudFileId = isLocalRestore ? "local_restore" : cloudInfo.Id,
                    CloudMd5 = cloudInfo.Md5Checksum ?? newDbMd5,
                    CloudModifiedTime = cloudInfo.ModifiedTime,
                    OldDbMd5 = oldDbMd5,
                    NewDbMd5 = newDbMd5,
                    OldDbExisted = oldDbExisted,
                    OldSyncStateExisted = oldSyncStateExisted,
                    OldSyncStateBackupMd5 = oldSyncStateBackupMd5,
                    TimestampUtc = DateTime.UtcNow
                };

                if (faultHooks?.OnFailJournalWrite?.Invoke(PullJournalState.Prepared) == true ||
                    !WriteJsonAtomicWithFlush(paths.JournalTmp, paths.Journal, journal))
                {
                    SafeDeleteFileIfExists(paths.JournalTmp);
                    SafeDeleteFileIfExists(paths.Rollback);
                    SafeDeleteFileIfExists(paths.StateRollback);
                    SafeDeleteFileIfExists(paths.SyncTmp);
                    return new PullResult
                    {
                        Status = PullStatus.JournalFailed,
                        Message = "Không thể ghi journal Prepared bền vững. Đã hủy Pull trước khi thay thế database."
                    };
                }

                // Từ điểm này mọi lỗi phải thực hiện Rollback đầy đủ cả DB lẫn SyncState
                bool wasDirtyBeforeReset = App.IsDataDirty;
                bool dirtyWasResetInMemory = false;
                try
                {
                    Microsoft.Data.Sqlite.SqliteConnection.ClearAllPools();
                    if (!DeleteSidecarFilesStrict(paths.Wal, paths.Shm))
                    {
                        throw new IOException("Không thể xóa file WAL/SHM cũ sau khi checkpoint.");
                    }

                    if (faultHooks?.OnFailSwap?.Invoke() == true)
                    {
                        throw new IOException("Giả lập lỗi khi thay thế file database.");
                    }

                    File.Move(paths.SyncTmp, dbPath, overwrite: true);

                    journal.State = PullJournalState.Swapped;
                    journal.TimestampUtc = DateTime.UtcNow;
                    if (faultHooks?.OnFailJournalWrite?.Invoke(PullJournalState.Swapped) == true ||
                        !WriteJsonAtomicWithFlush(paths.JournalTmp, paths.Journal, journal))
                    {
                        throw new IOException("Không thể ghi journal trạng thái Swapped.");
                    }

                    faultHooks?.OnCrashAfterSwapBeforeSyncState?.Invoke();

                    // Xác minh database mới tại vị trí chính
                    if (!VerifySqliteSnapshotFile(dbPath) ||
                        !string.Equals(ComputeFileMd5(dbPath), newDbMd5, StringComparison.OrdinalIgnoreCase))
                    {
                        throw new InvalidDataException("Database mới tại vị trí chính không đạt kiểm tra toàn vẹn hoặc sai MD5.");
                    }

                    // Ghi SyncState mới
                    bool finalSyncStateExisted;
                    string? nextStateMd5 = null;
                    string? markerCloudFileId = cloudInfo.Id;
                    string? markerCloudMd5 = cloudInfo.Md5Checksum ?? newDbMd5;

                    if (isLocalRestore)
                    {
                        markerCloudFileId = journal.CloudFileId;
                        markerCloudMd5 = journal.CloudMd5;

                        if (oldSyncStateExisted &&
                            TryReadSyncState(syncStatePath, out var existingState, out _, out _) == SyncStateReadStatus.Valid &&
                            existingState != null)
                        {
                            var restoredState = new SyncState
                            {
                                LastCloudFileId = existingState.LastCloudFileId,
                                LastCloudModifiedTime = existingState.LastCloudModifiedTime,
                                LastCloudMd5 = existingState.LastCloudMd5,
                                LastLocalDbMd5 = existingState.LastLocalDbMd5,
                                HasUnpushedChanges = true,
                                LastSyncLocalTime = existingState.LastSyncLocalTime
                            };

                            if (faultHooks?.OnFailSyncStateWrite?.Invoke() == true ||
                                !TrySaveSyncState(restoredState, syncStatePath))
                            {
                                throw new IOException("Không thể cập nhật sync_state.json sau khi phục hồi cục bộ.");
                            }

                            faultHooks?.OnCrashAfterSyncStateBeforeCommitted?.Invoke();

                            nextStateMd5 = ComputeFileMd5(syncStatePath);
                            if (string.IsNullOrWhiteSpace(nextStateMd5))
                            {
                                throw new IOException("Không thể tính MD5 của sync_state.json sau khi phục hồi cục bộ.");
                            }
                            finalSyncStateExisted = true;
                        }
                        else
                        {
                            faultHooks?.OnCrashAfterSyncStateBeforeCommitted?.Invoke();
                            finalSyncStateExisted = false;
                        }
                    }
                    else
                    {
                        var nextState = new SyncState
                        {
                            LastCloudFileId = cloudInfo.Id,
                            LastCloudModifiedTime = cloudInfo.ModifiedTime,
                            LastCloudMd5 = cloudInfo.Md5Checksum ?? newDbMd5,
                            LastLocalDbMd5 = newDbMd5,
                            HasUnpushedChanges = false,
                            LastSyncLocalTime = DateTime.Now,
                            LastDbPath = Path.GetFullPath(dbPath)
                        };

                        if (faultHooks?.OnFailSyncStateWrite?.Invoke() == true ||
                            !TrySaveSyncState(nextState, syncStatePath))
                        {
                            throw new IOException("Không thể ghi sync_state.json mới sau khi thay database.");
                        }

                        faultHooks?.OnCrashAfterSyncStateBeforeCommitted?.Invoke();

                        // Xác minh SyncState mới đã lưu bền vững trước khi reset Dirty State
                        nextStateMd5 = ComputeFileMd5(syncStatePath);
                        if (string.IsNullOrWhiteSpace(nextStateMd5))
                        {
                            throw new IOException("Không thể tính MD5 của sync_state.json mới sau khi lưu.");
                        }
                        finalSyncStateExisted = true;
                        markerCloudMd5 = nextState.LastCloudMd5;
                    }

                    // BẮT BUỘC: Chỉ chuyển Journal sang Committed SAU KHI ResetDirtyStateAfterPull thành công.
                    // Trong lúc ResetDirtyStateAfterPull chạy, Journal trên đĩa vẫn đang ở trạng thái Swapped.
                    faultHooks?.OnAfterSyncStateBeforeResetDirty?.Invoke();

                    wasDirtyBeforeReset = App.IsDataDirty;
                    if (!App.ResetDirtyStateAfterPull(pullStartVersion))
                    {
                        App.DebugLog("PullDetailedAsync: ResetDirtyStateAfterPull trả về false. Thực hiện rollback ngay trong Exclusive Lock để không dùng DB Swapped chưa hoàn tất.");
                        bool failSimulated = faultHooks?.OnFailRollbackOnDirtyReset?.Invoke() == true;
                        string rbErr = string.Empty;
                        bool rollbackOk = !failSimulated &&
                                          ExecutePullRollbackFromJournal(journal, dbPath, syncStatePath, out rbErr);
                        if (!rollbackOk)
                        {
                            string errDetail = failSimulated ? "Giả lập lỗi rollback khi ResetDirtyStateAfterPull thất bại." : rbErr;
                            string failClosedReason = $"ResetDirtyStateAfterPull thất bại và rollback cũng thất bại: {errDetail}";
                            App.DebugLog($"PullDetailedAsync FAIL-CLOSED: {failClosedReason}. Giữ nguyên toàn bộ file cứu hộ.");
                            DbSyncCoordinator.EnterFailClosed(failClosedReason);
                            return new PullResult
                            {
                                Status = PullStatus.RollbackFailed,
                                RequiresFailClosed = true,
                                RolledBack = false,
                                Message = "Không thể xác nhận Dirty State sau Pull và quá trình rollback cũng thất bại. Đã kích hoạt Fail-Closed và giữ nguyên toàn bộ file cứu hộ."
                            };
                        }

                        if (wasDirtyBeforeReset || !App.IsDataDirty)
                        {
                            App.MarkDataDirty();
                        }

                        return new PullResult
                        {
                            Status = PullStatus.LocalChangedDuringDownload,
                            RolledBack = true,
                            Message = "Dữ liệu cục bộ đã thay đổi trong quá trình Pull (ResetDirtyStateAfterPull = false). Đã rollback nguyên vẹn về database và SyncState trước đó trong Exclusive Lock."
                        };
                    }

                    if (isLocalRestore)
                    {
                        App.MarkDataDirty();
                    }

                    dirtyWasResetInMemory = true;
                    faultHooks?.OnAfterResetDirtyBeforeCommitted?.Invoke();

                    // Đánh dấu giao dịch Pull đã hoàn tất (Committed) với DirtyStateResetConfirmed = true
                    journal.State = PullJournalState.Committed;
                    journal.DirtyStateResetConfirmed = true;
                    journal.TimestampUtc = DateTime.UtcNow;
                    if (faultHooks?.OnFailJournalWrite?.Invoke(PullJournalState.Committed) == true ||
                        !WriteJsonAtomicWithFlush(paths.JournalTmp, paths.Journal, journal))
                    {
                        throw new IOException("Không thể ghi journal trạng thái Committed.");
                    }

                    if (!isLocalRestore)
                    {
                        InitialCloudModifiedTime = cloudInfo.ModifiedTime;
                    }

                    var committedMarker = new PullCleanupMarker
                    {
                        FormatVersion = 1,
                        Outcome = PullCleanupOutcome.Committed,
                        IsLocalRestore = isLocalRestore,
                        FinalDbExisted = true,
                        FinalDbMd5 = newDbMd5,
                        FinalSyncStateExisted = finalSyncStateExisted,
                        FinalSyncStateMd5 = nextStateMd5,
                        CloudFileId = markerCloudFileId,
                        CloudMd5 = markerCloudMd5,
                        TimestampUtc = DateTime.UtcNow
                    };

                    if (!FinalizePullCleanupWithMarker(dbPath, syncStatePath, committedMarker, faultHooks, out string cleanupErr))
                    {
                        App.DebugLog($"PullDetailedAsync: FinalizePullCleanupWithMarker warning: {cleanupErr}");
                    }

                    bool restartSealed = false;
                    if (sealRestartOnSuccess)
                    {
                        restartSealed = opLease != null && opLease.TrySealForRestart();
                    }

                    return new PullResult
                    {
                        Status = PullStatus.Success,
                        RestartGateSealed = restartSealed,
                        Message = "Đã tải và cài đặt cơ sở dữ liệu mới từ Google Drive thành công.",
                        CloudFileId = markerCloudFileId,
                        CloudMd5 = markerCloudMd5,
                        NewLocalDbMd5 = newDbMd5
                    };
                }
                catch (SimulatedPullCrashException)
                {
                    // Dùng riêng cho test mô phỏng app bị tắt ngang trước khi rollback/recovery
                    throw;
                }
                catch (Exception swapEx)
                {
                    App.DebugLog($"Pull Phase 2 failure ({swapEx.Message}). Executing atomic rollback...");
                    bool rollbackOk = ExecutePullRollbackFromJournal(journal, dbPath, syncStatePath, out string rbMsg);
                    if (dirtyWasResetInMemory && wasDirtyBeforeReset)
                    {
                        App.MarkDataDirty();
                    }
                    if (!rollbackOk)
                    {
                        string failClosedReason = $"Thay thế database thất bại ({swapEx.Message}) và rollback cũng thất bại: {rbMsg}";
                        DbSyncCoordinator.EnterFailClosed(failClosedReason);
                        return new PullResult
                        {
                            Status = PullStatus.RollbackFailed,
                            RequiresFailClosed = true,
                            RolledBack = false,
                            Message = failClosedReason
                        };
                    }

                    return new PullResult
                    {
                        Status = swapEx is IOException && swapEx.Message.Contains("sync_state.json")
                            ? PullStatus.SyncStateSaveFailed
                            : PullStatus.SwapFailed,
                        RolledBack = true,
                        Message = $"Thay thế database không thành công ({swapEx.Message}). Đã khôi phục nguyên vẹn database và trạng thái trước đó."
                    };
                }
            }
            catch (SimulatedPullCrashException)
            {
                throw;
            }
            catch (OperationCanceledException)
            {
                SafeDeleteFileIfExists(paths.SyncTmp);
                return new PullResult
                {
                    Status = PullStatus.Cancelled,
                    Message = "Thao tác tải dữ liệu từ Google Drive đã bị hủy."
                };
            }
            catch (TimeoutException tex)
            {
                return new PullResult
                {
                    Status = PullStatus.TimedOut,
                    Message = $"Hết thời gian chờ khóa đồng bộ khi Pull: {tex.Message}"
                };
            }
            catch (Exception ex)
            {
                App.DebugLog($"PullDetailedAsync error: {ex.Message}");
                return new PullResult
                {
                    Status = PullStatus.Failed,
                    Message = $"Lỗi tải dữ liệu từ Google Drive: {ex.Message}"
                };
            }
            finally
            {
                if (opLease != null)
                {
                    await opLease.DisposeAsync().ConfigureAwait(false);
                }
            }
        }

        private static bool ExecutePullRollbackFromJournal(
            PullJournal journal,
            string dbPath,
            string syncStatePath,
            out string errorMessage)
        {
            errorMessage = string.Empty;
            var paths = GetPullPaths(dbPath, syncStatePath);

            try
            {
                Microsoft.Data.Sqlite.SqliteConnection.ClearAllPools();

                // 1. Khôi phục hoặc dọn database chính
                if (journal.OldDbExisted)
                {
                    // Nếu mới ở trạng thái Prepared (chưa đụng vào DB chính) và DB chính đã nguyên vẹn khớp MD5 cũ -> giữ nguyên, không cần ghi đè
                    bool preparedDbAlreadyIntact =
                        journal.State == PullJournalState.Prepared &&
                        File.Exists(dbPath) &&
                        !string.IsNullOrWhiteSpace(journal.OldDbMd5) &&
                        VerifySqliteSnapshotFile(dbPath) &&
                        string.Equals(ComputeFileMd5(dbPath), journal.OldDbMd5, StringComparison.OrdinalIgnoreCase);

                    if (!preparedDbAlreadyIntact)
                    {
                        if (!File.Exists(paths.Rollback) ||
                            !VerifySqliteSnapshotFile(paths.Rollback) ||
                            string.IsNullOrWhiteSpace(journal.OldDbMd5) ||
                            !string.Equals(ComputeFileMd5(paths.Rollback), journal.OldDbMd5, StringComparison.OrdinalIgnoreCase))
                        {
                            errorMessage = "Bản backup database (.rollback) không tồn tại, bị hỏng hoặc sai MD5.";
                            return false;
                        }

                        if (!CopyAndFlushToDisk(paths.Rollback, paths.RestoreTmp) ||
                            !VerifySqliteSnapshotFile(paths.RestoreTmp) ||
                            !string.Equals(ComputeFileMd5(paths.RestoreTmp), journal.OldDbMd5, StringComparison.OrdinalIgnoreCase))
                        {
                            errorMessage = "Không thể tạo/xác minh file tạm phục hồi (.restore_tmp).";
                            return false;
                        }

                        if (!DeleteSidecarFilesStrict(paths.Wal, paths.Shm))
                        {
                            errorMessage = "Không thể xóa WAL/SHM trước khi khôi phục database cũ.";
                            return false;
                        }

                        MoveFileWithRetry(paths.RestoreTmp, dbPath);

                        if (!VerifySqliteSnapshotFile(dbPath) ||
                            !string.Equals(ComputeFileMd5(dbPath), journal.OldDbMd5, StringComparison.OrdinalIgnoreCase))
                        {
                            errorMessage = "Database sau khi khôi phục không đạt kiểm tra toàn vẹn.";
                            return false;
                        }
                    }
                }
                else
                {
                    if (!DeleteSidecarFilesStrict(paths.Wal, paths.Shm))
                    {
                        errorMessage = "Không thể xóa WAL/SHM khi khôi phục trạng thái chưa có DB.";
                        return false;
                    }
                    DeleteFileWithRetry(dbPath);
                }

                // 2. Khôi phục hoặc xóa SyncState tương ứng
                if (journal.OldSyncStateExisted)
                {
                    bool preparedStateAlreadyIntact =
                        journal.State == PullJournalState.Prepared &&
                        File.Exists(syncStatePath) &&
                        !string.IsNullOrWhiteSpace(journal.OldSyncStateBackupMd5) &&
                        string.Equals(ComputeFileMd5(syncStatePath), journal.OldSyncStateBackupMd5, StringComparison.OrdinalIgnoreCase);

                    if (!preparedStateAlreadyIntact)
                    {
                        if (!File.Exists(paths.StateRollback) ||
                            string.IsNullOrWhiteSpace(journal.OldSyncStateBackupMd5) ||
                            !string.Equals(ComputeFileMd5(paths.StateRollback), journal.OldSyncStateBackupMd5, StringComparison.OrdinalIgnoreCase))
                        {
                            errorMessage = "Bản backup sync_state.json (.rollback) bị thiếu hoặc sai MD5.";
                            return false;
                        }

                        string stateRestoreTmp = $"{syncStatePath}.restore_tmp";
                        if (!CopyAndFlushToDisk(paths.StateRollback, stateRestoreTmp) ||
                            !string.Equals(ComputeFileMd5(stateRestoreTmp), journal.OldSyncStateBackupMd5, StringComparison.OrdinalIgnoreCase))
                        {
                            errorMessage = "Không thể tạo file tạm phục hồi sync_state.json.";
                            return false;
                        }

                        MoveFileWithRetry(stateRestoreTmp, syncStatePath);

                        if (!File.Exists(syncStatePath) ||
                            !string.Equals(ComputeFileMd5(syncStatePath), journal.OldSyncStateBackupMd5, StringComparison.OrdinalIgnoreCase))
                        {
                            errorMessage = "sync_state.json sau khi khôi phục không khớp MD5 backup.";
                            return false;
                        }
                    }
                }
                else
                {
                    // Trước Pull chưa có SyncState -> xóa SyncState mới nếu đã lỡ tạo và xác nhận không còn tồn tại
                    DeleteFileWithRetry(syncStatePath);
                    SafeDeleteFileIfExists($"{syncStatePath}.tmp");
                    if (File.Exists(syncStatePath))
                    {
                        errorMessage = "Không thể xóa sync_state.json mới trong quá trình rollback.";
                        return false;
                    }
                }

                // 3. BẮT BUỘC: Chỉ tạo completion marker sau khi cả DB lẫn SyncState tại vị trí chính đã được xác minh;
                //    marker phải tồn tại bền vững trước khi xóa journal; và chỉ dọn backup sau khi journal đã bị xóa.
                string? finalStateMd5 = journal.OldSyncStateExisted ? ComputeFileMd5(syncStatePath) : null;
                var rollbackMarker = new PullCleanupMarker
                {
                    FormatVersion = 1,
                    Outcome = PullCleanupOutcome.RolledBack,
                    FinalDbExisted = journal.OldDbExisted,
                    FinalDbMd5 = journal.OldDbExisted ? journal.OldDbMd5 : null,
                    FinalSyncStateExisted = journal.OldSyncStateExisted,
                    FinalSyncStateMd5 = finalStateMd5,
                    TimestampUtc = DateTime.UtcNow
                };

                if (!FinalizePullCleanupWithMarker(dbPath, syncStatePath, rollbackMarker, null, out string cleanupErr))
                {
                    errorMessage = cleanupErr;
                    return false;
                }
                return true;
            }
            catch (Exception ex)
            {
                errorMessage = ex.Message;
                App.DebugLog($"ExecutePullRollbackFromJournal error: {ex.Message}");
                return false;
            }
        }

        /// <summary>
        /// Khôi phục giao dịch Pull bị gián đoạn khi khởi động ứng dụng.
        /// BẮT BUỘC chạy trước khi mở AppDbContext hoặc chạy migration.
        /// Có tính idempotent; nếu journal/backup hỏng sẽ fail-safe (CanStartApplication = false) và giữ nguyên file cứu hộ.
        /// </summary>
        private static bool IsValidHexMd5(string? value)
        {
            if (string.IsNullOrEmpty(value) || value.Length != 32) return false;
            foreach (char c in value)
            {
                bool isHex = (c >= '0' && c <= '9') || (c >= 'a' && c <= 'f') || (c >= 'A' && c <= 'F');
                if (!isHex) return false;
            }
            return true;
        }

        internal static bool TryParseAndValidatePullJournal(string json, out PullJournal? journal, out string error)
        {
            journal = null;
            error = string.Empty;

            try
            {
                using var doc = JsonDocument.Parse(json);
                var root = doc.RootElement;
                if (root.ValueKind != JsonValueKind.Object)
                {
                    error = "Root JSON không phải Object.";
                    return false;
                }

                if (!root.TryGetProperty(nameof(PullJournal.FormatVersion), out var fmtEl) ||
                    fmtEl.ValueKind != JsonValueKind.Number || !fmtEl.TryGetInt32(out int fmtVer) || fmtVer != 1)
                {
                    error = "Thiếu hoặc sai FormatVersion (yêu cầu version = 1).";
                    return false;
                }

                if (!root.TryGetProperty(nameof(PullJournal.State), out var stateEl))
                {
                    error = "Thiếu trường State.";
                    return false;
                }

                PullJournalState parsedState;
                if (stateEl.ValueKind == JsonValueKind.Number && stateEl.TryGetInt32(out int stateInt))
                {
                    parsedState = (PullJournalState)stateInt;
                }
                else if (stateEl.ValueKind == JsonValueKind.String &&
                         Enum.TryParse<PullJournalState>(stateEl.GetString(), ignoreCase: false, out var stateEnum))
                {
                    parsedState = stateEnum;
                }
                else
                {
                    error = "Kiểu dữ liệu State không hợp lệ.";
                    return false;
                }

                if (!Enum.IsDefined(typeof(PullJournalState), parsedState))
                {
                    error = $"Giá trị enum State ({parsedState}) không hợp lệ.";
                    return false;
                }

                if (!root.TryGetProperty(nameof(PullJournal.CloudFileId), out var cfIdEl) ||
                    cfIdEl.ValueKind != JsonValueKind.String || string.IsNullOrWhiteSpace(cfIdEl.GetString()))
                {
                    error = "Thiếu hoặc sai kiểu CloudFileId.";
                    return false;
                }

                if (!root.TryGetProperty(nameof(PullJournal.CloudMd5), out var cMd5El) ||
                    cMd5El.ValueKind != JsonValueKind.String || !IsValidHexMd5(cMd5El.GetString()))
                {
                    error = "Thiếu hoặc sai định dạng MD5 cho CloudMd5.";
                    return false;
                }

                if (!root.TryGetProperty(nameof(PullJournal.NewDbMd5), out var nMd5El) ||
                    nMd5El.ValueKind != JsonValueKind.String || !IsValidHexMd5(nMd5El.GetString()))
                {
                    error = "Thiếu hoặc sai định dạng MD5 cho NewDbMd5.";
                    return false;
                }

                if (!root.TryGetProperty(nameof(PullJournal.OldDbExisted), out var oldDbEl) ||
                    (oldDbEl.ValueKind != JsonValueKind.True && oldDbEl.ValueKind != JsonValueKind.False))
                {
                    error = "Thiếu hoặc sai kiểu boolean cho OldDbExisted.";
                    return false;
                }
                bool oldDbExisted = oldDbEl.GetBoolean();

                if (!root.TryGetProperty(nameof(PullJournal.OldSyncStateExisted), out var oldStEl) ||
                    (oldStEl.ValueKind != JsonValueKind.True && oldStEl.ValueKind != JsonValueKind.False))
                {
                    error = "Thiếu hoặc sai kiểu boolean cho OldSyncStateExisted.";
                    return false;
                }
                bool oldSyncStateExisted = oldStEl.GetBoolean();

                if (!root.TryGetProperty(nameof(PullJournal.TimestampUtc), out var tsEl) ||
                    tsEl.ValueKind != JsonValueKind.String || !tsEl.TryGetDateTime(out DateTime tsUtc))
                {
                    error = "Thiếu hoặc sai kiểu DateTime cho TimestampUtc.";
                    return false;
                }

                string? oldDbMd5 = null;
                if (root.TryGetProperty(nameof(PullJournal.OldDbMd5), out var oldDbMd5El) && oldDbMd5El.ValueKind != JsonValueKind.Null)
                {
                    if (oldDbMd5El.ValueKind != JsonValueKind.String)
                    {
                        error = "Sai kiểu dữ liệu OldDbMd5.";
                        return false;
                    }
                    oldDbMd5 = oldDbMd5El.GetString();
                }
                if (oldDbExisted && !IsValidHexMd5(oldDbMd5))
                {
                    error = "OldDbExisted = true nhưng OldDbMd5 thiếu hoặc sai định dạng 32 hex.";
                    return false;
                }

                string? oldStMd5 = null;
                if (root.TryGetProperty(nameof(PullJournal.OldSyncStateBackupMd5), out var oldStMd5El) && oldStMd5El.ValueKind != JsonValueKind.Null)
                {
                    if (oldStMd5El.ValueKind != JsonValueKind.String)
                    {
                        error = "Sai kiểu dữ liệu OldSyncStateBackupMd5.";
                        return false;
                    }
                    oldStMd5 = oldStMd5El.GetString();
                }
                if (oldSyncStateExisted && !IsValidHexMd5(oldStMd5))
                {
                    error = "OldSyncStateExisted = true nhưng OldSyncStateBackupMd5 thiếu hoặc sai định dạng 32 hex.";
                    return false;
                }

                DateTime? cloudModTime = null;
                if (root.TryGetProperty(nameof(PullJournal.CloudModifiedTime), out var cmtEl) && cmtEl.ValueKind != JsonValueKind.Null)
                {
                    if (cmtEl.ValueKind != JsonValueKind.String || !cmtEl.TryGetDateTime(out DateTime cmt))
                    {
                        error = "Sai kiểu dữ liệu CloudModifiedTime.";
                        return false;
                    }
                    cloudModTime = cmt;
                }

                bool? dirtyResetConfirmed = null;
                if (root.TryGetProperty(nameof(PullJournal.DirtyStateResetConfirmed), out var drcEl) && drcEl.ValueKind != JsonValueKind.Null)
                {
                    if (drcEl.ValueKind != JsonValueKind.True && drcEl.ValueKind != JsonValueKind.False)
                    {
                        error = "Sai kiểu boolean cho DirtyStateResetConfirmed.";
                        return false;
                    }
                    dirtyResetConfirmed = drcEl.GetBoolean();
                }

                bool isLocalRestore = false;
                if (root.TryGetProperty(nameof(PullJournal.IsLocalRestore), out var lrEl) && lrEl.ValueKind != JsonValueKind.Null)
                {
                    if (lrEl.ValueKind != JsonValueKind.True && lrEl.ValueKind != JsonValueKind.False)
                    {
                        error = "Sai kiểu boolean cho IsLocalRestore.";
                        return false;
                    }
                    isLocalRestore = lrEl.GetBoolean();
                }

                journal = new PullJournal
                {
                    FormatVersion = fmtVer,
                    State = parsedState,
                    CloudFileId = cfIdEl.GetString()!,
                    CloudMd5 = cMd5El.GetString(),
                    CloudModifiedTime = cloudModTime,
                    OldDbMd5 = oldDbMd5,
                    NewDbMd5 = nMd5El.GetString()!,
                    OldDbExisted = oldDbExisted,
                    OldSyncStateExisted = oldSyncStateExisted,
                    OldSyncStateBackupMd5 = oldStMd5,
                    DirtyStateResetConfirmed = dirtyResetConfirmed,
                    IsLocalRestore = isLocalRestore,
                    TimestampUtc = tsUtc
                };
                return true;
            }
            catch (Exception ex)
            {
                error = ex.Message;
                return false;
            }
        }

        internal static bool TryParseAndValidateCleanupMarker(string json, out PullCleanupMarker? marker, out string error)
        {
            marker = null;
            error = string.Empty;

            try
            {
                using var doc = JsonDocument.Parse(json);
                var root = doc.RootElement;
                if (root.ValueKind != JsonValueKind.Object)
                {
                    error = "Root JSON không phải Object.";
                    return false;
                }

                if (!root.TryGetProperty(nameof(PullCleanupMarker.FormatVersion), out var fmtEl) ||
                    fmtEl.ValueKind != JsonValueKind.Number || !fmtEl.TryGetInt32(out int fmtVer) || fmtVer != 1)
                {
                    error = "Thiếu hoặc sai FormatVersion của cleanup marker.";
                    return false;
                }

                if (!root.TryGetProperty(nameof(PullCleanupMarker.Outcome), out var outEl))
                {
                    error = "Thiếu Outcome của cleanup marker.";
                    return false;
                }

                PullCleanupOutcome parsedOutcome;
                if (outEl.ValueKind == JsonValueKind.Number && outEl.TryGetInt32(out int outInt))
                {
                    parsedOutcome = (PullCleanupOutcome)outInt;
                }
                else if (outEl.ValueKind == JsonValueKind.String &&
                         Enum.TryParse<PullCleanupOutcome>(outEl.GetString(), ignoreCase: false, out var outEnum))
                {
                    parsedOutcome = outEnum;
                }
                else
                {
                    error = "Kiểu dữ liệu Outcome của cleanup marker không hợp lệ.";
                    return false;
                }

                if (!Enum.IsDefined(typeof(PullCleanupOutcome), parsedOutcome))
                {
                    error = $"Giá trị Outcome ({parsedOutcome}) không hợp lệ.";
                    return false;
                }

                if (!root.TryGetProperty(nameof(PullCleanupMarker.FinalDbExisted), out var dbExEl) ||
                    (dbExEl.ValueKind != JsonValueKind.True && dbExEl.ValueKind != JsonValueKind.False))
                {
                    error = "Thiếu hoặc sai kiểu boolean cho FinalDbExisted.";
                    return false;
                }
                bool finalDbExisted = dbExEl.GetBoolean();

                if (!finalDbExisted && parsedOutcome == PullCleanupOutcome.Committed)
                {
                    error = "Outcome Committed bắt buộc FinalDbExisted = true.";
                    return false;
                }

                string? finalDbMd5 = null;
                if (root.TryGetProperty(nameof(PullCleanupMarker.FinalDbMd5), out var dbMd5El) && dbMd5El.ValueKind != JsonValueKind.Null)
                {
                    if (dbMd5El.ValueKind != JsonValueKind.String)
                    {
                        error = "Sai kiểu dữ liệu FinalDbMd5.";
                        return false;
                    }
                    finalDbMd5 = dbMd5El.GetString();
                }
                if (finalDbExisted && !IsValidHexMd5(finalDbMd5))
                {
                    error = "FinalDbExisted = true nhưng FinalDbMd5 thiếu hoặc sai định dạng 32 hex.";
                    return false;
                }

                if (!root.TryGetProperty(nameof(PullCleanupMarker.FinalSyncStateExisted), out var stExEl) ||
                    (stExEl.ValueKind != JsonValueKind.True && stExEl.ValueKind != JsonValueKind.False))
                {
                    error = "Thiếu hoặc sai kiểu boolean cho FinalSyncStateExisted.";
                    return false;
                }
                bool finalStExisted = stExEl.GetBoolean();

                bool isLocalRestoreMarker = false;
                if (root.TryGetProperty(nameof(PullCleanupMarker.IsLocalRestore), out var lrMarkerEl) && lrMarkerEl.ValueKind != JsonValueKind.Null)
                {
                    if (lrMarkerEl.ValueKind != JsonValueKind.True && lrMarkerEl.ValueKind != JsonValueKind.False)
                    {
                        error = "Sai kiểu boolean cho IsLocalRestore trong cleanup marker.";
                        return false;
                    }
                    isLocalRestoreMarker = lrMarkerEl.GetBoolean();
                }

                if (!isLocalRestoreMarker && !finalStExisted && parsedOutcome == PullCleanupOutcome.Committed)
                {
                    error = "Outcome Committed bắt buộc FinalSyncStateExisted = true.";
                    return false;
                }

                string? finalStMd5 = null;
                if (root.TryGetProperty(nameof(PullCleanupMarker.FinalSyncStateMd5), out var stMd5El) && stMd5El.ValueKind != JsonValueKind.Null)
                {
                    if (stMd5El.ValueKind != JsonValueKind.String)
                    {
                        error = "Sai kiểu dữ liệu FinalSyncStateMd5.";
                        return false;
                    }
                    finalStMd5 = stMd5El.GetString();
                }
                if (finalStExisted && !IsValidHexMd5(finalStMd5))
                {
                    error = "FinalSyncStateExisted = true nhưng FinalSyncStateMd5 thiếu hoặc sai định dạng 32 hex.";
                    return false;
                }

                string? cloudFileId = null;
                if (root.TryGetProperty(nameof(PullCleanupMarker.CloudFileId), out var cfIdEl) && cfIdEl.ValueKind != JsonValueKind.Null)
                {
                    if (cfIdEl.ValueKind != JsonValueKind.String)
                    {
                        error = "Sai kiểu dữ liệu CloudFileId trong cleanup marker.";
                        return false;
                    }
                    cloudFileId = cfIdEl.GetString();
                }

                string? cloudMd5 = null;
                if (root.TryGetProperty(nameof(PullCleanupMarker.CloudMd5), out var cMd5El) && cMd5El.ValueKind != JsonValueKind.Null)
                {
                    if (cMd5El.ValueKind != JsonValueKind.String)
                    {
                        error = "Sai kiểu dữ liệu CloudMd5 trong cleanup marker.";
                        return false;
                    }
                    cloudMd5 = cMd5El.GetString();
                }

                if (parsedOutcome == PullCleanupOutcome.Committed)
                {
                    if (string.IsNullOrWhiteSpace(cloudFileId) || !IsValidHexMd5(cloudMd5))
                    {
                        error = "Outcome Committed thiếu CloudFileId hoặc CloudMd5 hợp lệ.";
                        return false;
                    }
                }

                if (!root.TryGetProperty(nameof(PullCleanupMarker.TimestampUtc), out var tsEl) ||
                    tsEl.ValueKind != JsonValueKind.String || !tsEl.TryGetDateTime(out DateTime tsUtc))
                {
                    error = "Thiếu hoặc sai kiểu DateTime cho TimestampUtc trong cleanup marker.";
                    return false;
                }

                marker = new PullCleanupMarker
                {
                    FormatVersion = fmtVer,
                    Outcome = parsedOutcome,
                    IsLocalRestore = isLocalRestoreMarker,
                    FinalDbExisted = finalDbExisted,
                    FinalDbMd5 = finalDbMd5,
                    FinalSyncStateExisted = finalStExisted,
                    FinalSyncStateMd5 = finalStMd5,
                    CloudFileId = cloudFileId,
                    CloudMd5 = cloudMd5,
                    TimestampUtc = tsUtc
                };
                return true;
            }
            catch (Exception ex)
            {
                error = ex.Message;
                return false;
            }
        }

        private static bool VerifyDiskMatchesCleanupMarker(PullCleanupMarker marker, string dbPath, string syncStatePath, out string error)
        {
            error = string.Empty;

            if (marker.FinalDbExisted)
            {
                if (!File.Exists(dbPath) ||
                    !VerifySqliteSnapshotFile(dbPath) ||
                    !string.Equals(ComputeFileMd5(dbPath), marker.FinalDbMd5, StringComparison.OrdinalIgnoreCase))
                {
                    error = "Database hiện tại không tồn tại, bị hỏng hoặc không khớp FinalDbMd5 trong cleanup marker.";
                    return false;
                }
            }
            else if (File.Exists(dbPath))
            {
                error = "Cleanup marker ghi nhận chưa có DB nhưng file DB vẫn tồn tại.";
                return false;
            }

            if (marker.FinalSyncStateExisted)
            {
                if (!File.Exists(syncStatePath) ||
                    !string.Equals(ComputeFileMd5(syncStatePath), marker.FinalSyncStateMd5, StringComparison.OrdinalIgnoreCase))
                {
                    error = "sync_state.json hiện tại bị thiếu hoặc không khớp FinalSyncStateMd5 trong cleanup marker.";
                    return false;
                }

                var stStatus = TryReadSyncState(syncStatePath, out var st, out _, out _);
                if (stStatus != SyncStateReadStatus.Valid || st == null)
                {
                    error = "sync_state.json hiện tại không hợp lệ.";
                    return false;
                }

                if (marker.Outcome == PullCleanupOutcome.Committed)
                {
                    if (marker.IsLocalRestore)
                    {
                        if (st.HasUnpushedChanges != true)
                        {
                            error = "sync_state.json sau Local Restore phải giữ HasUnpushedChanges = true.";
                            return false;
                        }
                    }
                    else if (!string.Equals(st.LastCloudFileId, marker.CloudFileId, StringComparison.OrdinalIgnoreCase) ||
                        !string.Equals(st.LastCloudMd5, marker.CloudMd5, StringComparison.OrdinalIgnoreCase) ||
                        !string.Equals(st.LastLocalDbMd5, marker.FinalDbMd5, StringComparison.OrdinalIgnoreCase) ||
                        st.HasUnpushedChanges != false ||
                        !st.LastSyncLocalTime.HasValue)
                    {
                        error = "Nội dung sync_state.json không khớp thông tin Committed trong cleanup marker.";
                        return false;
                    }
                }
            }
            else if (File.Exists(syncStatePath))
            {
                error = "Cleanup marker ghi nhận chưa có sync_state.json nhưng file vẫn tồn tại.";
                return false;
            }

            return true;
        }

        private static bool CleanupPullBackupAndTempFiles(string dbPath, string syncStatePath)
        {
            var paths = GetPullPaths(dbPath, syncStatePath);
            SafeDeleteFileIfExists(paths.JournalTmp);
            SafeDeleteFileIfExists(paths.SyncTmp);
            SafeDeleteFileIfExists(paths.RestoreTmp);
            SafeDeleteFileIfExists(paths.RollbackTmp);
            SafeDeleteFileIfExists(paths.Rollback);
            SafeDeleteFileIfExists(paths.StateRollbackTmp);
            SafeDeleteFileIfExists(paths.StateRollback);
            SafeDeleteFileIfExists($"{syncStatePath}.restore_tmp");
            SafeDeleteFileIfExists($"{syncStatePath}.tmp");
            SafeDeleteFileIfExists(paths.CleanupMarkerTmp);

            return !File.Exists(paths.SyncTmp) &&
                   !File.Exists(paths.RollbackTmp) &&
                   !File.Exists(paths.Rollback) &&
                   !File.Exists(paths.RestoreTmp) &&
                   !File.Exists(paths.StateRollbackTmp) &&
                   !File.Exists(paths.StateRollback) &&
                   !File.Exists($"{syncStatePath}.restore_tmp") &&
                   !File.Exists($"{syncStatePath}.tmp") &&
                   !File.Exists(paths.JournalTmp) &&
                   !File.Exists(paths.CleanupMarkerTmp);
        }

        private static bool FinalizePullCleanupWithMarker(
            string dbPath,
            string syncStatePath,
            PullCleanupMarker marker,
            PullFaultHooks? faultHooks,
            out string errorMessage)
        {
            errorMessage = string.Empty;
            var paths = GetPullPaths(dbPath, syncStatePath);

            // 1. Chỉ tạo marker sau khi DB và SyncState của trạng thái kết thúc đã được xác minh
            if (!VerifyDiskMatchesCleanupMarker(marker, dbPath, syncStatePath, out string verifyErr))
            {
                errorMessage = verifyErr;
                return false;
            }

            // 2. Tạo marker bền vững (file tạm + Flush(true) + rename) trước khi xóa Journal
            if (!WriteJsonAtomicWithFlush(paths.CleanupMarkerTmp, paths.CleanupMarker, marker) ||
                !File.Exists(paths.CleanupMarker))
            {
                errorMessage = "Không thể ghi cleanup marker bền vững trước khi xóa journal.";
                return false;
            }

            // 3. Xóa Journal nghiêm ngặt
            if (File.Exists(paths.Journal))
            {
                DeleteFileWithRetry(paths.Journal);
                if (File.Exists(paths.Journal))
                {
                    errorMessage = "Không thể xóa journal sau khi đã ghi cleanup marker.";
                    return false;
                }
            }

            faultHooks?.OnCrashAfterJournalDeleteBeforeBackupCleanup?.Invoke();

            // 4. Dọn backup và file tạm
            if (!CleanupPullBackupAndTempFiles(dbPath, syncStatePath))
            {
                errorMessage = "Không thể dọn sạch toàn bộ file backup/tạm sau khi xóa journal.";
                return false;
            }

            faultHooks?.OnCrashAfterBackupCleanupBeforeMarkerDelete?.Invoke();

            // 5. Xóa marker cuối cùng (KHÔNG ném exception ra ngoài để tránh rollback nhầm sau khi backup đã dọn)
            try
            {
                if (faultHooks?.OnFailMarkerDelete?.Invoke() == true)
                {
                    errorMessage = "Giả lập lỗi xóa cleanup marker sau khi đã dọn backup.";
                    App.DebugLog($"FinalizePullCleanupWithMarker: {errorMessage} Giữ marker để Recovery dọn ở lần khởi động sau.");
                    return false;
                }

                DeleteFileWithRetry(paths.CleanupMarker);
                SafeDeleteFileIfExists(paths.CleanupMarkerTmp);
                if (File.Exists(paths.CleanupMarker))
                {
                    errorMessage = "Không thể xóa cleanup marker sau khi đã dọn backup.";
                    App.DebugLog($"FinalizePullCleanupWithMarker: {errorMessage} Giữ marker để Recovery dọn ở lần khởi động sau.");
                    return false;
                }
                return true;
            }
            catch (Exception ex)
            {
                errorMessage = $"Lỗi khi xóa cleanup marker ({ex.Message}). Giữ marker để Recovery dọn ở lần khởi động sau.";
                App.DebugLog($"FinalizePullCleanupWithMarker: {errorMessage}");
                return false;
            }
        }

        internal static PullRecoveryResult RecoverInterruptedPullIfNeeded(
            string? dbPathOverride = null,
            string? syncStatePathOverride = null)
        {
            string dbPath = string.IsNullOrWhiteSpace(dbPathOverride) ? DB_PATH : dbPathOverride;
            string syncStatePath = string.IsNullOrWhiteSpace(syncStatePathOverride) ? SYNC_STATE_FILE : syncStatePathOverride;
            var paths = GetPullPaths(dbPath, syncStatePath);

            try
            {
                if (!File.Exists(paths.Journal))
                {
                    if (File.Exists(paths.CleanupMarker))
                    {
                        string markerJson;
                        try
                        {
                            markerJson = File.ReadAllText(paths.CleanupMarker, System.Text.Encoding.UTF8);
                        }
                        catch (Exception ex)
                        {
                            return new PullRecoveryResult
                            {
                                CanStartApplication = false,
                                RecoveryPerformed = false,
                                Message = $"Không thể đọc cleanup marker ({ex.Message}). Giữ nguyên toàn bộ file cứu hộ."
                            };
                        }

                        if (!TryParseAndValidateCleanupMarker(markerJson, out var marker, out string markerErr) || marker == null)
                        {
                            return new PullRecoveryResult
                            {
                                CanStartApplication = false,
                                RecoveryPerformed = false,
                                Message = $"Cleanup marker không hợp lệ ({markerErr}). Giữ nguyên toàn bộ file cứu hộ."
                            };
                        }

                        if (!VerifyDiskMatchesCleanupMarker(marker, dbPath, syncStatePath, out string diskErr))
                        {
                            return new PullRecoveryResult
                            {
                                CanStartApplication = false,
                                RecoveryPerformed = false,
                                Message = $"Trạng thái database/SyncState không khớp cleanup marker ({diskErr}). Giữ nguyên toàn bộ file cứu hộ."
                            };
                        }

                        if (!CleanupPullBackupAndTempFiles(dbPath, syncStatePath))
                        {
                            return new PullRecoveryResult
                            {
                                CanStartApplication = false,
                                RecoveryPerformed = false,
                                Message = "Không thể dọn dẹp file backup/tạm theo cleanup marker. Giữ nguyên marker để thử lại an toàn."
                            };
                        }

                        if (File.Exists(paths.CleanupMarker))
                        {
                            File.Delete(paths.CleanupMarker);
                        }
                        SafeDeleteFileIfExists(paths.CleanupMarkerTmp);

                        return new PullRecoveryResult
                        {
                            CanStartApplication = true,
                            RecoveryPerformed = true,
                            RolledBackToOld = marker.Outcome == PullCleanupOutcome.RolledBack,
                            Message = $"Đã hoàn tất dọn dẹp theo cleanup marker ({marker.Outcome})."
                        };
                    }

                    bool hasRescueFiles =
                        File.Exists(paths.Rollback) ||
                        File.Exists(paths.RollbackTmp) ||
                        File.Exists(paths.StateRollback) ||
                        File.Exists(paths.StateRollbackTmp) ||
                        File.Exists(paths.RestoreTmp) ||
                        File.Exists($"{syncStatePath}.restore_tmp") ||
                        File.Exists(paths.JournalTmp) ||
                        File.Exists(paths.CleanupMarkerTmp);

                    if (hasRescueFiles)
                    {
                        return new PullRecoveryResult
                        {
                            CanStartApplication = false,
                            RecoveryPerformed = false,
                            Message = "Phát hiện file backup/tạm của giao dịch Pull nhưng thiếu cả journal và cleanup marker. Dừng khởi động an toàn và giữ nguyên toàn bộ file cứu hộ."
                        };
                    }

                    // Không có journal, không có marker, không có file cứu hộ -> chỉ dọn .sync_tmp nếu còn từ Pha 1 download
                    SafeDeleteFileIfExists(paths.SyncTmp);

                    return new PullRecoveryResult
                    {
                        CanStartApplication = true,
                        RecoveryPerformed = false,
                        Message = "Không có giao dịch Pull dở dang."
                    };
                }

                string json;
                try
                {
                    json = File.ReadAllText(paths.Journal, System.Text.Encoding.UTF8);
                }
                catch (Exception ex)
                {
                    return new PullRecoveryResult
                    {
                        CanStartApplication = false,
                        RecoveryPerformed = false,
                        Message = $"Không thể đọc journal phục hồi đồng bộ ({ex.Message}). Không mở database để bảo vệ dữ liệu; giữ nguyên toàn bộ file backup/journal."
                    };
                }

                if (!TryParseAndValidatePullJournal(json, out var journal, out string validationError) || journal == null)
                {
                    return new PullRecoveryResult
                    {
                        CanStartApplication = false,
                        RecoveryPerformed = false,
                        Message = $"Journal phục hồi đồng bộ không hợp lệ ({validationError}). Không mở database; giữ nguyên các file cứu hộ."
                    };
                }

                if (journal.State == PullJournalState.Committed)
                {
                    bool dbOk = VerifySqliteSnapshotFile(dbPath) &&
                                string.Equals(ComputeFileMd5(dbPath), journal.NewDbMd5, StringComparison.OrdinalIgnoreCase);

                    var stateRead = TryReadSyncState(syncStatePath, out var curState, out _, out _);
                    bool stateOk;
                    bool finalSyncStateExisted = File.Exists(syncStatePath);
                    if (journal.IsLocalRestore)
                    {
                        if (journal.OldSyncStateExisted)
                        {
                            stateOk = finalSyncStateExisted &&
                                      stateRead == SyncStateReadStatus.Valid &&
                                      curState != null &&
                                      curState.HasUnpushedChanges == true;
                        }
                        else
                        {
                            stateOk = !finalSyncStateExisted;
                        }
                    }
                    else
                    {
                        bool stateTimeOk = curState != null &&
                                           curState.LastSyncLocalTime.HasValue &&
                                           (!journal.CloudModifiedTime.HasValue ||
                                            (curState.LastCloudModifiedTime.HasValue &&
                                             Math.Abs((curState.LastCloudModifiedTime.Value - journal.CloudModifiedTime.Value).TotalSeconds) <= 5));

                        stateOk = stateRead == SyncStateReadStatus.Valid &&
                                  curState != null &&
                                  string.Equals(curState.LastCloudFileId, journal.CloudFileId, StringComparison.OrdinalIgnoreCase) &&
                                  string.Equals(curState.LastCloudMd5, journal.CloudMd5, StringComparison.OrdinalIgnoreCase) &&
                                  string.Equals(curState.LastLocalDbMd5, journal.NewDbMd5, StringComparison.OrdinalIgnoreCase) &&
                                  curState.HasUnpushedChanges == false &&
                                  stateTimeOk;
                    }

                    bool dirtyConfirmed = journal.DirtyStateResetConfirmed == true;

                    if (dbOk && stateOk && dirtyConfirmed)
                    {
                        var committedMarker = new PullCleanupMarker
                        {
                            FormatVersion = 1,
                            Outcome = PullCleanupOutcome.Committed,
                            IsLocalRestore = journal.IsLocalRestore,
                            FinalDbExisted = true,
                            FinalDbMd5 = journal.NewDbMd5,
                            FinalSyncStateExisted = finalSyncStateExisted,
                            FinalSyncStateMd5 = finalSyncStateExisted ? ComputeFileMd5(syncStatePath) : null,
                            CloudFileId = journal.CloudFileId,
                            CloudMd5 = journal.CloudMd5,
                            TimestampUtc = DateTime.UtcNow
                        };

                        if (!FinalizePullCleanupWithMarker(dbPath, syncStatePath, committedMarker, null, out string cleanupErr))
                        {
                            return new PullRecoveryResult
                            {
                                CanStartApplication = false,
                                RecoveryPerformed = false,
                                Message = $"Giao dịch Pull Committed hợp lệ nhưng dọn dẹp theo cleanup marker thất bại: {cleanupErr}"
                            };
                        }

                        return new PullRecoveryResult
                        {
                            CanStartApplication = true,
                            RecoveryPerformed = true,
                            RolledBackToOld = false,
                            Message = "Đã hoàn tất dọn dẹp giao dịch Pull Committed."
                        };
                    }

                    // Committed nhưng DB/SyncState không hợp lệ hoặc DirtyStateResetConfirmed != true -> rollback về bản cũ
                    if (ExecutePullRollbackFromJournal(journal, dbPath, syncStatePath, out string rbErr))
                    {
                        return new PullRecoveryResult
                        {
                            CanStartApplication = true,
                            RecoveryPerformed = true,
                            RolledBackToOld = true,
                            Message = "Database/SyncState/xác nhận Dirty State sau Committed không hợp lệ; đã khôi phục về database và SyncState cũ."
                        };
                    }

                    return new PullRecoveryResult
                    {
                        CanStartApplication = false,
                        RecoveryPerformed = false,
                        Message = $"Giao dịch Pull Committed không xác minh được điều kiện hoàn tất và không thể rollback: {rbErr}"
                    };
                }

                // Trạng thái Prepared hoặc Swapped -> rollback về database và SyncState cũ
                if (ExecutePullRollbackFromJournal(journal, dbPath, syncStatePath, out string err))
                {
                    return new PullRecoveryResult
                    {
                        CanStartApplication = true,
                        RecoveryPerformed = true,
                        RolledBackToOld = true,
                        Message = $"Đã phục hồi an toàn về trạng thái trước Pull (từ trạng thái {journal.State})."
                    };
                }

                return new PullRecoveryResult
                {
                    CanStartApplication = false,
                    RecoveryPerformed = false,
                    Message = $"Không thể phục hồi giao dịch Pull ({journal.State}): {err}. Giữ nguyên các file cứu hộ để tránh mất dữ liệu."
                };
            }
            catch (Exception ex)
            {
                return new PullRecoveryResult
                {
                    CanStartApplication = false,
                    RecoveryPerformed = false,
                    Message = $"Lỗi nghiêm trọng khi kiểm tra phục hồi đồng bộ: {ex.Message}"
                };
            }
        }

        /// <summary>
        /// Ép SQLite ghi toàn bộ các trang dữ liệu từ file nhật ký WAL (-wal) vào file CSDL chính (.db)
        /// và giải phóng các kết nối để file .db luôn chứa đầy đủ dữ liệu mới nhất.
        /// Luôn kiểm tra Fail-Closed và lấy Exclusive Lease độc lập trước khi gọi <see cref="CheckpointDatabaseStrict"/>.
        /// </summary>
        public static void CheckpointDatabase()
        {
            CheckpointDatabase(DB_PATH);
        }

        internal static bool CheckpointDatabase(string? dbPath)
        {
            DbSyncCoordinator.ThrowIfFailClosed();
            string targetPath = string.IsNullOrWhiteSpace(dbPath) ? DB_PATH : dbPath;
            using var exclLease = DbSyncCoordinator.AcquireSyncLockSyncSafe(TimeSpan.FromSeconds(15));
            return CheckpointDatabaseStrict(targetPath);
        }

        public static async Task<bool> CheckpointDatabaseAsync(string? dbPath = null, CancellationToken cancellationToken = default)
        {
            DbSyncCoordinator.ThrowIfFailClosed();
            string targetPath = string.IsNullOrWhiteSpace(dbPath) ? DB_PATH : dbPath;
            await using var exclLease = await DbSyncCoordinator.AcquireSyncLockAsync(TimeSpan.FromSeconds(15), cancellationToken).ConfigureAwait(false);
            return CheckpointDatabaseStrict(targetPath);
        }

        /// <summary>
        /// Chạy PRAGMA wal_checkpoint(TRUNCATE) và kiểm tra thực tế cột busy == 0 trước khi đóng kết nối và clear pool.
        /// </summary>
        /// <remarks>
        /// Precondition: Caller PHẢI đang giữ Exclusive Lease (<see cref="SyncExclusiveLease"/>) hoặc đang ở pha startup recovery đơn luồng
        /// trước khi bất kỳ <see cref="TaxPersonnelManagement.Data.AppDbContext"/> nào được tạo. Không tự lấy khóa lồng nhau (non-reentrant).
        /// </remarks>
        internal static bool CheckpointDatabaseStrict(string? dbPath = null)
        {
            DbSyncCoordinator.ThrowIfFailClosed();
            string targetPath = string.IsNullOrWhiteSpace(dbPath) ? DB_PATH : dbPath;
            try
            {
                if (!File.Exists(targetPath)) return false;

                bool success = false;
                using (var connection = new Microsoft.Data.Sqlite.SqliteConnection($"Data Source={targetPath};Default Timeout=5"))
                {
                    connection.Open();
                    using var cmd = connection.CreateCommand();
                    cmd.CommandText = "PRAGMA wal_checkpoint(TRUNCATE);";
                    using var reader = cmd.ExecuteReader();
                    success = EvaluateWalCheckpointReader(reader);
                }

                return success;
            }
            catch (Exception ex)
            {
                App.DebugLog($"CheckpointDatabaseStrict error: {ex.Message}");
                return false;
            }
            finally
            {
                try
                {
                    Microsoft.Data.Sqlite.SqliteConnection.ClearAllPools();
                }
                catch { }
            }
        }

        internal static bool EvaluateWalCheckpointReader(System.Data.Common.DbDataReader reader)
        {
            if (!reader.Read())
            {
                App.DebugLog("CheckpointDatabaseStrict failed: PRAGMA wal_checkpoint(TRUNCATE) không trả về dòng kết quả.");
                return false;
            }

            if (reader.FieldCount < 3)
            {
                App.DebugLog($"CheckpointDatabaseStrict failed: Kết quả PRAGMA wal_checkpoint(TRUNCATE) chỉ có {reader.FieldCount} cột (yêu cầu >= 3 cột).");
                return false;
            }

            int busy = reader.GetInt32(0);
            int logFrames = reader.GetInt32(1);
            int checkpointedFrames = reader.GetInt32(2);

            bool success = busy == 0 && (logFrames < 0 || checkpointedFrames >= logFrames);
            if (!success)
            {
                App.DebugLog($"CheckpointDatabaseStrict busy/incomplete: busy={busy}, log={logFrames}, checkpointed={checkpointedFrames}");
            }

            return success;
        }

        /// <summary>
        /// Tính MD5 của một file trên đĩa (không tự ý xóa WAL/SHM).
        /// </summary>
        internal static string? ComputeFileMd5(string filePath)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(filePath) || !File.Exists(filePath)) return null;
                using var md5 = MD5.Create();
                using var stream = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
                byte[] hash = md5.ComputeHash(stream);
                return BitConverter.ToString(hash).Replace("-", "").ToLowerInvariant();
            }
            catch (Exception ex)
            {
                App.DebugLog($"ComputeFileMd5 error: {ex.Message}");
                return null;
            }
        }

        /// <summary>
        /// Lấy mã băm MD5 của file CSDL trên máy cục bộ.
        /// Kiểm tra Fail-Closed và lấy Exclusive Lease một lần trước khi checkpoint và tính MD5.
        /// </summary>
        public string? GetLocalDbMd5()
        {
            return GetLocalDbMd5(DB_PATH);
        }

        internal string? GetLocalDbMd5(string? dbPath)
        {
            DbSyncCoordinator.ThrowIfFailClosed();
            string targetPath = string.IsNullOrWhiteSpace(dbPath) ? DB_PATH : dbPath;
            using var exclLease = DbSyncCoordinator.AcquireSyncLockSyncSafe(TimeSpan.FromSeconds(15));
            if (!CheckpointDatabaseStrict(targetPath))
                return null;
            return ComputeFileMd5(targetPath);
        }

        public async Task<string?> GetLocalDbMd5Async(CancellationToken cancellationToken = default)
        {
            DbSyncCoordinator.ThrowIfFailClosed();
            await using var exclLease = await DbSyncCoordinator.AcquireSyncLockAsync(TimeSpan.FromSeconds(15), cancellationToken).ConfigureAwait(false);
            if (!CheckpointDatabaseStrict(DB_PATH))
                return null;
            return ComputeFileMd5(DB_PATH);
        }

        internal enum SyncStateReadStatus
        {
            Valid,
            Missing,
            Corrupted
        }

        internal static SyncStateReadStatus TryReadSyncState(
            string? syncStatePath,
            out SyncState? state,
            out string? corruptBackupPath,
            out string? errorMessage)
        {
            string targetPath = string.IsNullOrWhiteSpace(syncStatePath) ? SYNC_STATE_FILE : syncStatePath;
            state = null;
            corruptBackupPath = null;
            errorMessage = null;

            if (!File.Exists(targetPath))
                return SyncStateReadStatus.Missing;

            try
            {
                string json = File.ReadAllText(targetPath, System.Text.Encoding.UTF8);
                if (string.IsNullOrWhiteSpace(json))
                    throw new JsonException("sync_state.json rỗng.");

                state = JsonSerializer.Deserialize<SyncState>(json);
                if (state == null)
                    throw new JsonException("sync_state.json deserialize ra null.");

                return SyncStateReadStatus.Valid;
            }
            catch (Exception ex)
            {
                errorMessage = ex.Message;
                try
                {
                    string stamp = DateTime.Now.ToString("yyyyMMdd_HHmmss");
                    string unique = Guid.NewGuid().ToString("N").Substring(0, 6);
                    string candidate = $"{targetPath}.corrupt_{stamp}_{unique}";
                    File.Move(targetPath, candidate, overwrite: false);
                    corruptBackupPath = candidate;
                }
                catch (Exception moveEx)
                {
                    App.DebugLog($"Không thể đổi tên file sync_state.json hỏng: {moveEx.Message}");
                }

                return SyncStateReadStatus.Corrupted;
            }
        }

        /// <summary>
        /// Đọc trạng thái đồng bộ đã ghi nhớ gần nhất trên máy này.
        /// </summary>
        public SyncState? GetSyncState()
        {
            var status = TryReadSyncState(SYNC_STATE_FILE, out var state, out _, out _);
            return status == SyncStateReadStatus.Valid ? state : null;
        }

        /// <summary>
        /// Ghi nhớ trạng thái đồng bộ an toàn qua file tạm + Flush(true) + File.Move.
        /// Trả về false nếu ghi thất bại.
        /// </summary>
        internal static bool TrySaveSyncState(SyncState state, string? syncStatePath = null)
        {
            if (state == null) return false;
            string targetPath = string.IsNullOrWhiteSpace(syncStatePath) ? SYNC_STATE_FILE : syncStatePath;
            string tempPath = $"{targetPath}.{Guid.NewGuid():N}.tmp";

            try
            {
                string? dir = Path.GetDirectoryName(targetPath);
                if (!string.IsNullOrEmpty(dir) && !Directory.Exists(dir))
                    Directory.CreateDirectory(dir);

                string json = JsonSerializer.Serialize(state, new JsonSerializerOptions { WriteIndented = true });
                byte[] bytes = System.Text.Encoding.UTF8.GetBytes(json);

                using (var fs = new FileStream(tempPath, FileMode.Create, FileAccess.Write, FileShare.None))
                {
                    fs.Write(bytes, 0, bytes.Length);
                    fs.Flush(flushToDisk: true);
                }

                File.Move(tempPath, targetPath, overwrite: true);
                return true;
            }
            catch (Exception ex)
            {
                App.DebugLog($"TrySaveSyncState error: {ex.Message}");
                try
                {
                    if (File.Exists(tempPath)) File.Delete(tempPath);
                }
                catch { }
                return false;
            }
        }

        /// <summary>
        /// Ghi nhớ trạng thái đồng bộ gần nhất vào ổ cứng máy tính.
        /// </summary>
        public void SaveSyncState(SyncState state)
        {
            TrySaveSyncState(state, SYNC_STATE_FILE);
        }

        /// <summary>
        /// Xác định xem có nên hiển thị thông báo tải dữ liệu từ Google Drive về máy khi khởi động hay không.
        /// Sử dụng cơ chế kiểm tra nhiều lớp thông minh:
        /// 1. MD5 hash trùng nhau -> dữ liệu 100% giống nhau -> bỏ qua
        /// 2. ModifiedTime trên Drive không mới hơn lần sync trước của máy này -> bỏ qua
        /// 3. ModifiedTime trên Drive không mới hơn thời gian ghi của file local ít nhất 2 phút -> bỏ qua
        /// </summary>
        public bool ShouldPromptStartupDownload(CloudFileInfo cloudInfo, out string reason)
        {
            return ShouldPromptStartupDownload(cloudInfo, DB_PATH, SYNC_STATE_FILE, out reason);
        }

        internal bool ShouldPromptStartupDownload(
            CloudFileInfo cloudInfo,
            string? dbPathOverride,
            string? syncStatePathOverride,
            out string reason)
        {
            DbSyncCoordinator.ThrowIfFailClosed();

            reason = "";
            if (cloudInfo == null || !cloudInfo.ModifiedTime.HasValue)
            {
                reason = "Cloud info hoặc modifiedTime không tồn tại";
                return false;
            }

            string targetDbPath = string.IsNullOrWhiteSpace(dbPathOverride) ? DB_PATH : dbPathOverride;
            string targetSyncStatePath = string.IsNullOrWhiteSpace(syncStatePathOverride) ? SYNC_STATE_FILE : syncStatePathOverride;

            // 1. Kiểm tra hash MD5 giữa file cục bộ và file trên Drive
            string? localMd5 = GetLocalDbMd5(targetDbPath);
            if (!string.IsNullOrEmpty(localMd5) && !string.IsNullOrEmpty(cloudInfo.Md5Checksum))
            {
                if (string.Equals(localMd5, cloudInfo.Md5Checksum, StringComparison.OrdinalIgnoreCase))
                {
                    DbSyncCoordinator.ThrowIfFailClosed();

                    // Dữ liệu giống hệt nhau
                    TryReadSyncState(targetSyncStatePath, out var curState, out _, out _);
                    curState ??= new SyncState();
                    curState.LastCloudFileId = cloudInfo.Id;
                    curState.LastCloudModifiedTime = cloudInfo.ModifiedTime;
                    curState.LastCloudMd5 = cloudInfo.Md5Checksum;
                    curState.LastLocalDbMd5 = localMd5;
                    curState.LastSyncLocalTime = DateTime.Now;
                    curState.LastDbPath = Path.GetFullPath(targetDbPath);
                    TrySaveSyncState(curState, targetSyncStatePath);

                    DbSyncCoordinator.ThrowIfFailClosed();
                    try { File.SetLastWriteTime(targetDbPath, cloudInfo.ModifiedTime.Value); } catch { }
                    reason = "MD5 trùng khớp (CSDL cục bộ và Google Drive hoàn toàn giống nhau)";
                    return false;
                }
            }

            // 2. Kiểm tra với SyncState đã lưu trên máy này
            TryReadSyncState(targetSyncStatePath, out var syncState, out _, out _);
            if (syncState?.LastCloudModifiedTime.HasValue == true)
            {
                // Nếu sync_state.json được tạo bởi một thư mục ứng dụng khác (cùng máy Windows nhưng 2 bản app khác nhau)
                // mà MD5 CSDL cục bộ khác với Drive -> vẫn coi là chưa đồng bộ ở bản app này
                bool isDifferentAppFolder = !string.IsNullOrWhiteSpace(syncState.LastDbPath) &&
                    !string.Equals(Path.GetFullPath(targetDbPath), Path.GetFullPath(syncState.LastDbPath), StringComparison.OrdinalIgnoreCase);

                if (isDifferentAppFolder)
                {
                    reason = "sync_state.json thuộc thư mục ứng dụng khác và CSDL hiện tại chưa khớp với Google Drive";
                    return true;
                }

                // Nếu file DB cục bộ khác baseline cũ và bản trên Drive mới hơn thời gian ghi của file DB cục bộ -> hỏi tải về
                if (!string.IsNullOrEmpty(localMd5) &&
                    !string.Equals(localMd5, syncState.LastLocalDbMd5, StringComparison.OrdinalIgnoreCase))
                {
                    DateTime? localWriteTime = File.Exists(targetDbPath) ? File.GetLastWriteTime(targetDbPath) : null;
                    if (localWriteTime.HasValue && cloudInfo.ModifiedTime.Value > localWriteTime.Value.AddSeconds(5))
                    {
                        reason = "CSDL cục bộ chưa khớp baseline và bản trên Drive mới hơn file cục bộ";
                        return true;
                    }
                }

                // Nếu thời gian trên Drive không mới hơn mốc đã sync gần nhất trên máy này
                // VÀ mã MD5 trên Drive trùng với bản mà máy này đã từng tải/đẩy lên
                if (cloudInfo.ModifiedTime.Value <= syncState.LastCloudModifiedTime.Value.AddSeconds(5)
                    && string.Equals(cloudInfo.Md5Checksum, syncState.LastCloudMd5, StringComparison.OrdinalIgnoreCase))
                {
                    reason = "Bản sao lưu trên Drive không mới hơn lần đồng bộ gần nhất của máy này";
                    return false;
                }
            }

            reason = "Phát hiện bản sao lưu trên Drive thực sự mới hơn dữ liệu cục bộ";
            return true;
        }

        /// <summary>
        /// Lấy thời gian sửa đổi cuối cùng của file CSDL trên máy cục bộ.
        /// </summary>
        public DateTime? GetLocalDbLastWriteTime()
        {
            try
            {
                if (!File.Exists(DB_PATH)) return null;
                return File.GetLastWriteTime(DB_PATH);
            }
            catch
            {
                return null;
            }
        }

        /// <summary>
        /// Lấy thông tin chi tiết (id, name, modifiedTime, md5Checksum, size) của bản backup trên Google Drive.
        /// </summary>
        internal Task<CloudLookupResult> LookupCloudBackupAsync(CancellationToken cancellationToken = default)
            => LookupCloudBackupInternalAsync(cancellationToken);

        public async Task<CloudFileInfo?> GetCloudFileInfoAsync(CancellationToken cancellationToken = default)
        {
            var lookup = await LookupCloudBackupInternalAsync(cancellationToken).ConfigureAwait(false);
            return lookup.Status == CloudLookupStatus.Found ? lookup.File : null;
        }

        private async Task<CloudLookupResult> LookupCloudBackupInternalAsync(CancellationToken cancellationToken)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (_driveService == null)
            {
                return new CloudLookupResult
                {
                    Status = CloudLookupStatus.RequestFailed,
                    ErrorMessage = "Chưa kết nối Google Drive (OAuth chưa sẵn sàng)."
                };
            }

            try
            {
                string? folderId = await GetOrCreateBackupFolderIdAsync(cancellationToken).ConfigureAwait(false);
                var listRequest = _driveService.Files.List();
                listRequest.Spaces = "drive"; // My Drive (drive.file scope)
                listRequest.Q = folderId != null
                    ? $"name = '{DRIVE_FILE_NAME}' and '{folderId}' in parents and trashed = false"
                    : $"name = '{DRIVE_FILE_NAME}' and trashed = false";
                listRequest.Fields = "files(id,name,modifiedTime,md5Checksum,size,headRevisionId)";
                listRequest.OrderBy = "modifiedTime desc";
                listRequest.PageSize = 1;

                var list = await listRequest.ExecuteAsync(cancellationToken).ConfigureAwait(false);
                if (list.Files != null && list.Files.Count > 0)
                {
                    return new CloudLookupResult
                    {
                        Status = CloudLookupStatus.Found,
                        File = ToCloudFileInfo(list.Files[0])
                    };
                }

                // Mở rộng tìm file ngoài thư mục root nếu tạo từ phiên bản trước
                var rootSearch = _driveService.Files.List();
                rootSearch.Spaces = "drive";
                rootSearch.Q = $"name = '{DRIVE_FILE_NAME}' and trashed = false";
                rootSearch.Fields = "files(id,name,modifiedTime,md5Checksum,size,headRevisionId)";
                rootSearch.OrderBy = "modifiedTime desc";
                rootSearch.PageSize = 1;
                var rootList = await rootSearch.ExecuteAsync(cancellationToken).ConfigureAwait(false);
                if (rootList.Files != null && rootList.Files.Count > 0)
                {
                    return new CloudLookupResult
                    {
                        Status = CloudLookupStatus.Found,
                        File = ToCloudFileInfo(rootList.Files[0])
                    };
                }

                return new CloudLookupResult { Status = CloudLookupStatus.ConfirmedNotFound };
            }
            catch (OperationCanceledException)
            {
                throw;
            }
            catch (Exception ex)
            {
                App.DebugLog($"LookupCloudBackupInternalAsync error: {ex.Message}");
                return new CloudLookupResult
                {
                    Status = CloudLookupStatus.RequestFailed,
                    ErrorMessage = ex.Message
                };
            }
        }

        /// <summary>
        /// Lấy thời gian sửa đổi cuối cùng của file trên Google Drive.
        /// Trả về null nếu chưa có file hoặc lỗi.
        /// </summary>
        public async Task<DateTime?> GetCloudModifiedTimeAsync()
        {
            var info = await GetCloudFileInfoAsync().ConfigureAwait(false);
            return info?.ModifiedTime;
        }

        /// <summary>
        /// Kiểm tra xem trên Google Drive đã có bản sao lưu nào chưa.
        /// </summary>
        public async Task<bool> HasCloudBackupAsync()
        {
            string? fileId = await GetDriveFileIdAsync().ConfigureAwait(false);
            return fileId != null;
        }

        public async Task<List<CloudFileInfo>> ListCloudBackupsAsync(CancellationToken cancellationToken = default)
        {
            var results = new List<CloudFileInfo>();
            if (_driveService == null) return results;

            try
            {
                string? folderId = await GetOrCreateBackupFolderIdAsync(cancellationToken).ConfigureAwait(false);
                var seenIds = new HashSet<string>(StringComparer.Ordinal);

                if (folderId != null)
                {
                    var req = _driveService.Files.List();
                    req.Spaces = "drive";
                    req.Q = $"'{folderId}' in parents and (name = '{DRIVE_FILE_NAME}' or name contains '.db') and trashed = false";
                    req.Fields = "files(id,name,modifiedTime,md5Checksum,size,headRevisionId)";
                    req.OrderBy = "modifiedTime desc";
                    req.PageSize = 20;
                    var res = await req.ExecuteAsync(cancellationToken).ConfigureAwait(false);
                    if (res.Files != null)
                    {
                        foreach (var f in res.Files)
                        {
                            var info = ToCloudFileInfo(f);
                            if (info != null && seenIds.Add(f.Id))
                                results.Add(info);
                        }
                    }
                }

                var rootReq = _driveService.Files.List();
                rootReq.Spaces = "drive";
                rootReq.Q = $"name = '{DRIVE_FILE_NAME}' and trashed = false";
                rootReq.Fields = "files(id,name,modifiedTime,md5Checksum,size,headRevisionId)";
                rootReq.OrderBy = "modifiedTime desc";
                rootReq.PageSize = 10;
                var rootRes = await rootReq.ExecuteAsync(cancellationToken).ConfigureAwait(false);
                if (rootRes.Files != null)
                {
                    foreach (var f in rootRes.Files)
                    {
                        var info = ToCloudFileInfo(f);
                        if (info != null && seenIds.Add(f.Id))
                            results.Add(info);
                    }
                }
            }
            catch (OperationCanceledException)
            {
                throw;
            }
            catch (Exception ex)
            {
                App.DebugLog($"ListCloudBackupsAsync warning: {ex.Message}");
            }

            return results
                .OrderByDescending(f => f.ModifiedTime ?? DateTime.MinValue)
                .ToList();
        }

        private async Task FetchConnectedUserInfoAsync(CancellationToken cancellationToken = default)
        {
            if (_driveService == null) return;
            try
            {
                var aboutReq = _driveService.About.Get();
                aboutReq.Fields = "user(displayName,emailAddress)";
                var about = await aboutReq.ExecuteAsync(cancellationToken).ConfigureAwait(false);
                _connectedDisplayName = about?.User?.DisplayName;
                _connectedEmail = about?.User?.EmailAddress;
            }
            catch (Exception ex)
            {
                App.DebugLog($"FetchConnectedUserInfoAsync warning: {ex.Message}");
            }
        }

        /// <summary>
        /// Trả về email của tài khoản Google đang kết nối.
        /// </summary>
        public string? GetConnectedEmail()
        {
            if (!string.IsNullOrWhiteSpace(_connectedEmail))
                return _connectedEmail;
            string? uid = _credential?.UserId;
            return string.Equals(uid, "user", StringComparison.OrdinalIgnoreCase) ? null : uid;
        }

        /// <summary>
        /// Trả về tên hiển thị / email của tài khoản Google đang kết nối.
        /// </summary>
        public string GetConnectedUserDisplay()
        {
            if (!string.IsNullOrWhiteSpace(_connectedDisplayName) && !string.IsNullOrWhiteSpace(_connectedEmail))
                return $"{_connectedDisplayName} ({_connectedEmail})";
            if (!string.IsNullOrWhiteSpace(_connectedEmail))
                return _connectedEmail!;
            if (!string.IsNullOrWhiteSpace(_connectedDisplayName))
                return _connectedDisplayName!;
            return "Đã đăng nhập tài khoản Google";
        }

        /// <summary>
        /// Kiểm tra xem DriveService đã được khởi tạo (đã kết nối) chưa.
        /// </summary>
        public bool IsConnected => _driveService != null;

        /// <summary>
        /// Kiểm tra đã cấu hình OAuth credentials chưa.
        /// </summary>
        public bool IsConfigured => CLIENT_ID != "YOUR_CLIENT_ID_HERE";

        // ─────────────────────────────────────────────────────────────────────
        // PRIVATE HELPERS
        // ─────────────────────────────────────────────────────────────────────

        private DriveService BuildDriveService()
        {
            return new DriveService(new BaseClientService.Initializer
            {
                HttpClientInitializer = _credential,
                ApplicationName       = APP_NAME
            });
        }

        /// <summary>
        /// Tìm hoặc tự động tạo thư mục dedicated "Sao Lưu - Quản Lý Nhân Sự Thuế" trên Google Drive.
        /// Sử dụng cache để không truy vấn lặp đi lặp lại.
        /// </summary>
        private async Task<string?> GetOrCreateBackupFolderIdAsync(CancellationToken cancellationToken = default)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (_driveService == null) return null;
            if (!string.IsNullOrEmpty(_cachedFolderId)) return _cachedFolderId;

            try
            {
                // 1. Kiểm tra xem thư mục đã tồn tại chưa
                var listReq = _driveService.Files.List();
                listReq.Spaces   = "drive";
                listReq.Q        = $"name = '{DRIVE_FOLDER_NAME}' and mimeType = 'application/vnd.google-apps.folder' and trashed = false";
                listReq.Fields   = "files(id,name)";
                listReq.PageSize = 1;

                var listRes = await listReq.ExecuteAsync(cancellationToken).ConfigureAwait(false);
                if (listRes.Files != null && listRes.Files.Count > 0)
                {
                    _cachedFolderId = listRes.Files[0].Id;
                    return _cachedFolderId;
                }

                // 2. Nếu chưa có, tạo mới thư mục
                var folderMeta = new DriveFile
                {
                    Name        = DRIVE_FOLDER_NAME,
                    MimeType    = "application/vnd.google-apps.folder",
                    Description = "Thư mục chứa các bản sao lưu tự động của ứng dụng Quản Lý Nhân Sự Thuế"
                };
                var createReq = _driveService.Files.Create(folderMeta);
                createReq.Fields = "id";
                var folder = await createReq.ExecuteAsync(cancellationToken).ConfigureAwait(false);
                _cachedFolderId = folder?.Id;
                return _cachedFolderId;
            }
            catch (OperationCanceledException)
            {
                throw;
            }
            catch
            {
                return null;
            }
        }

        private async Task<string?> GetDriveFileIdAsync()
        {
            var info = await GetCloudFileInfoAsync().ConfigureAwait(false);
            return info?.Id;
        }
    }
}
