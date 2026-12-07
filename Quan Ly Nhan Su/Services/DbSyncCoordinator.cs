using System;
using System.Diagnostics;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;

[assembly: System.Runtime.CompilerServices.InternalsVisibleTo("Stage44C4B1Test")]
[assembly: System.Runtime.CompilerServices.InternalsVisibleTo("Stage44C4B2Test")]

namespace TaxPersonnelManagement.Services
{
    /// <summary>
    /// Ngoại lệ ném ra khi UI thread cần truy cập CSDL đúng lúc tiến trình đồng bộ độc quyền đang hoạt động hoặc đang chờ.
    /// </summary>
    public sealed class DbSyncInProgressException : InvalidOperationException
    {
        public DbSyncInProgressException(string message)
            : base(message)
        {
        }

        public DbSyncInProgressException(string message, Exception innerException)
            : base(message, innerException)
        {
        }
    }

    /// <summary>
    /// Ngoại lệ ném ra khi tiến trình đã rơi vào trạng thái Fail-Closed do phục hồi đồng bộ thất bại,
    /// nghiêm cấm mọi thao tác tạo AppDbContext hoặc cấp Shared/Exclusive Lease tiếp theo trong cùng tiến trình.
    /// </summary>
    public sealed class DbSyncFailClosedException : InvalidOperationException
    {
        public string Reason { get; }

        public DbSyncFailClosedException(string message, string? reason = null)
            : base(message)
        {
            Reason = reason ?? message;
        }

        public DbSyncFailClosedException(string message, Exception innerException, string? reason = null)
            : base(message, innerException)
        {
            Reason = reason ?? message;
        }
    }

    /// <summary>
    /// Ngoại lệ ném ra khi cổng đồng bộ/truy cập CSDL đã đóng do đang Shutdown hoặc Logout Drain.
    /// </summary>
    public sealed class SyncGateClosedException : InvalidOperationException
    {
        public SyncGateClosedException(string message)
            : base(message)
        {
        }
    }

    public enum SyncGateMode
    {
        Open,
        DrainingForLogout,
        ShuttingDown
    }

    public enum LogoutReopenWaitStatus
    {
        ReadyToReopen,
        UpgradedToShutdown,
        FailClosed
    }

    public enum DbQuiesceStatus
    {
        Quiesced,
        ReadersStillActive,
        TimedOut,
        FailClosed
    }

    public sealed class DbQuiesceResult
    {
        public DbQuiesceStatus Status { get; init; }
        public bool IsQuiesced => Status == DbQuiesceStatus.Quiesced;
        public int RemainingReaders { get; init; }
        public SyncExclusiveLease? ExclusiveLease { get; init; }
        public string Message { get; init; } = string.Empty;
    }

    /// <summary>
    /// Lease đại diện cho quyền truy cập CSDL dùng chung (Shared Access) của một AppDbContext.
    /// Đảm bảo giải phóng đúng một lần (idempotent).
    /// </summary>
    public sealed class DbAccessLease : IDisposable
    {
        private int _disposed;

        internal DbAccessLease()
        {
        }

        public void Dispose()
        {
            if (Interlocked.Exchange(ref _disposed, 1) != 0)
                return;

            DbSyncCoordinator.ReleaseSharedLease();
        }
    }

    /// <summary>
    /// Lease đại diện cho quyền khóa độc quyền CSDL (Exclusive Lock) trong pha thao tác đĩa cục bộ của Sync.
    /// Đảm bảo giải phóng đúng một lần (idempotent) và không bao giờ giải phóng quá số lần acquire.
    /// </summary>
    public sealed class SyncExclusiveLease : IAsyncDisposable, IDisposable
    {
        private int _disposed;

        internal SyncExclusiveLease()
        {
        }

        public void Dispose()
        {
            if (Interlocked.Exchange(ref _disposed, 1) != 0)
                return;

            DbSyncCoordinator.ReleaseExclusiveLease();
        }

        public ValueTask DisposeAsync()
        {
            Dispose();
            return ValueTask.CompletedTask;
        }
    }

    /// <summary>
    /// Lease đại diện cho một phiên đồng bộ Google Drive (Push hoặc Pull) thông thường.
    /// Đảm bảo chỉ giải phóng SemaphoreSlim và giảm Admission Count đúng một lần.
    /// </summary>
    public sealed class SyncOperationLease : IAsyncDisposable, IDisposable
    {
        private int _disposed;

        internal SyncOperationLease()
        {
        }

        internal bool IsAliveLocked => _disposed == 0;

        internal bool TryMarkDisposedLocked()
        {
            if (_disposed != 0)
                return false;
            _disposed = 1;
            return true;
        }

        /// <summary>
        /// Đóng gate sang ShuttingDown một cách nguyên tử trước khi lease bị Dispose.
        /// Trả về false nếu lease đã được giải phóng hoặc không còn sở hữu semaphore.
        /// </summary>
        public bool TrySealForRestart()
        {
            return SyncOperationMutex.TrySealForRestartInternal(this);
        }

        public void Dispose()
        {
            SyncOperationMutex.DisposeNormalLease(this);
        }

        public ValueTask DisposeAsync()
        {
            Dispose();
            return ValueTask.CompletedTask;
        }
    }

    /// <summary>
    /// Lease đặc quyền cấp cho duy nhất tiến trình Drain Owner (Final Push khi Shutdown hoặc Logout).
    /// Tách riêng khỏi Admission Count của phiên thông thường để không bao giờ làm count âm.
    /// </summary>
    public sealed class FinalSyncOperationLease : IAsyncDisposable, IDisposable
    {
        private readonly object _useLock = new();
        private int _activeUses = 0;
        private bool _disposeRequested = false;
        private bool _semaphoreReleased = false;

        internal FinalSyncOperationLease()
        {
        }

        internal bool IsAlive
        {
            get
            {
                lock (_useLock)
                {
                    return !_disposeRequested && !_semaphoreReleased;
                }
            }
        }

        internal IDisposable? TryAcquireUseGuard()
        {
            lock (_useLock)
            {
                if (_disposeRequested || _semaphoreReleased || !SyncOperationMutex.IsOperationRunning)
                    return null;

                _activeUses++;
                return new FinalLeaseUseGuard(this);
            }
        }

        private void ExitUseGuard()
        {
            bool shouldReleaseNow = false;
            lock (_useLock)
            {
                if (_activeUses > 0)
                    _activeUses--;

                if (_disposeRequested && _activeUses == 0 && !_semaphoreReleased)
                {
                    _semaphoreReleased = true;
                    shouldReleaseNow = true;
                }
            }

            if (shouldReleaseNow)
            {
                SyncOperationMutex.ReleaseFinalLease();
            }
        }

        public void Dispose()
        {
            bool shouldReleaseNow = false;
            lock (_useLock)
            {
                if (_disposeRequested)
                    return;

                _disposeRequested = true;
                if (_activeUses == 0 && !_semaphoreReleased)
                {
                    _semaphoreReleased = true;
                    shouldReleaseNow = true;
                }
            }

            if (shouldReleaseNow)
            {
                SyncOperationMutex.ReleaseFinalLease();
            }
        }

        public ValueTask DisposeAsync()
        {
            Dispose();
            return ValueTask.CompletedTask;
        }

        private sealed class FinalLeaseUseGuard : IDisposable
        {
            private readonly FinalSyncOperationLease _owner;
            private int _released;

            public FinalLeaseUseGuard(FinalSyncOperationLease owner) => _owner = owner;

            public void Dispose()
            {
                if (Interlocked.Exchange(ref _released, 1) != 0)
                    return;

                _owner.ExitUseGuard();
            }
        }
    }

    /// <summary>
    /// Khóa phiên đồng bộ dùng chung toàn tiến trình cho PushAsync và PullAsync,
    /// kèm cổng điều phối Shutdown/Logout (Check 1 + Check 2 + Drain Barrier).
    /// Độc lập hoàn toàn với DbSyncCoordinator Exclusive Lock.
    /// </summary>
    public static class SyncOperationMutex
    {
        private static readonly SemaphoreSlim _operationMutex = new(1, 1);
        private static readonly object _gateLock = new();

        internal static object GateSyncRoot => _gateLock;
        internal static SyncGateMode GateModeLocked => _gateMode;
        internal static bool IsOperationRunningLocked => _operationMutex.CurrentCount == 0;
        internal static int ActiveOrWaitingCountLocked => _activeOrWaitingCount;
        internal static bool IsLogoutDrainRunningLocked => _activeLogoutDrainTask != null && !_activeLogoutDrainTask.IsCompleted;

        private static SyncGateMode _gateMode = SyncGateMode.Open;
        private static int _activeOrWaitingCount = 0;
        private static TaskCompletionSource<bool>? _allDrainedTcs;
        private static TaskCompletionSource<bool>? _syncConditionChangedTcs;
        private static Task<FinalSyncOperationLease?>? _activeShutdownDrainTask;
        private static Task<FinalSyncOperationLease?>? _activeLogoutDrainTask;

        internal static Task GetOrCreateConditionWaitTaskLocked()
        {
            _syncConditionChangedTcs ??= new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
            return _syncConditionChangedTcs.Task;
        }

        private static TaskCompletionSource<bool>? PopSyncConditionWaiterLocked()
        {
            var tcs = _syncConditionChangedTcs;
            _syncConditionChangedTcs = null;
            return tcs;
        }

        public static bool IsOperationRunning => _operationMutex.CurrentCount == 0;

        public static SyncGateMode GateMode
        {
            get { lock (_gateLock) return _gateMode; }
        }

        public static bool IsShutdownOrDraining
        {
            get { lock (_gateLock) return _gateMode != SyncGateMode.Open; }
        }

        internal static int ActiveOrWaitingCount
        {
            get { lock (_gateLock) return _activeOrWaitingCount; }
        }

        /// <summary>
        /// Thử lấy khóa phiên đồng bộ ngay lập tức (Wait(0)) trong cùng _gateLock để loại bỏ race condition.
        /// Trả về null nếu gate đã đóng hoặc đang có phiên Push/Pull khác chạy.
        /// </summary>
        public static SyncOperationLease? TryAcquireImmediate()
        {
            lock (_gateLock)
            {
                if (_gateMode != SyncGateMode.Open)
                    return null;

                if (_operationMutex.Wait(0))
                {
                    _activeOrWaitingCount++;
                    return new SyncOperationLease();
                }

                return null;
            }
        }

        /// <summary>
        /// Chờ lấy khóa phiên đồng bộ với Check 1 (trước khi chờ semaphore) và Check 2 (sau khi lấy semaphore).
        /// </summary>
        public static async Task<SyncOperationLease> AcquireAsync(
            TimeSpan timeout,
            CancellationToken cancellationToken = default)
        {
            cancellationToken.ThrowIfCancellationRequested();

            // Check 1: kiểm tra gate và đăng ký admission count trước khi chờ semaphore
            lock (_gateLock)
            {
                if (_gateMode != SyncGateMode.Open)
                    throw new SyncGateClosedException("Cổng đồng bộ đã đóng do ứng dụng đang đăng xuất hoặc tắt.");

                _activeOrWaitingCount++;
            }

            bool entered = false;
            try
            {
                entered = await _operationMutex.WaitAsync(timeout, cancellationToken).ConfigureAwait(false);
            }
            catch
            {
                DecrementAdmissionAndSignalIfZero();
                throw;
            }

            if (!entered)
            {
                DecrementAdmissionAndSignalIfZero();
                throw new TimeoutException("Đã có tiến trình đồng bộ Google Drive khác đang chạy.");
            }

            // Check 2: xác nhận lại gate sau khi đã lấy được semaphore
            TaskCompletionSource<bool>? tcsToSignal = null;
            TaskCompletionSource<bool>? syncCondTcs = null;
            lock (_gateLock)
            {
                if (_gateMode == SyncGateMode.Open)
                {
                    return new SyncOperationLease();
                }

                if (_activeOrWaitingCount > 0)
                    _activeOrWaitingCount--;

                if (_activeOrWaitingCount == 0)
                {
                    tcsToSignal = _allDrainedTcs;
                    _allDrainedTcs = null;
                    syncCondTcs = PopSyncConditionWaiterLocked();
                }
            }

            _operationMutex.Release();
            tcsToSignal?.TrySetResult(true);
            syncCondTcs?.TrySetResult(true);
            throw new SyncGateClosedException("Cổng đồng bộ đã đóng trong lúc chờ khởi chạy phiên đồng bộ.");
        }

        /// <summary>
        /// Đóng gate ngay khi đang giữ SyncOperationLease hợp lệ (dùng cho Restart sau Pull, không có khoảng trống nhận Sync mới).
        /// Từ chối nếu lease đã Dispose hoặc không còn sở hữu semaphore.
        /// </summary>
        internal static void SealForRestartWhileHoldingLease(SyncOperationLease heldLease)
        {
            if (heldLease == null) throw new ArgumentNullException(nameof(heldLease));
            if (!TrySealForRestartInternal(heldLease))
            {
                throw new InvalidOperationException("Không thể SealForRestart khi SyncOperationLease đã được giải phóng hoặc không còn sở hữu semaphore.");
            }
        }

        internal static bool TrySealForRestartInternal(SyncOperationLease lease)
        {
            if (lease == null) return false;

            lock (_gateLock)
            {
                if (!lease.IsAliveLocked || _operationMutex.CurrentCount != 0)
                    return false;

                _gateMode = SyncGateMode.ShuttingDown;
                return true;
            }
        }

        internal static bool IsShutdownDrainActiveLocked => _gateMode == SyncGateMode.ShuttingDown || _activeShutdownDrainTask != null;

        internal static void StartOrJoinLogoutDrainLocked(
            CancellationToken cancellationToken,
            out Task<FinalSyncOperationLease?>? ownTask,
            out Task<FinalSyncOperationLease?>? joinTask)
        {
            ownTask = null;
            joinTask = null;

            if (_gateMode == SyncGateMode.ShuttingDown || _activeShutdownDrainTask != null)
                throw new SyncGateClosedException("Ứng dụng đang trong quá trình tắt, không thể bắt đầu Logout Drain.");

            if (_activeLogoutDrainTask != null)
            {
                joinTask = _activeLogoutDrainTask;
            }
            else
            {
                _gateMode = SyncGateMode.DrainingForLogout;
                ownTask = ExecuteDrainCoreAsync(null, cancellationToken);
                _activeLogoutDrainTask = ownTask;
            }
        }

        internal static async Task<FinalSyncOperationLease?> CompleteLogoutDrainTaskAsync(
            Task<FinalSyncOperationLease?>? ownTask,
            Task<FinalSyncOperationLease?>? joinTask)
        {
            if (joinTask != null)
            {
                await joinTask.ConfigureAwait(false);
                return null;
            }

            try
            {
                var res = await ownTask!.ConfigureAwait(false);
                TaskCompletionSource<bool>? doneCondTcs;
                lock (_gateLock)
                {
                    doneCondTcs = PopSyncConditionWaiterLocked();
                }
                doneCondTcs?.TrySetResult(true);
                return res;
            }
            catch
            {
                TaskCompletionSource<bool>? errCondTcs;
                lock (_gateLock)
                {
                    if (_activeLogoutDrainTask == ownTask)
                        _activeLogoutDrainTask = null;
                    errCondTcs = PopSyncConditionWaiterLocked();
                }
                errCondTcs?.TrySetResult(true);
                throw;
            }
        }

        /// <summary>
        /// Bắt đầu Drain cho Shutdown (Shutdown-only). Logout bắt buộc đi qua <see cref="DbSyncCoordinator.BeginLogoutDrainAsync"/>.
        /// Chỉ kiểm tra cancellationToken TRƯỚC khi chính thức đóng Shutdown Gate;
        /// một khi Gate đã chuyển sang ShuttingDown, Drain bắt buộc chạy tiếp tới hoàn tất (không bị hủy ngang).
        /// </summary>
        internal static async Task<FinalSyncOperationLease?> BeginShutdownDrainAndAcquireFinalLeaseAsync(
            CancellationToken cancellationToken = default)
        {
            cancellationToken.ThrowIfCancellationRequested();

            Task<FinalSyncOperationLease?>? joinTask = null;
            Task<FinalSyncOperationLease?>? waitLogoutTask = null;
            Task<FinalSyncOperationLease?>? ownTask = null;

            TaskCompletionSource<bool>? upgradeCondTcs = null;

            lock (_gateLock)
            {
                if (_gateMode != SyncGateMode.ShuttingDown)
                {
                    _gateMode = SyncGateMode.ShuttingDown;
                    upgradeCondTcs = PopSyncConditionWaiterLocked();
                }

                if (_activeShutdownDrainTask != null)
                {
                    joinTask = _activeShutdownDrainTask;
                }
                else
                {
                    waitLogoutTask = _activeLogoutDrainTask;
                    // Sau khi Shutdown Gate đã đóng, không truyền cancellationToken của caller vào Drain để tránh bỏ dở
                    ownTask = ExecuteDrainCoreAsync(waitLogoutTask, CancellationToken.None);
                    _activeShutdownDrainTask = ownTask;
                }
            }

            upgradeCondTcs?.TrySetResult(true);

            if (joinTask != null)
            {
                await joinTask.ConfigureAwait(false);
                return null;
            }

            try
            {
                return await ownTask!.ConfigureAwait(false);
            }
            catch
            {
                lock (_gateLock)
                {
                    if (_activeShutdownDrainTask == ownTask)
                        _activeShutdownDrainTask = null;
                }
                throw;
            }
        }

        private static async Task<FinalSyncOperationLease?> ExecuteDrainCoreAsync(
            Task<FinalSyncOperationLease?>? priorLogoutTask,
            CancellationToken cancellationToken)
        {
            if (priorLogoutTask != null)
            {
                try { await priorLogoutTask.ConfigureAwait(false); } catch { }
            }

            Task? drainWaitTask = null;
            lock (_gateLock)
            {
                if (_activeOrWaitingCount > 0)
                {
                    _allDrainedTcs ??= new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
                    drainWaitTask = _allDrainedTcs.Task;
                }
            }

            if (drainWaitTask != null)
            {
                await drainWaitTask.WaitAsync(cancellationToken).ConfigureAwait(false);
            }

            await _operationMutex.WaitAsync(cancellationToken).ConfigureAwait(false);
            return new FinalSyncOperationLease();
        }

        /// <summary>
        /// Chỉ gọi từ <see cref="DbSyncCoordinator.TryCompleteLogoutAndReopenGates"/> khi đang giữ cả _stateLock và _gateLock.
        /// </summary>
        internal static void ReopenFromLogoutLocked()
        {
            _gateMode = SyncGateMode.Open;
            _activeLogoutDrainTask = null;
        }

        internal static void DisposeNormalLease(SyncOperationLease lease)
        {
            TaskCompletionSource<bool>? tcsToSignal = null;
            TaskCompletionSource<bool>? syncCondTcs = null;
            lock (_gateLock)
            {
                if (!lease.TryMarkDisposedLocked())
                    return;

                _operationMutex.Release();
                if (_activeOrWaitingCount > 0)
                    _activeOrWaitingCount--;

                if (_activeOrWaitingCount == 0)
                {
                    tcsToSignal = _allDrainedTcs;
                    _allDrainedTcs = null;
                }
                syncCondTcs = PopSyncConditionWaiterLocked();
            }

            tcsToSignal?.TrySetResult(true);
            syncCondTcs?.TrySetResult(true);
        }

        internal static void ReleaseFinalLease()
        {
            TaskCompletionSource<bool>? syncCondTcs = null;
            lock (_gateLock)
            {
                _operationMutex.Release();
                syncCondTcs = PopSyncConditionWaiterLocked();
            }
            syncCondTcs?.TrySetResult(true);
        }

        private static void DecrementAdmissionAndSignalIfZero()
        {
            TaskCompletionSource<bool>? tcsToSignal = null;
            TaskCompletionSource<bool>? syncCondTcs = null;
            lock (_gateLock)
            {
                if (_activeOrWaitingCount > 0)
                    _activeOrWaitingCount--;

                if (_activeOrWaitingCount == 0)
                {
                    tcsToSignal = _allDrainedTcs;
                    _allDrainedTcs = null;
                    syncCondTcs = PopSyncConditionWaiterLocked();
                }
            }

            tcsToSignal?.TrySetResult(true);
            syncCondTcs?.TrySetResult(true);
        }
    }

    /// <summary>
    /// Bộ điều phối truy cập SQLite (Shared Access cho AppDbContext, Exclusive Lock cho pha đĩa cục bộ của Sync).
    /// Không sử dụng AsyncLocal hoặc ThreadStatic; không có cơ chế re-entrant.
    /// </summary>
    public static class DbSyncCoordinator
    {
        private static readonly object _stateLock = new();
        private static readonly ManualResetEventSlim _sharedGate = new(initialState: true);
        private static readonly SemaphoreSlim _exclusiveMutex = new(1, 1);

        private static int _activeReaders = 0;
        private static int _exclusiveWaiting = 0;
        private static bool _exclusiveActive = false;
        private static bool _isFailClosed = false;
        private static string? _failClosedReason = null;
        private static bool _shutdownSharedSealed = false;
        private static bool _logoutSharedDraining = false;
        private static TaskCompletionSource<bool>? _allReadersDrainedTcs;
        private static TaskCompletionSource<bool>? _logoutConditionChangedTcs;

        private static TaskCompletionSource<bool>? PopLogoutConditionWaiterLocked()
        {
            var tcs = _logoutConditionChangedTcs;
            _logoutConditionChangedTcs = null;
            return tcs;
        }

        /// <summary>
        /// Chờ theo cơ chế event-driven (không polling) cho đến khi cả Shared Access lẫn Sync Gate đủ điều kiện mở lại sau Logout,
        /// hoặc phát hiện Shutdown nâng cấp / Fail-Closed.
        /// Không giữ khóa trong lúc await và chống lost wake-up bằng kiểm tra + đăng ký TCS trong cùng _stateLock -> _gateLock.
        /// </summary>
        internal static async Task<LogoutReopenWaitStatus> WaitUntilLogoutReopenableAsync(CancellationToken cancellationToken = default)
        {
            while (true)
            {
                cancellationToken.ThrowIfCancellationRequested();

                Task? dbWaitTask = null;
                Task? syncWaitTask = null;

                lock (_stateLock)
                {
                    if (_isFailClosed)
                        return LogoutReopenWaitStatus.FailClosed;
                    if (_shutdownSharedSealed)
                        return LogoutReopenWaitStatus.UpgradedToShutdown;

                    lock (SyncOperationMutex.GateSyncRoot)
                    {
                        if (SyncOperationMutex.GateModeLocked == SyncGateMode.ShuttingDown)
                            return LogoutReopenWaitStatus.UpgradedToShutdown;

                        if (SyncOperationMutex.GateModeLocked == SyncGateMode.Open && !_logoutSharedDraining)
                            return LogoutReopenWaitStatus.ReadyToReopen;

                        bool dbReady = _activeReaders == 0 && !_exclusiveActive && _exclusiveWaiting == 0;
                        bool syncReady = SyncOperationMutex.GateModeLocked == SyncGateMode.DrainingForLogout &&
                                         !SyncOperationMutex.IsOperationRunningLocked &&
                                         SyncOperationMutex.ActiveOrWaitingCountLocked == 0 &&
                                         !SyncOperationMutex.IsLogoutDrainRunningLocked;

                        if (dbReady && syncReady)
                            return LogoutReopenWaitStatus.ReadyToReopen;

                        if (!dbReady)
                        {
                            _logoutConditionChangedTcs ??= new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
                            dbWaitTask = _logoutConditionChangedTcs.Task;
                        }

                        // Đăng ký syncWaitTask khi syncReady == false (bao gồm cả split-state bất thường GateMode == Open && _logoutSharedDraining)
                        if (!syncReady)
                        {
                            syncWaitTask = SyncOperationMutex.GetOrCreateConditionWaitTaskLocked();
                        }
                    }
                }

                Task combinedWait = (dbWaitTask != null && syncWaitTask != null)
                    ? Task.WhenAny(dbWaitTask, syncWaitTask)
                    : (dbWaitTask ?? syncWaitTask!);

                await combinedWait.WaitAsync(cancellationToken).ConfigureAwait(false);
            }
        }

        public static readonly TimeSpan DefaultDbAccessTimeout = TimeSpan.FromSeconds(15);

        public static bool IsShutdownSharedSealed { get { lock (_stateLock) return _shutdownSharedSealed; } }
        public static bool IsLogoutSharedDraining { get { lock (_stateLock) return _logoutSharedDraining; } }

        internal static void SealSharedAccessForShutdown()
        {
            TaskCompletionSource<bool>? logoutCondTcs;
            lock (_stateLock)
            {
                _shutdownSharedSealed = true;
                _sharedGate.Set();
                logoutCondTcs = PopLogoutConditionWaiterLocked();
            }
            logoutCondTcs?.TrySetResult(true);
        }

        /// <summary>
        /// Khởi tạo Logout Drain nguyên tử cho cả Shared Access Gate và SyncOperationMutex Gate
        /// theo thứ tự khóa _stateLock -> _gateLock. Đây là API DUY NHẤT được phép khởi tạo Logout Drain.
        /// Nếu cancellationToken đã bị hủy trước khi bắt đầu, không thay đổi trạng thái bất kỳ Gate nào.
        /// </summary>
        internal static Task<FinalSyncOperationLease?> BeginLogoutDrainAsync(CancellationToken cancellationToken = default)
        {
            cancellationToken.ThrowIfCancellationRequested();

            Task<FinalSyncOperationLease?>? ownTask;
            Task<FinalSyncOperationLease?>? joinTask;

            lock (_stateLock)
            {
                ThrowIfFailClosedLocked();
                if (_shutdownSharedSealed)
                    throw new SyncGateClosedException("Ứng dụng đang đóng, không thể bắt đầu Logout Drain.");

                lock (SyncOperationMutex.GateSyncRoot)
                {
                    SyncOperationMutex.StartOrJoinLogoutDrainLocked(cancellationToken, out ownTask, out joinTask);
                    _logoutSharedDraining = true;
                    _sharedGate.Set();
                }
            }

            return SyncOperationMutex.CompleteLogoutDrainTaskAsync(ownTask, joinTask);
        }

        /// <summary>
        /// Mở lại nguyên tử đồng thời cả Shared Access Gate và SyncOperationMutex Gate sau khi Logout hoàn tất.
        /// Thứ tự khóa cố định: _stateLock (ngoài) -> _gateLock (trong), bảo đảm không có khoảng chuyển tiếp lệch trạng thái và không deadlock.
        /// </summary>
        internal static bool TryCompleteLogoutAndReopenGates()
        {
            lock (_stateLock)
            {
                if (_isFailClosed || _shutdownSharedSealed)
                    return false;

                if (_activeReaders > 0 || _exclusiveActive || _exclusiveWaiting > 0)
                    return false;

                lock (SyncOperationMutex.GateSyncRoot)
                {
                    if (SyncOperationMutex.GateModeLocked != SyncGateMode.DrainingForLogout ||
                        SyncOperationMutex.IsOperationRunningLocked ||
                        SyncOperationMutex.ActiveOrWaitingCountLocked > 0 ||
                        SyncOperationMutex.IsLogoutDrainRunningLocked)
                    {
                        return false;
                    }

                    SyncOperationMutex.ReopenFromLogoutLocked();
                    _logoutSharedDraining = false;
                    return true;
                }
            }
        }

        private static void ThrowIfSharedAccessQuiescedLocked()
        {
            if (_shutdownSharedSealed)
            {
                throw new SyncGateClosedException("Ứng dụng đang đóng, từ chối cấp Shared Access mới tới cơ sở dữ liệu.");
            }
            if (_logoutSharedDraining)
            {
                throw new SyncGateClosedException("Ứng dụng đang đăng xuất và dọn phiên CSDL cũ, tạm từ chối cấp Shared Access mới.");
            }
        }

        /// <summary>
        /// Barrier chờ toàn bộ Shared Lease hiện hữu kết thúc và phân biệt rõ các trạng thái Quiesce/Readers/Timeout/FailClosed.
        /// TimeoutException tuyệt đối không được coi là đã quiesce thành công.
        /// </summary>
        internal static async Task<DbQuiesceResult> TryAcquireExclusiveBarrierAsync(
            TimeSpan timeout,
            CancellationToken cancellationToken = default)
        {
            if (IsFailClosed)
            {
                return new DbQuiesceResult
                {
                    Status = DbQuiesceStatus.FailClosed,
                    Message = FailClosedReason ?? "Cơ sở dữ liệu đang ở trạng thái Fail-Closed."
                };
            }

            try
            {
                var lease = await AcquireSyncLockAsync(timeout, cancellationToken).ConfigureAwait(false);
                return new DbQuiesceResult
                {
                    Status = DbQuiesceStatus.Quiesced,
                    RemainingReaders = 0,
                    ExclusiveLease = lease,
                    Message = "Toàn bộ Shared Lease đã được giải phóng."
                };
            }
            catch (DbSyncFailClosedException ex)
            {
                return new DbQuiesceResult
                {
                    Status = DbQuiesceStatus.FailClosed,
                    Message = ex.Reason
                };
            }
            catch (TimeoutException ex)
            {
                int remainingReaders = ActiveReadersCount;
                return new DbQuiesceResult
                {
                    Status = remainingReaders > 0 ? DbQuiesceStatus.ReadersStillActive : DbQuiesceStatus.TimedOut,
                    RemainingReaders = remainingReaders,
                    Message = ex.Message
                };
            }
        }

        public static bool IsFailClosed
        {
            get
            {
                lock (_stateLock)
                {
                    return _isFailClosed;
                }
            }
        }

        public static string? FailClosedReason
        {
            get
            {
                lock (_stateLock)
                {
                    return _failClosedReason;
                }
            }
        }

        /// <summary>
        /// Kích hoạt trạng thái Fail-Closed ở cấp tiến trình (một chiều, không tự reset trong cùng tiến trình).
        /// Mọi yêu cầu cấp Shared Lease, Exclusive Lease hoặc khởi tạo AppDbContext sau thời điểm này đều bị từ chối.
        /// </summary>
        internal static void EnterFailClosed(string reason)
        {
            TaskCompletionSource<bool>? logoutCondTcs;
            lock (_stateLock)
            {
                if (!_isFailClosed)
                {
                    _isFailClosed = true;
                    _failClosedReason = string.IsNullOrWhiteSpace(reason)
                        ? "Lỗi phục hồi đồng bộ cơ sở dữ liệu nghiêm trọng."
                        : reason;
                }

                // Đánh thức các background thread đang chờ trên _sharedGate để chúng kiểm tra lại _isFailClosed và fail ngay
                _sharedGate.Set();
                logoutCondTcs = PopLogoutConditionWaiterLocked();
            }
            logoutCondTcs?.TrySetResult(true);
        }

        internal static void ThrowIfFailClosed()
        {
            lock (_stateLock)
            {
                ThrowIfFailClosedLocked();
            }
        }

        private static void ThrowIfFailClosedLocked()
        {
            if (_isFailClosed)
            {
                throw new DbSyncFailClosedException(
                    $"Cơ sở dữ liệu đang ở trạng thái Fail-Closed và bị khóa truy cập trong tiến trình hiện tại: {_failClosedReason ?? "Lỗi phục hồi đồng bộ."}",
                    _failClosedReason);
            }
        }

        public static bool IsSyncInProgress
        {
            get
            {
                lock (_stateLock)
                {
                    return _exclusiveActive || _exclusiveWaiting > 0;
                }
            }
        }

        // Thuộc tính chẩn đoán nội bộ phục vụ kiểm thử đơn vị
        internal static int ActiveReadersCount { get { lock (_stateLock) return _activeReaders; } }
        internal static int ExclusiveWaitingCount { get { lock (_stateLock) return _exclusiveWaiting; } }
        internal static bool IsExclusiveActive { get { lock (_stateLock) return _exclusiveActive; } }
        internal static bool IsSharedGateSet => _sharedGate.IsSet;

        /// <summary>
        /// Lấy quyền truy cập CSDL dùng chung cho một AppDbContext độc lập.
        /// UI thread fail-fast ngay lập tức bằng <see cref="DbSyncInProgressException"/> nếu đang có Sync hoạt động/chờ.
        /// Background thread được phép chờ tối đa <paramref name="timeout"/>.
        /// </summary>
        public static DbAccessLease AcquireDbAccess(TimeSpan? timeout = null)
        {
            TimeSpan effectiveTimeout = timeout ?? DefaultDbAccessTimeout;
            if (effectiveTimeout < TimeSpan.Zero)
                effectiveTimeout = TimeSpan.Zero;

            var sw = Stopwatch.StartNew();

            while (true)
            {
                lock (_stateLock)
                {
                    ThrowIfFailClosedLocked();
                    ThrowIfSharedAccessQuiescedLocked();

                    if (!_exclusiveActive && _exclusiveWaiting == 0)
                    {
                        _activeReaders++;
                        return new DbAccessLease();
                    }

                    if (IsOnUiThread())
                    {
                        throw new DbSyncInProgressException(
                            "Hệ thống đang đồng bộ dữ liệu với Google Drive. Vui lòng thử lại sau giây lát.");
                    }
                }

                TimeSpan remaining = effectiveTimeout - sw.Elapsed;
                if (remaining <= TimeSpan.Zero)
                {
                    throw new TimeoutException(
                        "Hết thời gian chờ tiến trình đồng bộ cơ sở dữ liệu hoàn tất.");
                }

                bool signaled = _sharedGate.Wait(remaining);
                if (!signaled)
                {
                    throw new TimeoutException(
                        "Hết thời gian chờ tiến trình đồng bộ cơ sở dữ liệu hoàn tất.");
                }
            }
        }

        /// <summary>
        /// Lấy khóa độc quyền CSDL cho pha thao tác đĩa cục bộ của Sync.
        /// Bảo đảm writer fairness: chặn mọi Reader mới ngay khi bắt đầu chờ.
        /// </summary>
        public static async Task<SyncExclusiveLease> AcquireSyncLockAsync(
            TimeSpan timeout,
            CancellationToken cancellationToken = default)
        {
            cancellationToken.ThrowIfCancellationRequested();

            if (timeout < TimeSpan.Zero)
                timeout = TimeSpan.Zero;

            var sw = Stopwatch.StartNew();

            lock (_stateLock)
            {
                ThrowIfFailClosedLocked();
                _exclusiveWaiting++;
                _sharedGate.Reset();
            }

            bool mutexAcquired = false;
            try
            {
                bool entered = await _exclusiveMutex.WaitAsync(timeout, cancellationToken).ConfigureAwait(false);
                if (!entered)
                {
                    throw new TimeoutException("Hết thời gian chờ khóa đồng bộ độc quyền.");
                }

                mutexAcquired = true;

                Task? drainTask = null;
                lock (_stateLock)
                {
                    ThrowIfFailClosedLocked();
                    if (_activeReaders > 0)
                    {
                        _allReadersDrainedTcs ??= new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
                        drainTask = _allReadersDrainedTcs.Task;
                    }
                    else
                    {
                        _exclusiveActive = true;
                        return new SyncExclusiveLease();
                    }
                }

                TimeSpan remaining = timeout - sw.Elapsed;
                if (remaining <= TimeSpan.Zero)
                {
                    throw new TimeoutException("Hết thời gian chờ các thao tác cơ sở dữ liệu hiện tại hoàn tất.");
                }

                await drainTask.WaitAsync(remaining, cancellationToken).ConfigureAwait(false);

                lock (_stateLock)
                {
                    ThrowIfFailClosedLocked();
                    _allReadersDrainedTcs = null;
                    _exclusiveActive = true;
                    return new SyncExclusiveLease();
                }
            }
            catch
            {
                TaskCompletionSource<bool>? logoutCondTcs = null;
                lock (_stateLock)
                {
                    _exclusiveWaiting--;
                    if (_exclusiveWaiting == 0 && !_exclusiveActive)
                    {
                        _sharedGate.Set();
                        logoutCondTcs = PopLogoutConditionWaiterLocked();
                    }

                    if (_activeReaders == 0 && _allReadersDrainedTcs != null && _allReadersDrainedTcs.Task.IsCompleted)
                    {
                        _allReadersDrainedTcs = null;
                    }
                }

                if (mutexAcquired)
                {
                    _exclusiveMutex.Release();
                }

                logoutCondTcs?.TrySetResult(true);
                throw;
            }
        }

        /// <summary>
        /// Lấy khóa độc quyền CSDL cho lời gọi đồng bộ (synchronous) độc lập như CheckpointDatabase / GetLocalDbMd5.
        /// Trên UI thread: fail-fast nếu có Reader/Exclusive đang giữ khóa (không block UI thread bằng GetAwaiter().GetResult()).
        /// Trên background thread: chờ tối đa <paramref name="timeout"/> như AcquireSyncLockAsync.
        /// </summary>
        internal static SyncExclusiveLease AcquireSyncLockSyncSafe(TimeSpan timeout)
        {
            if (IsOnUiThread())
            {
                lock (_stateLock)
                {
                    ThrowIfFailClosedLocked();
                    if (!_exclusiveActive && _exclusiveWaiting == 0 && _activeReaders == 0 && _exclusiveMutex.Wait(0))
                    {
                        _exclusiveWaiting++;
                        _sharedGate.Reset();
                        _exclusiveActive = true;
                        return new SyncExclusiveLease();
                    }

                    throw new DbSyncInProgressException(
                        "Không thể thực hiện checkpoint đồng bộ trực tiếp trên UI thread khi đang có thao tác CSDL khác.");
                }
            }

            return AcquireSyncLockAsync(timeout, CancellationToken.None).GetAwaiter().GetResult();
        }

        internal static void ReleaseSharedLease()
        {
            TaskCompletionSource<bool>? readersTcs = null;
            TaskCompletionSource<bool>? logoutCondTcs = null;
            lock (_stateLock)
            {
                if (_activeReaders > 0)
                    _activeReaders--;

                if (_activeReaders == 0)
                {
                    readersTcs = _allReadersDrainedTcs;
                    _allReadersDrainedTcs = null;
                    logoutCondTcs = PopLogoutConditionWaiterLocked();
                }
            }
            readersTcs?.TrySetResult(true);
            logoutCondTcs?.TrySetResult(true);
        }

        internal static void ReleaseExclusiveLease()
        {
            TaskCompletionSource<bool>? logoutCondTcs = null;
            lock (_stateLock)
            {
                _exclusiveActive = false;
                if (_exclusiveWaiting > 0)
                    _exclusiveWaiting--;

                if (_exclusiveWaiting == 0)
                {
                    _sharedGate.Set();
                    logoutCondTcs = PopLogoutConditionWaiterLocked();
                }
            }

            _exclusiveMutex.Release();
            logoutCondTcs?.TrySetResult(true);
        }

        private static bool IsOnUiThread()
        {
            var app = Application.Current;
            var dispatcher = app?.Dispatcher;
            return dispatcher != null && dispatcher.CheckAccess();
        }
    }
}
