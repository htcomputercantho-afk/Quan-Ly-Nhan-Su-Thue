using Microsoft.EntityFrameworkCore;
using Microsoft.EntityFrameworkCore.Diagnostics;
using System.Data.Common;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using TaxPersonnelManagement.Models;
using TaxPersonnelManagement.Services;



namespace TaxPersonnelManagement.Data

{

    /// <summary>

    /// Lớp ngữ cảnh cơ sở dữ liệu chính của ứng dụng.

    /// Kế thừa từ DbContext của Entity Framework Core để quản lý kết nối và ánh xạ các model (lớp) với các bảng trong cơ sở dữ liệu SQLite.

    /// </summary>

    public class AppDbContext : DbContext
    {
        private static readonly SqliteBusyTimeoutInterceptor _busyTimeoutInterceptor = new();
        private readonly DbAccessLease _syncLease;

        public AppDbContext()
        {
            _syncLease = DbSyncCoordinator.AcquireDbAccess();
        }

        internal AppDbContext(Action? postAcquireHookForTest)
        {
            _syncLease = DbSyncCoordinator.AcquireDbAccess();
            try
            {
                postAcquireHookForTest?.Invoke();
            }
            catch
            {
                _syncLease.Dispose();
                throw;
            }
        }

        private sealed class SqliteBusyTimeoutInterceptor : DbConnectionInterceptor
        {
            public override void ConnectionOpened(DbConnection connection, ConnectionEndEventData eventData)
            {
                ApplyBusyTimeout(connection);
                base.ConnectionOpened(connection, eventData);
            }

            public override async Task ConnectionOpenedAsync(
                DbConnection connection,
                ConnectionEndEventData eventData,
                CancellationToken cancellationToken = default)
            {
                await ApplyBusyTimeoutAsync(connection, cancellationToken).ConfigureAwait(false);
                await base.ConnectionOpenedAsync(connection, eventData, cancellationToken).ConfigureAwait(false);
            }

            private static void ApplyBusyTimeout(DbConnection connection)
            {
                using var cmd = connection.CreateCommand();
                cmd.CommandText = "PRAGMA busy_timeout = 5000;";
                cmd.ExecuteNonQuery();
            }

            private static async Task ApplyBusyTimeoutAsync(DbConnection connection, CancellationToken cancellationToken)
            {
                await using var cmd = connection.CreateCommand();
                cmd.CommandText = "PRAGMA busy_timeout = 5000;";
                await cmd.ExecuteNonQueryAsync(cancellationToken).ConfigureAwait(false);
            }
        }

        // Danh sách các bảng (DbSet) trong Cơ sở dữ liệu

        public DbSet<Role> Roles { get; set; }                           // Bảng vai trò và phân quyền (RBAC)

        public DbSet<User> Users { get; set; }                           // Bảng người dùng hệ thống (tài khoản đăng nhập)

        public DbSet<Personnel> Personnel { get; set; }                  // Bảng hồ sơ công chức/viên chức

        public DbSet<Department> Departments { get; set; }               // Bảng danh mục phòng ban

        public DbSet<Position> Positions { get; set; }                   // Bảng danh mục chức vụ

        public DbSet<Rank> Ranks { get; set; }                           // Bảng danh mục ngạch (ví dụ: Chuyên viên chính)

        public DbSet<SalaryRecord> SalaryRecords { get; set; }           // Bảng lịch sử quá trình lương

        public DbSet<LeaveHistory> LeaveHistories { get; set; }          // Bảng lịch sử nghỉ phép/công tác

        public DbSet<RankSalarySpec> RankSalarySpecs { get; set; }       // Bảng cấu hình hệ số lương theo ngạch/bậc

        public DbSet<SalaryDelayReason> SalaryDelayReasons { get; set; } // Bảng danh mục lý do chậm nâng lương

        public DbSet<DisciplineType> DisciplineTypes { get; set; }       // Bảng danh mục các loại kỷ luật

        public DbSet<IncomeRecord> IncomeRecords { get; set; }           // Bảng ghi nhận tổng thu nhập hàng tháng/năm

        public DbSet<PublicHoliday> PublicHolidays { get; set; }         // Bảng danh mục ngày nghỉ lễ

        public DbSet<EvaluationRecord> EvaluationRecords { get; set; }   // Bảng ghi nhận xếp loại năm

        public DbSet<TrainingClass> TrainingClasses { get; set; }        // Bảng danh mục lớp học/hội nghị đào tạo bồi dưỡng

        public DbSet<PersonnelTraining> PersonnelTrainings { get; set; }  // Bảng học viên tham gia lớp đào tạo bồi dưỡng

        public DbSet<PlanningRecord> PlanningRecords { get; set; }        // Bảng lưu thông tin quy hoạch cán bộ

        public DbSet<PlanningTerm> PlanningTerms { get; set; }            // Bảng lưu danh mục nhiệm kỳ quy hoạch

        public DbSet<PlanningPosition> PlanningPositions { get; set; }    // Bảng danh mục chức danh quy hoạch (tách biệt với Positions)

        public DbSet<PersonnelDegree> PersonnelDegrees { get; set; }      // Bảng lưu danh sách văn bằng, chứng chỉ của cán bộ

        public DbSet<RotationRecord> RotationRecords { get; set; }         // Bảng lưu thông tin luân chuyển, điều động cán bộ

        public DbSet<DutyAssignmentRecord> DutyAssignmentRecords { get; set; } // Bảng lưu file PDF phân công nhiệm vụ theo Tổ và tháng
        public DbSet<DutySchedule> DutySchedules { get; set; }                 // Bảng đợt lịch trực cơ quan (Thứ 7, Lễ, Tết)
        public DbSet<DutyDate> DutyDates { get; set; }                         // Bảng ngày trực cụ thể trong đợt lịch trực
        public DbSet<DutyScheduleItem> DutyScheduleItems { get; set; }         // Bảng dòng phân công cán bộ & nhiệm vụ trong đợt trực
        public DbSet<DutyScheduleEntry> DutyScheduleEntries { get; set; }      // Bảng lượt trực theo ngày (Item x Date trong cùng DutySchedule)

        public DbSet<WorkHistoryRecord> WorkHistoryRecords { get; set; }       // Bảng quá trình công tác chi tiết theo giai đoạn

        public DbSet<WorkHistorySuggestion> WorkHistorySuggestions { get; set; } // Bảng gợi ý độc lập cho quá trình công tác (Bộ phận, Cơ quan)





        /// <summary>

        /// Phương thức cấu hình cơ sở dữ liệu khi ứng dụng khởi chạy.

        /// Sử dụng cơ sở dữ liệu SQLite cục bộ được lưu trong file 'tax_personnel.db' cùng thư mục chạy ứng dụng.

        /// </summary>

        protected override void OnConfiguring(DbContextOptionsBuilder optionsBuilder)
        {
            DbSyncCoordinator.ThrowIfFailClosed();
            // Thiết lập đường dẫn tới file SQLite cục bộ và áp dụng busy_timeout trên mọi kết nối vật lý
            string dbPath = Path.Combine(System.AppContext.BaseDirectory, "tax_personnel.db");
            optionsBuilder.UseSqlite($"Data Source={dbPath};Default Timeout=5");
            optionsBuilder.AddInterceptors(_busyTimeoutInterceptor);
        }



        /// <summary>

        /// Phương thức cấu hình Model khi khởi tạo CSDL lần đầu, dùng để Seed (khởi tạo) dữ liệu mặc định.

        /// </summary>

        protected override void OnModelCreating(ModelBuilder modelBuilder)

        {

            base.OnModelCreating(modelBuilder);



            // Khởi tạo vai trò Quản trị viên mặc định

            modelBuilder.Entity<Role>().HasData(new Role

            {

                Id = 1,

                Name = "Quản trị viên",

                Description = "Toàn quyền quản trị hệ thống và tất cả các phân hệ",

                PermissionsJson = "[\"*\"]",

                IsSystem = true,

                CreatedAt = new DateTime(2026, 1, 1)

            });



            // Khởi tạo tài khoản Quản trị viên (Admin) mặc định khi tạo CSDL mới

            modelBuilder.Entity<User>().HasData(new User

            {

                Id = 1,

                Username = "admin",

                PasswordHash = "admin", // Trong thực tế, mật khẩu cần được băm (hash) để bảo mật!

                FullName = "Administrator",

                Role = UserRole.Admin,   // Quyền Quản trị viên có toàn quyền truy cập

                RoleId = 1

            });

            // Cấu hình quan hệ chặt chẽ cho module Lịch trực cơ quan (chống quan hệ chéo giữa các đợt lịch)
            modelBuilder.Entity<DutyDate>(entity =>
            {
                entity.HasAlternateKey(d => new { d.Id, d.DutyScheduleId });
                entity.HasOne(d => d.DutySchedule)
                      .WithMany(s => s.DutyDates)
                      .HasForeignKey(d => d.DutyScheduleId)
                      .OnDelete(DeleteBehavior.Cascade);
                entity.HasIndex(d => new { d.DutyScheduleId, d.Date });
            });

            modelBuilder.Entity<DutyScheduleItem>(entity =>
            {
                entity.HasAlternateKey(i => new { i.Id, i.DutyScheduleId });
                entity.HasOne(i => i.DutySchedule)
                      .WithMany(s => s.Items)
                      .HasForeignKey(i => i.DutyScheduleId)
                      .OnDelete(DeleteBehavior.Cascade);
                entity.HasOne(i => i.Personnel)
                      .WithMany()
                      .HasForeignKey(i => i.PersonnelId)
                      .OnDelete(DeleteBehavior.SetNull);
                entity.HasIndex(i => i.DutyScheduleId);
                entity.HasIndex(i => i.PersonnelId);
            });

            modelBuilder.Entity<DutyScheduleEntry>(entity =>
            {
                entity.HasOne(e => e.DutySchedule)
                      .WithMany(s => s.Entries)
                      .HasForeignKey(e => e.DutyScheduleId)
                      .OnDelete(DeleteBehavior.Cascade);

                entity.HasOne(e => e.DutyScheduleItem)
                      .WithMany(i => i.Entries)
                      .HasForeignKey(e => new { e.DutyScheduleItemId, e.DutyScheduleId })
                      .HasPrincipalKey(i => new { i.Id, i.DutyScheduleId })
                      .OnDelete(DeleteBehavior.Cascade);

                entity.HasOne(e => e.DutyDate)
                      .WithMany(d => d.Entries)
                      .HasForeignKey(e => new { e.DutyDateId, e.DutyScheduleId })
                      .HasPrincipalKey(d => new { d.Id, d.DutyScheduleId })
                      .OnDelete(DeleteBehavior.Cascade);

                entity.HasIndex(e => new { e.DutyScheduleItemId, e.DutyDateId }).IsUnique();
                entity.HasIndex(e => new { e.DutyScheduleId, e.DutyDateId });
            });

        }



        /// <summary>
        /// Tự động đánh dấu CSDL đã có thay đổi (IsDataDirty = true, tăng DataVersion) khi SaveChanges lưu thành công ít nhất 1 dòng.
        /// Ghi đè SaveChanges(bool) để tránh gọi MarkDataDirty hai lần.
        /// </summary>
        public override int SaveChanges(bool acceptAllChangesOnSuccess)
        {
            DbSyncCoordinator.ThrowIfFailClosed();
            int result = base.SaveChanges(acceptAllChangesOnSuccess);
            if (result > 0)
            {
                App.MarkDataDirty();
            }
            return result;
        }

        /// <summary>
        /// Tự động đánh dấu CSDL đã có thay đổi (IsDataDirty = true, tăng DataVersion) khi SaveChangesAsync lưu thành công ít nhất 1 dòng.
        /// Ghi đè SaveChangesAsync(bool, CancellationToken) để tránh gọi MarkDataDirty hai lần.
        /// </summary>
        public override async Task<int> SaveChangesAsync(
            bool acceptAllChangesOnSuccess,
            CancellationToken cancellationToken = default)
        {
            DbSyncCoordinator.ThrowIfFailClosed();
            int result = await base.SaveChangesAsync(acceptAllChangesOnSuccess, cancellationToken).ConfigureAwait(false);
            if (result > 0)
            {
                App.MarkDataDirty();
            }
            return result;
        }

        public override void Dispose()
        {
            try
            {
                base.Dispose();
            }
            finally
            {
                _syncLease.Dispose();
            }
        }

        public override async ValueTask DisposeAsync()
        {
            try
            {
                await base.DisposeAsync().ConfigureAwait(false);
            }
            finally
            {
                _syncLease.Dispose();
            }
        }

    }

}

