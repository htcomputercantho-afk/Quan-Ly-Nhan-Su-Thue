using System;
using System.Collections.Generic;
using System.Linq;
using Microsoft.EntityFrameworkCore;
using TaxPersonnelManagement.Data;
using TaxPersonnelManagement.Helpers;
using TaxPersonnelManagement.Models;

namespace TaxPersonnelManagement.Services
{
    #region DTOs

    /// <summary>Thông tin tóm tắt một đợt lịch trực (không kèm byte[] PDF để tải danh sách nhanh).</summary>
    public class DutyScheduleSummaryDto
    {
        public int Id { get; set; }
        public string Title { get; set; } = string.Empty;
        public string ScheduleType { get; set; } = "Thứ 7";
        public int? Month { get; set; }
        public int Year { get; set; }
        public DateTime? StartDate { get; set; }
        public DateTime? EndDate { get; set; }
        public string? DocumentNumber { get; set; }
        public DateTime? DocumentDate { get; set; }
        public string? IssuingUnit { get; set; }
        public string? SourceFileName { get; set; }
        public long SourceFileSize { get; set; }
        public bool HasSourceFile => SourceFileSize > 0 || !string.IsNullOrWhiteSpace(SourceFileName);
        public string InputSource { get; set; } = "Manual";
        public string Status { get; set; } = "Draft";
        public string? Note { get; set; }
        public string? CreatedBy { get; set; }
        public DateTime CreatedAt { get; set; }
        public string? ConfirmedBy { get; set; }
        public DateTime? ConfirmedAt { get; set; }

        public int DateCount { get; set; }
        public int PersonnelRowCount { get; set; }
        public int AssignedEntryCount { get; set; }
    }

    /// <summary>DTO ngày trực trong đợt lịch.</summary>
    public class DutyDateDto
    {
        public int Id { get; set; }
        public int DutyScheduleId { get; set; }
        public DateTime Date { get; set; }
        public string DayType { get; set; } = "Thứ 7";
        public string? StartTime { get; set; }
        public string? EndTime { get; set; }
        public int SortOrder { get; set; }
        public string? Note { get; set; }
    }

    /// <summary>DTO lượt trực tại giao điểm (Cán bộ/Nhiệm vụ x Ngày trực).</summary>
    public class DutyScheduleEntryDto
    {
        public int Id { get; set; }
        public int DutyScheduleId { get; set; }
        public int DutyScheduleItemId { get; set; }
        public int DutyDateId { get; set; }
        public bool IsAssigned { get; set; } = true;
        public string? ShiftNote { get; set; }
    }

    /// <summary>DTO một dòng phân công cán bộ &amp; nhiệm vụ kèm các ngày được phân công.</summary>
    public class DutyScheduleItemDto
    {
        public int Id { get; set; }
        public int DutyScheduleId { get; set; }
        public int? PersonnelId { get; set; }
        public string FullName { get; set; } = string.Empty;
        public string? Position { get; set; }
        public string? Department { get; set; }
        public string? DutyContent { get; set; }
        public string MatchStatus { get; set; } = "Manual";
        public int SortOrder { get; set; }
        public string? Note { get; set; }
        public List<DutyScheduleEntryDto> Entries { get; set; } = new();
    }

    /// <summary>DTO chi tiết đầy đủ của một đợt lịch trực (không kèm byte[] PDF trừ khi tải riêng).</summary>
    public class DutyScheduleDetailDto
    {
        public DutyScheduleSummaryDto Schedule { get; set; } = new();
        public List<DutyDateDto> Dates { get; set; } = new();
        public List<DutyScheduleItemDto> Items { get; set; } = new();
    }

    /// <summary>Request tạo mới hoặc cập nhật thông tin đợt lịch trực.</summary>
    public class DutyScheduleUpsertRequest
    {
        public string Title { get; set; } = string.Empty;
        public string ScheduleType { get; set; } = "Thứ 7";
        public int? Month { get; set; }
        public int Year { get; set; } = DateTime.Now.Year;
        public DateTime? StartDate { get; set; }
        public DateTime? EndDate { get; set; }
        public string? DocumentNumber { get; set; }
        public DateTime? DocumentDate { get; set; }
        public string? IssuingUnit { get; set; }
        public string? SourceFileName { get; set; }
        public byte[]? SourceFileData { get; set; }
        public string InputSource { get; set; } = "Manual";
        public string? Note { get; set; }
    }

    /// <summary>Kết quả tra cứu lượt trực theo cán bộ và ngày.</summary>
    public class DutyScheduleLookupRow
    {
        public int ScheduleId { get; set; }
        public string ScheduleTitle { get; set; } = string.Empty;
        public string ScheduleType { get; set; } = string.Empty;
        public string ScheduleStatus { get; set; } = string.Empty;
        public int DutyDateId { get; set; }
        public DateTime Date { get; set; }
        public string DayType { get; set; } = string.Empty;
        public string? StartTime { get; set; }
        public string? EndTime { get; set; }
        public int DutyScheduleItemId { get; set; }
        public int? PersonnelId { get; set; }
        public string FullName { get; set; } = string.Empty;
        public string? Position { get; set; }
        public string? Department { get; set; }
        public string? DutyContent { get; set; }
        public string MatchStatus { get; set; } = string.Empty;
        public string? ShiftNote { get; set; }
    }

    #endregion

    /// <summary>
    /// Service quản lý nghiệp vụ Lịch trực cơ quan (Thứ 7, Ngày lễ, Tết).
    /// Kiểm soát phân quyền RBAC ở tầng nghiệp vụ và đảm bảo tính toàn vẹn dữ liệu qua Transaction.
    /// </summary>
    public static class DutyScheduleService
    {
        private static void EnsurePermission(string permissionCode, string actionName)
        {
            if (!PermissionService.HasPermission(permissionCode))
                throw new UnauthorizedAccessException($"Tài khoản không có quyền thực hiện: {actionName} ({permissionCode}).");
        }

        private static string NormalizeScheduleType(string? scheduleType)
        {
            if (string.IsNullOrWhiteSpace(scheduleType)) return "Thứ 7";
            string s = scheduleType.Trim();
            return s switch
            {
                "Thứ 7" or "Ngày lễ" or "Tết" or "Thứ 7 & Tết" or "Thứ 7 & Ngày lễ" or "Khác" => s,
                _ => s
            };
        }

        private static string NormalizeInputSource(string? inputSource)
        {
            if (string.IsNullOrWhiteSpace(inputSource)) return "Manual";
            return inputSource.Trim() switch
            {
                "Manual" or "PdfDirect" or "PdfOcr" or "PdfAi" => inputSource.Trim(),
                _ => "Manual"
            };
        }

        private static string NormalizeMatchStatus(int? personnelId, string? matchStatus)
        {
            if (!personnelId.HasValue) return "Unmatched";
            if (string.IsNullOrWhiteSpace(matchStatus)) return "Matched";
            return matchStatus.Trim() switch
            {
                "Matched" or "Manual" => matchStatus.Trim(),
                _ => "Matched"
            };
        }

        /// <summary>
        /// Tạo mới một đợt lịch trực (có thể kèm danh sách ngày trực và phân công ban đầu trong cùng 1 transaction).
        /// </summary>
        public static int CreateSchedule(
            DutyScheduleUpsertRequest request,
            List<DutyDateDto>? initialDates = null,
            List<DutyScheduleItemDto>? initialItems = null,
            bool confirmImmediately = false)
        {
            if (request == null) throw new ArgumentNullException(nameof(request));
            if (string.IsNullOrWhiteSpace(request.Title))
                throw new ArgumentException("Tên đợt lịch trực không được để trống.", nameof(request));

            string inputSource = NormalizeInputSource(request.InputSource);
            bool isPdfImport = inputSource != "Manual" || (request.SourceFileData != null && request.SourceFileData.Length > 0);
            if (isPdfImport)
                EnsurePermission(PermissionRegistry.DutySchedule_ImportPdf, "Nhập lịch trực từ PDF");
            else
                EnsurePermission(PermissionRegistry.DutySchedule_Manage, "Tạo đợt lịch trực");

            if (confirmImmediately)
                EnsurePermission(PermissionRegistry.DutySchedule_Manage, "Xác nhận đợt lịch trực");

            using var db = new AppDbContext();
            using var tx = db.Database.BeginTransaction();

            try
            {
                string currentUser = App.CurrentUser?.Username ?? "system";
                DateTime now = DateTime.Now;

                var schedule = new DutySchedule
                {
                    Title = request.Title.Trim(),
                    ScheduleType = NormalizeScheduleType(request.ScheduleType),
                    Month = request.Month,
                    Year = request.Year > 0 ? request.Year : now.Year,
                    StartDate = request.StartDate?.Date,
                    EndDate = request.EndDate?.Date,
                    DocumentNumber = string.IsNullOrWhiteSpace(request.DocumentNumber) ? null : request.DocumentNumber.Trim(),
                    DocumentDate = request.DocumentDate?.Date,
                    IssuingUnit = string.IsNullOrWhiteSpace(request.IssuingUnit) ? null : request.IssuingUnit.Trim(),
                    SourceFileName = string.IsNullOrWhiteSpace(request.SourceFileName) ? null : request.SourceFileName.Trim(),
                    SourceFileData = request.SourceFileData,
                    SourceFileSize = request.SourceFileData?.LongLength ?? 0,
                    InputSource = inputSource,
                    Status = confirmImmediately ? "Confirmed" : "Draft",
                    Note = string.IsNullOrWhiteSpace(request.Note) ? null : request.Note.Trim(),
                    CreatedBy = currentUser,
                    CreatedAt = now,
                    ConfirmedBy = confirmImmediately ? currentUser : null,
                    ConfirmedAt = confirmImmediately ? now : null
                };

                db.DutySchedules.Add(schedule);
                db.SaveChanges();

                // Map giữa DutyDateDto.Id (hoặc Id tạm <= 0 / index) và entity đã lưu để gắn Entry chính xác
                var dateEntityByClientKey = new Dictionary<int, DutyDate>();
                var dateEntityByDateOnly = new Dictionary<DateTime, DutyDate>();

                if (initialDates != null && initialDates.Count > 0)
                {
                    int order = 0;
                    foreach (var d in initialDates)
                    {
                        var dateEntity = new DutyDate
                        {
                            DutyScheduleId = schedule.Id,
                            Date = d.Date.Date,
                            DayType = string.IsNullOrWhiteSpace(d.DayType) ? schedule.ScheduleType : d.DayType.Trim(),
                            StartTime = string.IsNullOrWhiteSpace(d.StartTime) ? null : d.StartTime.Trim(),
                            EndTime = string.IsNullOrWhiteSpace(d.EndTime) ? null : d.EndTime.Trim(),
                            SortOrder = d.SortOrder > 0 ? d.SortOrder : ++order,
                            Note = string.IsNullOrWhiteSpace(d.Note) ? null : d.Note.Trim()
                        };
                        db.DutyDates.Add(dateEntity);
                        if (d.Id != 0 && !dateEntityByClientKey.ContainsKey(d.Id))
                            dateEntityByClientKey[d.Id] = dateEntity;
                        if (!dateEntityByDateOnly.ContainsKey(dateEntity.Date))
                            dateEntityByDateOnly[dateEntity.Date] = dateEntity;
                    }
                    db.SaveChanges();
                }

                if (initialItems != null && initialItems.Count > 0)
                {
                    int itemOrder = 0;
                    foreach (var itemDto in initialItems)
                    {
                        if (string.IsNullOrWhiteSpace(itemDto.FullName))
                            continue;

                        // Không tự động suy đoán PersonnelId; chỉ giữ nguyên nếu người dùng/caller đã xác định rõ
                        var itemEntity = new DutyScheduleItem
                        {
                            DutyScheduleId = schedule.Id,
                            PersonnelId = itemDto.PersonnelId,
                            FullName = itemDto.FullName.Trim(),
                            Position = string.IsNullOrWhiteSpace(itemDto.Position) ? null : itemDto.Position.Trim(),
                            Department = string.IsNullOrWhiteSpace(itemDto.Department) ? null : itemDto.Department.Trim(),
                            DutyContent = string.IsNullOrWhiteSpace(itemDto.DutyContent) ? null : itemDto.DutyContent.Trim(),
                            MatchStatus = NormalizeMatchStatus(itemDto.PersonnelId, itemDto.MatchStatus),
                            SortOrder = itemDto.SortOrder > 0 ? itemDto.SortOrder : ++itemOrder,
                            Note = string.IsNullOrWhiteSpace(itemDto.Note) ? null : itemDto.Note.Trim()
                        };
                        db.DutyScheduleItems.Add(itemEntity);
                        db.SaveChanges();

                        if (itemDto.Entries != null && itemDto.Entries.Count > 0)
                        {
                            var seenDateIds = new HashSet<int>();
                            foreach (var entryDto in itemDto.Entries)
                            {
                                if (!entryDto.IsAssigned) continue;

                                if (!dateEntityByClientKey.TryGetValue(entryDto.DutyDateId, out var targetDate))
                                {
                                    // Không tìm thấy trong danh sách ngày của chính đợt lịch này -> từ chối quan hệ chéo
                                    throw new InvalidOperationException(
                                        $"Ngày trực (Id={entryDto.DutyDateId}) không thuộc đợt lịch trực #{schedule.Id}.");
                                }

                                if (!seenDateIds.Add(targetDate.Id))
                                    continue;

                                db.DutyScheduleEntries.Add(new DutyScheduleEntry
                                {
                                    DutyScheduleId = schedule.Id,
                                    DutyScheduleItemId = itemEntity.Id,
                                    DutyDateId = targetDate.Id,
                                    IsAssigned = true,
                                    ShiftNote = string.IsNullOrWhiteSpace(entryDto.ShiftNote) ? null : entryDto.ShiftNote.Trim()
                                });
                            }
                        }
                    }
                    db.SaveChanges();
                }

                tx.Commit();
                return schedule.Id;
            }
            catch
            {
                tx.Rollback();
                throw;
            }
        }

        /// <summary>Cập nhật thông tin chung của một đợt lịch trực.</summary>
        public static void UpdateScheduleInfo(int scheduleId, DutyScheduleUpsertRequest request, bool replaceSourceFile = false)
        {
            EnsurePermission(PermissionRegistry.DutySchedule_Manage, "Cập nhật thông tin đợt lịch trực");
            if (request == null) throw new ArgumentNullException(nameof(request));
            if (string.IsNullOrWhiteSpace(request.Title))
                throw new ArgumentException("Tên đợt lịch trực không được để trống.", nameof(request));

            using var db = new AppDbContext();
            var schedule = db.DutySchedules.FirstOrDefault(s => s.Id == scheduleId)
                ?? throw new KeyNotFoundException($"Không tìm thấy đợt lịch trực Id={scheduleId}.");

            schedule.Title = request.Title.Trim();
            schedule.ScheduleType = NormalizeScheduleType(request.ScheduleType);
            schedule.Month = request.Month;
            schedule.Year = request.Year > 0 ? request.Year : schedule.Year;
            schedule.StartDate = request.StartDate?.Date;
            schedule.EndDate = request.EndDate?.Date;
            schedule.DocumentNumber = string.IsNullOrWhiteSpace(request.DocumentNumber) ? null : request.DocumentNumber.Trim();
            schedule.DocumentDate = request.DocumentDate?.Date;
            schedule.IssuingUnit = string.IsNullOrWhiteSpace(request.IssuingUnit) ? null : request.IssuingUnit.Trim();
            schedule.Note = string.IsNullOrWhiteSpace(request.Note) ? null : request.Note.Trim();
            schedule.UpdatedAt = DateTime.Now;

            if (replaceSourceFile)
            {
                schedule.SourceFileName = string.IsNullOrWhiteSpace(request.SourceFileName) ? null : request.SourceFileName.Trim();
                schedule.SourceFileData = request.SourceFileData;
                schedule.SourceFileSize = request.SourceFileData?.LongLength ?? 0;
            }

            db.SaveChanges();
        }

        /// <summary>
        /// Lưu danh sách ngày trực (<see cref="DutyDate"/>) cho một đợt lịch trực cụ thể.
        /// Thực hiện đồng bộ an toàn trong transaction; các ngày bị xóa sẽ tự động xóa lượt trực liên quan trong cùng đợt.
        /// </summary>
        public static List<DutyDateDto> SaveDutyDates(int scheduleId, List<DutyDateDto> dates)
        {
            EnsurePermission(PermissionRegistry.DutySchedule_Manage, "Lưu danh sách ngày trực");
            if (dates == null) throw new ArgumentNullException(nameof(dates));

            using var db = new AppDbContext();
            using var tx = db.Database.BeginTransaction();

            try
            {
                var schedule = db.DutySchedules.FirstOrDefault(s => s.Id == scheduleId)
                    ?? throw new KeyNotFoundException($"Không tìm thấy đợt lịch trực Id={scheduleId}.");

                var existingDates = db.DutyDates
                    .Where(d => d.DutyScheduleId == scheduleId)
                    .ToList();

                // Chỉ chấp nhận các Id thực sự thuộc scheduleId này (chống quan hệ chéo)
                var incomingIds = dates.Where(d => d.Id > 0).Select(d => d.Id).ToHashSet();
                foreach (var incId in incomingIds)
                {
                    if (!existingDates.Any(e => e.Id == incId))
                        throw new InvalidOperationException($"Ngày trực Id={incId} không thuộc đợt lịch trực #{scheduleId}.");
                }

                // Xóa các ngày không còn trong danh sách (kèm Entries của ngày đó trong cùng đợt)
                var toDelete = existingDates.Where(e => !incomingIds.Contains(e.Id)).ToList();
                if (toDelete.Count > 0)
                {
                    var deleteDateIds = toDelete.Select(x => x.Id).ToList();
                    var entriesToRemove = db.DutyScheduleEntries
                        .Where(e => e.DutyScheduleId == scheduleId && deleteDateIds.Contains(e.DutyDateId))
                        .ToList();
                    if (entriesToRemove.Count > 0)
                        db.DutyScheduleEntries.RemoveRange(entriesToRemove);

                    db.DutyDates.RemoveRange(toDelete);
                }

                int order = 0;
                foreach (var dto in dates)
                {
                    order++;
                    if (dto.Id > 0)
                    {
                        var existing = existingDates.First(e => e.Id == dto.Id);
                        existing.Date = dto.Date.Date;
                        existing.DayType = string.IsNullOrWhiteSpace(dto.DayType) ? schedule.ScheduleType : dto.DayType.Trim();
                        existing.StartTime = string.IsNullOrWhiteSpace(dto.StartTime) ? null : dto.StartTime.Trim();
                        existing.EndTime = string.IsNullOrWhiteSpace(dto.EndTime) ? null : dto.EndTime.Trim();
                        existing.SortOrder = dto.SortOrder > 0 ? dto.SortOrder : order;
                        existing.Note = string.IsNullOrWhiteSpace(dto.Note) ? null : dto.Note.Trim();
                    }
                    else
                    {
                        db.DutyDates.Add(new DutyDate
                        {
                            DutyScheduleId = scheduleId,
                            Date = dto.Date.Date,
                            DayType = string.IsNullOrWhiteSpace(dto.DayType) ? schedule.ScheduleType : dto.DayType.Trim(),
                            StartTime = string.IsNullOrWhiteSpace(dto.StartTime) ? null : dto.StartTime.Trim(),
                            EndTime = string.IsNullOrWhiteSpace(dto.EndTime) ? null : dto.EndTime.Trim(),
                            SortOrder = dto.SortOrder > 0 ? dto.SortOrder : order,
                            Note = string.IsNullOrWhiteSpace(dto.Note) ? null : dto.Note.Trim()
                        });
                    }
                }

                schedule.UpdatedAt = DateTime.Now;
                db.SaveChanges();
                tx.Commit();

                return db.DutyDates
                    .AsNoTracking()
                    .Where(d => d.DutyScheduleId == scheduleId)
                    .OrderBy(d => d.SortOrder)
                    .ThenBy(d => d.Date)
                    .Select(d => new DutyDateDto
                    {
                        Id = d.Id,
                        DutyScheduleId = d.DutyScheduleId,
                        Date = d.Date,
                        DayType = d.DayType,
                        StartTime = d.StartTime,
                        EndTime = d.EndTime,
                        SortOrder = d.SortOrder,
                        Note = d.Note
                    })
                    .ToList();
            }
            catch
            {
                tx.Rollback();
                throw;
            }
        }

        /// <summary>
        /// Lưu toàn bộ danh sách phân công (<see cref="DutyScheduleItem"/> và <see cref="DutyScheduleEntry"/>) của một đợt lịch trực.
        /// Đảm bảo mọi Entry chỉ tham chiếu đến Item và Date thuộc CÙNG <paramref name="scheduleId"/>.
        /// Không tự động gộp hay loại bỏ các dòng trùng người nếu nghiệp vụ phân nhiều nhiệm vụ.
        /// </summary>
        public static void SaveAssignments(int scheduleId, List<DutyScheduleItemDto> items)
        {
            EnsurePermission(PermissionRegistry.DutySchedule_Manage, "Lưu danh sách phân công lịch trực");
            if (items == null) throw new ArgumentNullException(nameof(items));

            using var db = new AppDbContext();
            using var tx = db.Database.BeginTransaction();

            try
            {
                var schedule = db.DutySchedules.FirstOrDefault(s => s.Id == scheduleId)
                    ?? throw new KeyNotFoundException($"Không tìm thấy đợt lịch trực Id={scheduleId}.");

                // Lấy tập DutyDateId hợp lệ thuộc CÙNG scheduleId để chặn tuyệt đối quan hệ chéo
                var validDateIds = db.DutyDates
                    .Where(d => d.DutyScheduleId == scheduleId)
                    .Select(d => d.Id)
                    .ToHashSet();

                // Xác thực trước toàn bộ Entries
                foreach (var itemDto in items)
                {
                    if (itemDto.Entries == null) continue;
                    foreach (var entryDto in itemDto.Entries)
                    {
                        if (!entryDto.IsAssigned) continue;
                        if (!validDateIds.Contains(entryDto.DutyDateId))
                        {
                            throw new InvalidOperationException(
                                $"Không thể gán ngày trực Id={entryDto.DutyDateId} vì không thuộc đợt lịch trực #{scheduleId}.");
                        }
                    }
                }

                // Kiểm tra nếu có Item.Id > 0 thì phải thuộc đúng scheduleId
                var existingItemIds = db.DutyScheduleItems
                    .Where(i => i.DutyScheduleId == scheduleId)
                    .Select(i => i.Id)
                    .ToHashSet();
                foreach (var itemDto in items.Where(i => i.Id > 0))
                {
                    if (!existingItemIds.Contains(itemDto.Id))
                    {
                        throw new InvalidOperationException(
                            $"Dòng phân công Id={itemDto.Id} không thuộc đợt lịch trực #{scheduleId}.");
                    }
                }

                // Xóa phân công cũ của đợt lịch này và ghi lại theo đúng thứ tự người dùng xác nhận
                var oldEntries = db.DutyScheduleEntries.Where(e => e.DutyScheduleId == scheduleId).ToList();
                if (oldEntries.Count > 0)
                    db.DutyScheduleEntries.RemoveRange(oldEntries);

                var oldItems = db.DutyScheduleItems.Where(i => i.DutyScheduleId == scheduleId).ToList();
                if (oldItems.Count > 0)
                    db.DutyScheduleItems.RemoveRange(oldItems);

                db.SaveChanges();

                int order = 0;
                foreach (var itemDto in items)
                {
                    if (string.IsNullOrWhiteSpace(itemDto.FullName))
                        continue;

                    order++;
                    var newItem = new DutyScheduleItem
                    {
                        DutyScheduleId = scheduleId,
                        PersonnelId = itemDto.PersonnelId,
                        FullName = itemDto.FullName.Trim(),
                        Position = string.IsNullOrWhiteSpace(itemDto.Position) ? null : itemDto.Position.Trim(),
                        Department = string.IsNullOrWhiteSpace(itemDto.Department) ? null : itemDto.Department.Trim(),
                        DutyContent = string.IsNullOrWhiteSpace(itemDto.DutyContent) ? null : itemDto.DutyContent.Trim(),
                        MatchStatus = NormalizeMatchStatus(itemDto.PersonnelId, itemDto.MatchStatus),
                        SortOrder = itemDto.SortOrder > 0 ? itemDto.SortOrder : order,
                        Note = string.IsNullOrWhiteSpace(itemDto.Note) ? null : itemDto.Note.Trim()
                    };

                    db.DutyScheduleItems.Add(newItem);
                    db.SaveChanges();

                    if (itemDto.Entries != null && itemDto.Entries.Count > 0)
                    {
                        var seenDateIds = new HashSet<int>();
                        foreach (var entryDto in itemDto.Entries)
                        {
                            if (!entryDto.IsAssigned) continue;
                            if (!seenDateIds.Add(entryDto.DutyDateId)) continue;

                            db.DutyScheduleEntries.Add(new DutyScheduleEntry
                            {
                                DutyScheduleId = scheduleId,
                                DutyScheduleItemId = newItem.Id,
                                DutyDateId = entryDto.DutyDateId,
                                IsAssigned = true,
                                ShiftNote = string.IsNullOrWhiteSpace(entryDto.ShiftNote) ? null : entryDto.ShiftNote.Trim()
                            });
                        }
                    }
                }

                schedule.UpdatedAt = DateTime.Now;
                db.SaveChanges();
                tx.Commit();
            }
            catch
            {
                tx.Rollback();
                throw;
            }
        }

        /// <summary>Xác nhận chính thức đợt lịch trực (Draft -> Confirmed).</summary>
        public static void ConfirmSchedule(int scheduleId)
        {
            EnsurePermission(PermissionRegistry.DutySchedule_Manage, "Xác nhận đợt lịch trực");

            using var db = new AppDbContext();
            var schedule = db.DutySchedules.FirstOrDefault(s => s.Id == scheduleId)
                ?? throw new KeyNotFoundException($"Không tìm thấy đợt lịch trực Id={scheduleId}.");

            bool hasDates = db.DutyDates.Any(d => d.DutyScheduleId == scheduleId);
            if (!hasDates)
                throw new InvalidOperationException("Đợt lịch trực phải có ít nhất 1 ngày trực trước khi xác nhận.");

            schedule.Status = "Confirmed";
            schedule.ConfirmedBy = App.CurrentUser?.Username ?? "system";
            schedule.ConfirmedAt = DateTime.Now;
            schedule.UpdatedAt = DateTime.Now;

            db.SaveChanges();
        }

        /// <summary>Chuyển đợt lịch trực về trạng thái Nháp (Draft) để chỉnh sửa lại.</summary>
        public static void ReopenAsDraft(int scheduleId)
        {
            EnsurePermission(PermissionRegistry.DutySchedule_Manage, "Mở khóa chỉnh sửa đợt lịch trực");

            using var db = new AppDbContext();
            var schedule = db.DutySchedules.FirstOrDefault(s => s.Id == scheduleId)
                ?? throw new KeyNotFoundException($"Không tìm thấy đợt lịch trực Id={scheduleId}.");

            schedule.Status = "Draft";
            schedule.UpdatedAt = DateTime.Now;
            db.SaveChanges();
        }

        /// <summary>Lấy danh sách đợt lịch trực theo bộ lọc (không tải byte[] PDF để đảm bảo hiệu năng).</summary>
        public static List<DutyScheduleSummaryDto> GetSchedules(
            int? year = null,
            string? scheduleType = null,
            string? status = null,
            string? keyword = null)
        {
            EnsurePermission(PermissionRegistry.Menu_DutySchedule, "Xem danh sách lịch trực cơ quan");

            using var db = new AppDbContext();
            var query = db.DutySchedules.AsNoTracking().AsQueryable();

            if (year.HasValue && year.Value > 0)
                query = query.Where(s => s.Year == year.Value);

            if (!string.IsNullOrWhiteSpace(scheduleType) && scheduleType != "Tất cả")
                query = query.Where(s => s.ScheduleType == scheduleType || s.ScheduleType.Contains(scheduleType));

            if (!string.IsNullOrWhiteSpace(status) && status != "Tất cả")
                query = query.Where(s => s.Status == status);

            var list = query
                .Select(s => new DutyScheduleSummaryDto
                {
                    Id = s.Id,
                    Title = s.Title,
                    ScheduleType = s.ScheduleType,
                    Month = s.Month,
                    Year = s.Year,
                    StartDate = s.StartDate,
                    EndDate = s.EndDate,
                    DocumentNumber = s.DocumentNumber,
                    DocumentDate = s.DocumentDate,
                    IssuingUnit = s.IssuingUnit,
                    SourceFileName = s.SourceFileName,
                    SourceFileSize = s.SourceFileSize,
                    InputSource = s.InputSource,
                    Status = s.Status,
                    Note = s.Note,
                    CreatedBy = s.CreatedBy,
                    CreatedAt = s.CreatedAt,
                    ConfirmedBy = s.ConfirmedBy,
                    ConfirmedAt = s.ConfirmedAt,
                    DateCount = s.DutyDates.Count(),
                    PersonnelRowCount = s.Items.Count(),
                    AssignedEntryCount = s.Entries.Count(e => e.IsAssigned)
                })
                .AsEnumerable()
                .OrderByDescending(s => s.Year)
                .ThenByDescending(s => s.Month ?? 0)
                .ThenByDescending(s => s.CreatedAt)
                .ThenByDescending(s => s.Id)
                .ToList();

            if (!string.IsNullOrWhiteSpace(keyword))
            {
                string kw = keyword.Trim();
                list = list.Where(s =>
                    SearchHelper.IsMatch(s.Title, kw) ||
                    SearchHelper.IsMatch(s.DocumentNumber, kw) ||
                    SearchHelper.IsMatch(s.IssuingUnit, kw) ||
                    SearchHelper.IsMatch(s.SourceFileName, kw))
                    .ToList();
            }

            return list;
        }

        /// <summary>Lấy chi tiết đầy đủ một đợt lịch trực (ngày trực, dòng phân công và lượt trực).</summary>
        public static DutyScheduleDetailDto? GetScheduleDetail(int scheduleId)
        {
            EnsurePermission(PermissionRegistry.Menu_DutySchedule, "Xem chi tiết lịch trực cơ quan");

            using var db = new AppDbContext();
            var summary = db.DutySchedules
                .AsNoTracking()
                .Where(s => s.Id == scheduleId)
                .Select(s => new DutyScheduleSummaryDto
                {
                    Id = s.Id,
                    Title = s.Title,
                    ScheduleType = s.ScheduleType,
                    Month = s.Month,
                    Year = s.Year,
                    StartDate = s.StartDate,
                    EndDate = s.EndDate,
                    DocumentNumber = s.DocumentNumber,
                    DocumentDate = s.DocumentDate,
                    IssuingUnit = s.IssuingUnit,
                    SourceFileName = s.SourceFileName,
                    SourceFileSize = s.SourceFileSize,
                    InputSource = s.InputSource,
                    Status = s.Status,
                    Note = s.Note,
                    CreatedBy = s.CreatedBy,
                    CreatedAt = s.CreatedAt,
                    ConfirmedBy = s.ConfirmedBy,
                    ConfirmedAt = s.ConfirmedAt
                })
                .FirstOrDefault();

            if (summary == null) return null;

            var dates = db.DutyDates
                .AsNoTracking()
                .Where(d => d.DutyScheduleId == scheduleId)
                .OrderBy(d => d.SortOrder)
                .ThenBy(d => d.Date)
                .Select(d => new DutyDateDto
                {
                    Id = d.Id,
                    DutyScheduleId = d.DutyScheduleId,
                    Date = d.Date,
                    DayType = d.DayType,
                    StartTime = d.StartTime,
                    EndTime = d.EndTime,
                    SortOrder = d.SortOrder,
                    Note = d.Note
                })
                .ToList();

            var entriesByItem = db.DutyScheduleEntries
                .AsNoTracking()
                .Where(e => e.DutyScheduleId == scheduleId)
                .Select(e => new DutyScheduleEntryDto
                {
                    Id = e.Id,
                    DutyScheduleId = e.DutyScheduleId,
                    DutyScheduleItemId = e.DutyScheduleItemId,
                    DutyDateId = e.DutyDateId,
                    IsAssigned = e.IsAssigned,
                    ShiftNote = e.ShiftNote
                })
                .ToList()
                .GroupBy(e => e.DutyScheduleItemId)
                .ToDictionary(g => g.Key, g => g.ToList());

            var items = db.DutyScheduleItems
                .AsNoTracking()
                .Where(i => i.DutyScheduleId == scheduleId)
                .OrderBy(i => i.SortOrder)
                .ThenBy(i => i.Id)
                .Select(i => new DutyScheduleItemDto
                {
                    Id = i.Id,
                    DutyScheduleId = i.DutyScheduleId,
                    PersonnelId = i.PersonnelId,
                    FullName = i.FullName,
                    Position = i.Position,
                    Department = i.Department,
                    DutyContent = i.DutyContent,
                    MatchStatus = i.MatchStatus,
                    SortOrder = i.SortOrder,
                    Note = i.Note
                })
                .ToList();

            foreach (var item in items)
            {
                if (entriesByItem.TryGetValue(item.Id, out var itemEntries))
                    item.Entries = itemEntries;
            }

            summary.DateCount = dates.Count;
            summary.PersonnelRowCount = items.Count;
            summary.AssignedEntryCount = items.Sum(i => i.Entries.Count(e => e.IsAssigned));

            return new DutyScheduleDetailDto
            {
                Schedule = summary,
                Dates = dates,
                Items = items
            };
        }

        /// <summary>Tải nội dung file PDF gốc của đợt lịch trực theo yêu cầu (on-demand).</summary>
        public static byte[]? LoadSourceFileData(int scheduleId)
        {
            EnsurePermission(PermissionRegistry.Menu_DutySchedule, "Xem file PDF gốc lịch trực");

            using var db = new AppDbContext();
            return db.DutySchedules
                .AsNoTracking()
                .Where(s => s.Id == scheduleId)
                .Select(s => s.SourceFileData)
                .FirstOrDefault();
        }

        /// <summary>
        /// Xóa một đợt lịch trực theo quy tắc nghiệp vụ:
        /// - Chỉ tài khoản có quyền <see cref="PermissionRegistry.DutySchedule_Manage"/> mới được xóa.
        /// - Đợt lịch đã xác nhận (<c>Confirmed</c>) chỉ được xóa khi <paramref name="allowDeleteConfirmed"/> = true.
        /// - Xóa toàn bộ Entries, Items, Dates và Schedule trong một transaction.
        /// </summary>
        public static void DeleteSchedule(int scheduleId, bool allowDeleteConfirmed = false)
        {
            EnsurePermission(PermissionRegistry.DutySchedule_Manage, "Xóa đợt lịch trực");

            using var db = new AppDbContext();
            using var tx = db.Database.BeginTransaction();

            try
            {
                var schedule = db.DutySchedules.FirstOrDefault(s => s.Id == scheduleId)
                    ?? throw new KeyNotFoundException($"Không tìm thấy đợt lịch trực Id={scheduleId}.");

                if (schedule.Status == "Confirmed" && !allowDeleteConfirmed)
                {
                    throw new InvalidOperationException(
                        "Đợt lịch trực đã được xác nhận chính thức. Vui lòng xác nhận lại thao tác xóa hoặc mở lại trạng thái Nháp trước khi xóa.");
                }

                var entries = db.DutyScheduleEntries.Where(e => e.DutyScheduleId == scheduleId).ToList();
                if (entries.Count > 0) db.DutyScheduleEntries.RemoveRange(entries);

                var items = db.DutyScheduleItems.Where(i => i.DutyScheduleId == scheduleId).ToList();
                if (items.Count > 0) db.DutyScheduleItems.RemoveRange(items);

                var dates = db.DutyDates.Where(d => d.DutyScheduleId == scheduleId).ToList();
                if (dates.Count > 0) db.DutyDates.RemoveRange(dates);

                db.DutySchedules.Remove(schedule);
                db.SaveChanges();
                tx.Commit();
            }
            catch
            {
                tx.Rollback();
                throw;
            }
        }

        /// <summary>Tra cứu các lượt trực theo cán bộ, bộ phận, loại lịch hoặc khoảng thời gian.</summary>
        public static List<DutyScheduleLookupRow> SearchAssignments(
            int? personnelId = null,
            string? keyword = null,
            string? department = null,
            string? scheduleType = null,
            DateTime? fromDate = null,
            DateTime? toDate = null,
            bool confirmedOnly = true)
        {
            EnsurePermission(PermissionRegistry.Menu_DutySchedule, "Tra cứu lịch trực cơ quan");

            using var db = new AppDbContext();
            var query = from e in db.DutyScheduleEntries.AsNoTracking()
                        join s in db.DutySchedules.AsNoTracking() on e.DutyScheduleId equals s.Id
                        join d in db.DutyDates.AsNoTracking() on new { e.DutyDateId, e.DutyScheduleId } equals new { DutyDateId = d.Id, d.DutyScheduleId }
                        join i in db.DutyScheduleItems.AsNoTracking() on new { e.DutyScheduleItemId, e.DutyScheduleId } equals new { DutyScheduleItemId = i.Id, i.DutyScheduleId }
                        where e.IsAssigned
                        select new DutyScheduleLookupRow
                        {
                            ScheduleId = s.Id,
                            ScheduleTitle = s.Title,
                            ScheduleType = s.ScheduleType,
                            ScheduleStatus = s.Status,
                            DutyDateId = d.Id,
                            Date = d.Date,
                            DayType = d.DayType,
                            StartTime = d.StartTime,
                            EndTime = d.EndTime,
                            DutyScheduleItemId = i.Id,
                            PersonnelId = i.PersonnelId,
                            FullName = i.FullName,
                            Position = i.Position,
                            Department = i.Department,
                            DutyContent = i.DutyContent,
                            MatchStatus = i.MatchStatus,
                            ShiftNote = e.ShiftNote
                        };

            if (confirmedOnly)
                query = query.Where(x => x.ScheduleStatus == "Confirmed");

            if (personnelId.HasValue)
                query = query.Where(x => x.PersonnelId == personnelId.Value);

            if (!string.IsNullOrWhiteSpace(scheduleType) && scheduleType != "Tất cả")
                query = query.Where(x => x.ScheduleType == scheduleType || x.ScheduleType.Contains(scheduleType));

            if (!string.IsNullOrWhiteSpace(department) && department != "Tất cả bộ phận")
                query = query.Where(x => x.Department == department);

            if (fromDate.HasValue)
            {
                var f = fromDate.Value.Date;
                query = query.Where(x => x.Date >= f);
            }

            if (toDate.HasValue)
            {
                var t = toDate.Value.Date;
                query = query.Where(x => x.Date <= t);
            }

            var results = query
                .OrderByDescending(x => x.Date)
                .ThenBy(x => x.FullName)
                .ToList();

            if (!string.IsNullOrWhiteSpace(keyword))
            {
                string kw = keyword.Trim();
                results = results.Where(r =>
                    SearchHelper.IsMatch(r.FullName, kw) ||
                    SearchHelper.IsMatch(r.DutyContent, kw) ||
                    SearchHelper.IsMatch(r.ScheduleTitle, kw) ||
                    SearchHelper.IsMatch(r.Department, kw))
                    .ToList();
            }

            return results;
        }
    }
}
