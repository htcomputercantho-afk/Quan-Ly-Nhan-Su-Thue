using System;
using System.Collections.Generic;
using System.ComponentModel.DataAnnotations;
using System.ComponentModel.DataAnnotations.Schema;

namespace TaxPersonnelManagement.Models
{
    /// <summary>
    /// Đợt lịch trực cơ quan (trực thứ 7, ngày lễ, Tết...).
    /// Lưu thông tin chung của đợt trực và file PDF thông báo gốc (nếu nhập từ PDF).
    /// </summary>
    public class DutySchedule
    {
        [Key]
        public int Id { get; set; }

        [Required]
        [MaxLength(300)]
        public string Title { get; set; } = string.Empty; // Tên đợt lịch trực

        [Required]
        [MaxLength(50)]
        public string ScheduleType { get; set; } = "Thứ 7"; // "Thứ 7", "Ngày lễ", "Tết", "Khác"

        public int? Month { get; set; } // Tháng áp dụng (nếu có)

        public int Year { get; set; } = DateTime.Now.Year; // Năm áp dụng

        public DateTime? StartDate { get; set; } // Từ ngày (nếu áp dụng theo khoảng thời gian)

        public DateTime? EndDate { get; set; } // Đến ngày

        [MaxLength(100)]
        public string? DocumentNumber { get; set; } // Số thông báo / văn bản phân công

        public DateTime? DocumentDate { get; set; } // Ngày ký thông báo

        [MaxLength(200)]
        public string? IssuingUnit { get; set; } // Đơn vị ban hành thông báo

        [MaxLength(260)]
        public string? SourceFileName { get; set; } // Tên file PDF gốc

        public long SourceFileSize { get; set; } // Dung lượng file PDF (byte)

        public byte[]? SourceFileData { get; set; } // Nội dung file PDF gốc (lưu trong SQLite để đồng bộ Drive)

        [Required]
        [MaxLength(30)]
        public string InputSource { get; set; } = "Manual"; // "Manual", "PdfDirect", "PdfOcr", "PdfAi"

        [Required]
        [MaxLength(30)]
        public string Status { get; set; } = "Draft"; // "Draft" (Nháp / Chờ xác nhận), "Confirmed" (Đã xác nhận)

        public string? Note { get; set; }

        [MaxLength(100)]
        public string? CreatedBy { get; set; }

        public DateTime CreatedAt { get; set; } = DateTime.Now;

        public DateTime? UpdatedAt { get; set; }

        [MaxLength(100)]
        public string? ConfirmedBy { get; set; }

        public DateTime? ConfirmedAt { get; set; }

        public virtual ICollection<DutyDate> DutyDates { get; set; } = new List<DutyDate>();
        public virtual ICollection<DutyScheduleItem> Items { get; set; } = new List<DutyScheduleItem>();
        public virtual ICollection<DutyScheduleEntry> Entries { get; set; } = new List<DutyScheduleEntry>();
    }

    /// <summary>
    /// Một ngày trực cụ thể thuộc một đợt lịch trực (<see cref="DutySchedule"/>).
    /// </summary>
    public class DutyDate
    {
        [Key]
        public int Id { get; set; }

        public int DutyScheduleId { get; set; }

        [ForeignKey(nameof(DutyScheduleId))]
        public virtual DutySchedule? DutySchedule { get; set; }

        public DateTime Date { get; set; } // Ngày trực cụ thể

        [Required]
        [MaxLength(50)]
        public string DayType { get; set; } = "Thứ 7"; // "Thứ 7", "Chủ nhật", "Ngày lễ", "Tết", "Khác"

        [MaxLength(20)]
        public string? StartTime { get; set; } // Giờ bắt đầu (vd: "07:30")

        [MaxLength(20)]
        public string? EndTime { get; set; } // Giờ kết thúc (vd: "17:00")

        public int SortOrder { get; set; } // Thứ tự hiển thị / cột ngày

        public string? Note { get; set; }

        public virtual ICollection<DutyScheduleEntry> Entries { get; set; } = new List<DutyScheduleEntry>();
    }

    /// <summary>
    /// Một dòng phân công cán bộ &amp; nhiệm vụ trong đợt lịch trực.
    /// Một cán bộ có thể xuất hiện ở nhiều dòng khác nhau trong cùng một đợt nếu đảm nhận nhiều nhiệm vụ.
    /// Cho phép PersonnelId = null khi dữ liệu trích xuất từ PDF chưa khớp chắc chắn với hồ sơ nhân sự.
    /// </summary>
    public class DutyScheduleItem
    {
        [Key]
        public int Id { get; set; }

        public int DutyScheduleId { get; set; }

        [ForeignKey(nameof(DutyScheduleId))]
        public virtual DutySchedule? DutySchedule { get; set; }

        public int? PersonnelId { get; set; } // Nullable: chỉ liên kết khi khớp chắc chắn hoặc người dùng chọn tay

        [ForeignKey(nameof(PersonnelId))]
        public virtual Personnel? Personnel { get; set; }

        [Required]
        [MaxLength(200)]
        public string FullName { get; set; } = string.Empty; // Snapshot họ tên tại thời điểm lập lịch / đọc từ PDF

        [MaxLength(150)]
        public string? Position { get; set; } // Snapshot chức vụ

        [MaxLength(200)]
        public string? Department { get; set; } // Snapshot bộ phận công tác

        [MaxLength(500)]
        public string? DutyContent { get; set; } // Nội dung công việc được phân công

        [Required]
        [MaxLength(30)]
        public string MatchStatus { get; set; } = "Manual"; // "Matched", "Unmatched", "Manual"

        public int SortOrder { get; set; }

        public string? Note { get; set; }

        public virtual ICollection<DutyScheduleEntry> Entries { get; set; } = new List<DutyScheduleEntry>();
    }

    /// <summary>
    /// Lượt phân công trực cụ thể (giao điểm giữa <see cref="DutyScheduleItem"/> và <see cref="DutyDate"/>).
    /// Bắt buộc tham chiếu đến Item và Date thuộc CÙNG một <see cref="DutyScheduleId"/>.
    /// </summary>
    public class DutyScheduleEntry
    {
        [Key]
        public int Id { get; set; }

        public int DutyScheduleId { get; set; }

        [ForeignKey(nameof(DutyScheduleId))]
        public virtual DutySchedule? DutySchedule { get; set; }

        public int DutyScheduleItemId { get; set; }
        public virtual DutyScheduleItem? DutyScheduleItem { get; set; }

        public int DutyDateId { get; set; }
        public virtual DutyDate? DutyDate { get; set; }

        public bool IsAssigned { get; set; } = true; // true = có dấu X / được phân công trực

        [MaxLength(300)]
        public string? ShiftNote { get; set; } // Ghi chú ca trực / ghi chú riêng theo ngày
    }
}
