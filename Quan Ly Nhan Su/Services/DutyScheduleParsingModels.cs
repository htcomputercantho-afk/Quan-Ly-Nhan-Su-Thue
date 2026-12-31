using System;
using System.Collections.Generic;

namespace TaxPersonnelManagement.Services
{
    /// <summary>Thông tin chung của đợt lịch trực được trích xuất từ phần đầu/cuối văn bản.</summary>
    public class ParsedScheduleInfo
    {
        public string Title { get; set; } = string.Empty;
        public double TitleConfidence { get; set; }

        public string ScheduleType { get; set; } = "Thứ 7";
        public double ScheduleTypeConfidence { get; set; }

        public int? Month { get; set; }
        public int? Year { get; set; }
        public double PeriodConfidence { get; set; }

        public string? StartTime { get; set; }
        public string? EndTime { get; set; }

        public string? DocumentNumber { get; set; }
        public double DocumentNumberConfidence { get; set; }

        public DateTime? DocumentDate { get; set; }
        public double DocumentDateConfidence { get; set; }

        public string? IssuingUnit { get; set; }
        public double IssuingUnitConfidence { get; set; }
    }

    /// <summary>Ngày trực trích xuất từ tiêu đề cột ngày của bảng phân công.</summary>
    public class ParsedDutyDate
    {
        public int SortOrder { get; set; }
        public string HeaderText { get; set; } = string.Empty;
        public DateTime? Date { get; set; }
        public string DayType { get; set; } = "Thứ 7";
        public string? StartTime { get; set; }
        public string? EndTime { get; set; }
        public double Confidence { get; set; }
        public bool NeedsReview { get; set; }
        public string? Warning { get; set; }
    }

    /// <summary>Dấu phân công trực (X) tại giao điểm giữa một dòng cán bộ và một cột ngày trực.</summary>
    public class ParsedDutyEntry
    {
        public int DutyDateSortOrder { get; set; }
        public string HeaderText { get; set; } = string.Empty;
        public DateTime? Date { get; set; }
        public bool IsAssigned { get; set; }
        public string? RawMarker { get; set; }
        public double Confidence { get; set; }
        public bool NeedsReview { get; set; }
        public string? Warning { get; set; }
    }

    /// <summary>Một dòng phân công cán bộ được trích xuất từ bảng PDF (chưa ghi vào DB).</summary>
    public class ParsedDutyAssignment
    {
        public int RowIndex { get; set; }
        public int SourcePageNumber { get; set; }
        public string? GroupTT { get; set; }

        public string FullName { get; set; } = string.Empty;
        public double FullNameConfidence { get; set; }

        public string? Position { get; set; }
        public double PositionConfidence { get; set; }

        public string? Department { get; set; }
        public double DepartmentConfidence { get; set; }

        public string? DutyContent { get; set; }
        public double DutyContentConfidence { get; set; }

        public List<ParsedDutyEntry> Entries { get; set; } = new();
        public List<DateTime> AssignedDates { get; set; } = new();

        public double Confidence { get; set; }
        public string MatchStatus { get; set; } = "Unmatched";
        public bool NeedsReview { get; set; }
        public List<string> Warnings { get; set; } = new();
    }

    public enum ParsedColumnRole
    {
        TT,
        FullName,
        Position,
        Department,
        DutyContent,
        DateColumn,
        DutyDateColumn,
        IgnoreColumn
    }

    /// <summary>Định nghĩa một cột trong bảng phân công dựa trên tọa độ X của tiêu đề.</summary>
    public class ParsedTableColumn
    {
        public string Name { get; set; } = string.Empty;
        public ParsedColumnRole Role { get; set; }
        public int DateSortOrder { get; set; }
        public string? DateHeaderText { get; set; }
        public double LeftX { get; set; }
        public double RightX { get; set; }
        public double CenterX { get; set; }
    }

    /// <summary>Một dải hàng ngang (row band) trong bảng trước khi ánh xạ thành nghiệp vụ.</summary>
    public class ParsedTableRow
    {
        public int PageNumber { get; set; }
        public int RowIndex { get; set; }
        public double TopY { get; set; }
        public double BottomY { get; set; }
        public List<PdfTextBlock> Blocks { get; set; } = new();
    }

    /// <summary>Cấu trúc bảng đã trích xuất qua nhiều trang.</summary>
    public class ParsedTable
    {
        public int StartPage { get; set; }
        public int EndPage { get; set; }
        public List<ParsedTableColumn> Columns { get; set; } = new();
        public List<ParsedTableRow> Rows { get; set; } = new();
    }

    /// <summary>Kết quả phân tích tổng hợp toàn bộ tài liệu PDF lịch trực.</summary>
    public class DutyScheduleParseResult
    {
        public string SourceFileName { get; set; } = string.Empty;
        public bool IsSuccess { get; set; }
        public int TotalPages { get; set; }
        public int? TableStartPage { get; set; }
        public int? TableEndPage { get; set; }

        public ParsedScheduleInfo ScheduleInfo { get; set; } = new();
        public List<ParsedDutyDate> DutyDates { get; set; } = new();
        public List<ParsedDutyAssignment> Assignments { get; set; } = new();

        public List<string> UncertainItems { get; set; } = new();
        public List<string> Warnings { get; set; } = new();

        public int TotalDutyDates => DutyDates.Count;
        public int TotalAssignments => Assignments.Count;
        public int TotalAssignedEntries { get; set; }
    }
}
