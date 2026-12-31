using System;
using System.Collections.Generic;
using System.IO;

namespace TaxPersonnelManagement.Services
{
    /// <summary>Phương thức đã sử dụng để trích xuất nội dung trang PDF.</summary>
    public enum PdfReadMethod
    {
        None,
        DirectText,
        OCR
    }

    /// <summary>Trạng thái tổng thể của quá trình đọc file PDF.</summary>
    public enum PdfExtractionStatus
    {
        Success,
        PartialSuccess,
        Failed
    }

    /// <summary>Tùy chọn cấu hình cho quá trình đọc và OCR file PDF.</summary>
    public class PdfExtractionOptions
    {
        /// <summary>Giới hạn dung lượng file PDF tối đa (mặc định 50 MB).</summary>
        public long MaxFileSizeBytes { get; set; } = 50L * 1024 * 1024;

        /// <summary>Giới hạn số trang tối đa cho phép xử lý (mặc định 50 trang).</summary>
        public int MaxPageCount { get; set; } = 50;

        /// <summary>Độ phân giải DPI khi render trang scan sang ảnh cho OCR (khuyến nghị 220-300 DPI).</summary>
        public int OcrDpi { get; set; } = 250;

        /// <summary>Ngôn ngữ OCR Tesseract (mặc định "vie", có thể cấu hình "vie+eng").</summary>
        public string OcrLanguage { get; set; } = "vie";

        /// <summary>Đường dẫn thư mục chứa file *.traineddata (mặc định: thư mục tessdata cạnh file thực thi).</summary>
        public string? TessDataPath { get; set; }

        /// <summary>Cho phép tự động chuyển sang OCR nếu trang là bản scan hoặc văn bản trích xuất không đạt yêu cầu.</summary>
        public bool EnableOcrFallback { get; set; } = true;

        /// <summary>Bật tiền xử lý ảnh (grayscale + tăng tương phản) trước khi đưa vào OCR.</summary>
        public bool EnableImagePreprocessing { get; set; } = true;

        /// <summary>Ngưỡng ký tự hợp lệ tối thiểu trên một trang để coi là có văn bản đạt yêu cầu.</summary>
        public int MinValidCharsPerPage { get; set; } = 15;

        /// <summary>Tỷ lệ ký tự đọc được tối thiểu (chữ cái/số/dấu câu chuẩn) trên tổng ký tự không trắng.</summary>
        public double MinReadableCharRatio { get; set; } = 0.65;

        public string ResolveTessDataPath()
        {
            if (!string.IsNullOrWhiteSpace(TessDataPath))
                return TessDataPath;

            return Path.Combine(AppContext.BaseDirectory, "tessdata");
        }
    }

    /// <summary>Một đoạn/khối văn bản trích xuất được kèm tọa độ vị trí trên trang.</summary>
    public class PdfTextBlock
    {
        public int PageNumber { get; set; }
        public int LineIndex { get; set; }
        public string Text { get; set; } = string.Empty;

        /// <summary>Tọa độ X tính từ mép trái trang.</summary>
        public double X { get; set; }

        /// <summary>Tọa độ Y tính từ mép trên trang (Top-Down).</summary>
        public double Y { get; set; }

        public double Width { get; set; }
        public double Height { get; set; }

        /// <summary>Độ tin cậy (0..100 nếu từ OCR, 100 nếu từ DirectText).</summary>
        public float Confidence { get; set; } = 100f;
    }

    /// <summary>Kết quả trích xuất nội dung của một trang PDF.</summary>
    public class PdfPageExtractionResult
    {
        public int PageNumber { get; set; }
        public string ExtractedText { get; set; } = string.Empty;
        public PdfReadMethod Method { get; set; } = PdfReadMethod.None;
        public bool IsSuccess { get; set; }
        public bool IsScanDetected { get; set; }
        public double PageWidth { get; set; }
        public double PageHeight { get; set; }
        public List<PdfTextBlock> TextBlocks { get; set; } = new();
        public List<double> HorizontalGridLinesY { get; set; } = new();
        public string? ErrorMessage { get; set; }
    }

    /// <summary>Kết quả trích xuất thống nhất cho toàn bộ tài liệu PDF.</summary>
    public class PdfExtractionResult
    {
        public string FileName { get; set; } = string.Empty;
        public int TotalPages { get; set; }
        public PdfExtractionStatus Status { get; set; } = PdfExtractionStatus.Failed;
        public int DirectTextPageCount { get; set; }
        public int OcrPageCount { get; set; }
        public int FailedPageCount { get; set; }
        public List<PdfPageExtractionResult> Pages { get; set; } = new();
        public string? ErrorMessage { get; set; }
    }
}
