using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading;
using SkiaSharp;
using Tesseract;

namespace TaxPersonnelManagement.Services
{
    /// <summary>
    /// Service OCR độc lập sử dụng Tesseract (mặc định tiếng Việt "vie") để nhận diện văn bản từ hình ảnh trang PDF scan.
    /// Quản lý tài nguyên native an toàn (IDisposable), không tạo file tạm trên đĩa.
    /// </summary>
    public sealed class PdfOcrService : IDisposable
    {
        static PdfOcrService()
        {
            EnsureTesseractNativeSearchPath();
        }

        private static void EnsureTesseractNativeSearchPath()
        {
            try
            {
                string baseX64 = Path.Combine(AppContext.BaseDirectory, "x64");
                if (File.Exists(Path.Combine(baseX64, "tesseract50.dll")) &&
                    File.Exists(Path.Combine(baseX64, "leptonica-1.82.0.dll")))
                {
                    TesseractEnviornment.CustomSearchPath = AppContext.BaseDirectory;
                    return;
                }

                string? searchDirsRaw = AppContext.GetData("NATIVE_DLL_SEARCH_DIRECTORIES") as string;
                if (string.IsNullOrWhiteSpace(searchDirsRaw))
                    return;

                string? lepPath = null;
                string? tessPath = null;
                foreach (string dir in searchDirsRaw.Split(Path.PathSeparator, StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries))
                {
                    if (!Directory.Exists(dir)) continue;

                    string candidateLep = Path.Combine(dir, "leptonica-1.82.0.dll");
                    if (lepPath == null && File.Exists(candidateLep))
                        lepPath = candidateLep;

                    string candidateTess = Path.Combine(dir, "tesseract50.dll");
                    if (tessPath == null && File.Exists(candidateTess))
                        tessPath = candidateTess;
                }

                if (lepPath == null || tessPath == null)
                    return;

                string lepDir = Path.GetDirectoryName(lepPath)!;
                if (Path.GetFileName(lepDir).Equals("x64", StringComparison.OrdinalIgnoreCase))
                {
                    TesseractEnviornment.CustomSearchPath = Path.GetDirectoryName(lepDir)!;
                    return;
                }

                // Trong bản PublishSingleFile, .NET giải nén DLL vào thư mục phẳng không có thư mục con x64/
                // mà Tesseract 5.2 (InteropDotNet) bắt buộc tìm trong <CustomSearchPath>\x64\
                string customRoot = Path.Combine(Path.GetTempPath(), "QuanLyNhanSu_OcrNative");
                string customX64 = Path.Combine(customRoot, "x64");
                Directory.CreateDirectory(customX64);

                CopyIfNeeded(lepPath, Path.Combine(customX64, "leptonica-1.82.0.dll"));
                CopyIfNeeded(tessPath, Path.Combine(customX64, "tesseract50.dll"));

                TesseractEnviornment.CustomSearchPath = customRoot;
            }
            catch (Exception ex)
            {
                App.DebugLog($"EnsureTesseractNativeSearchPath error: {ex.Message}");
            }
        }

        private static void CopyIfNeeded(string src, string dst)
        {
            var srcInfo = new FileInfo(src);
            if (!File.Exists(dst) || new FileInfo(dst).Length != srcInfo.Length)
                File.Copy(src, dst, overwrite: true);
        }

        private readonly string _tessDataPath;
        private readonly string _language;
        private readonly bool _enablePreprocessing;
        private TesseractEngine? _engine;
        private bool _disposed;

        public PdfOcrService(string? tessDataPath = null, string language = "vie", bool enablePreprocessing = true)
        {
            _tessDataPath = string.IsNullOrWhiteSpace(tessDataPath)
                ? Path.Combine(AppContext.BaseDirectory, "tessdata")
                : tessDataPath;
            _language = string.IsNullOrWhiteSpace(language) ? "vie" : language.Trim();
            _enablePreprocessing = enablePreprocessing;
        }

        private void EnsureEngineInitialized()
        {
            if (_disposed)
                throw new ObjectDisposedException(nameof(PdfOcrService));

            if (_engine != null)
                return;

            if (!Directory.Exists(_tessDataPath))
            {
                throw new DirectoryNotFoundException(
                    $"Không tìm thấy thư mục dữ liệu ngôn ngữ OCR tại: '{_tessDataPath}'. Vui lòng kiểm tra gói cài đặt tessdata.");
            }

            var langs = _language.Split('+', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);
            if (langs.Length == 0)
                throw new ArgumentException("Ngôn ngữ OCR không hợp lệ.");

            foreach (var lang in langs)
            {
                string trainedDataFile = Path.Combine(_tessDataPath, $"{lang}.traineddata");
                if (!File.Exists(trainedDataFile))
                {
                    throw new FileNotFoundException(
                        $"Thiếu tệp dữ liệu ngôn ngữ OCR '{lang}.traineddata' trong thư mục '{_tessDataPath}'.",
                        trainedDataFile);
                }
            }

            try
            {
                _engine = new TesseractEngine(_tessDataPath, _language, EngineMode.Default);
            }
            catch (Exception ex)
            {
                throw new InvalidOperationException(
                    $"Không thể khởi tạo Tesseract OCR Engine (ngôn ngữ '{_language}'): {ex.Message}", ex);
            }
        }

        /// <summary>
        /// Thực hiện OCR một dòng đơn (dùng cho vùng số công văn / chữ số viết tay).
        /// </summary>
        internal string RecognizeSingleLine(
            SKBitmap sourceBitmap,
            string? whitelist = null,
            CancellationToken cancellationToken = default)
        {
            if (sourceBitmap == null) throw new ArgumentNullException(nameof(sourceBitmap));
            cancellationToken.ThrowIfCancellationRequested();

            EnsureEngineInitialized();

            byte[] pngBytes;
            using (var image = SKImage.FromBitmap(sourceBitmap))
            using (var data = image.Encode(SKEncodedImageFormat.Png, 100))
            {
                pngBytes = data.ToArray();
            }

            cancellationToken.ThrowIfCancellationRequested();

            if (!string.IsNullOrEmpty(whitelist))
                _engine!.SetVariable("tessedit_char_whitelist", whitelist);

            try
            {
                using var pix = Pix.LoadFromMemory(pngBytes);
                using var page = _engine!.Process(pix, PageSegMode.SingleLine);
                return (page.GetText() ?? string.Empty).Trim();
            }
            finally
            {
                if (!string.IsNullOrEmpty(whitelist))
                    _engine!.SetVariable("tessedit_char_whitelist", string.Empty);
            }
        }

        /// <summary>
        /// Thực hiện OCR trên một <see cref="SKBitmap"/> của trang PDF.
        /// </summary>
        public (string Text, List<PdfTextBlock> Blocks) RecognizeBitmap(
            SKBitmap sourceBitmap,
            int pageNumber,
            CancellationToken cancellationToken = default)
        {
            if (sourceBitmap == null) throw new ArgumentNullException(nameof(sourceBitmap));
            cancellationToken.ThrowIfCancellationRequested();

            EnsureEngineInitialized();

            SKBitmap? preprocessed = null;
            try
            {
                SKBitmap target = sourceBitmap;
                if (_enablePreprocessing)
                {
                    preprocessed = PreprocessForOcr(sourceBitmap);
                    target = preprocessed;
                }

                byte[] pngBytes;
                using (var image = SKImage.FromBitmap(target))
                using (var data = image.Encode(SKEncodedImageFormat.Png, 100))
                {
                    pngBytes = data.ToArray();
                }

                cancellationToken.ThrowIfCancellationRequested();

                using var pix = Pix.LoadFromMemory(pngBytes);
                using var page = _engine!.Process(pix, PageSegMode.Auto);

                string fullText = (page.GetText() ?? string.Empty).Trim();
                var blocks = new List<PdfTextBlock>();

                using (var iter = page.GetIterator())
                {
                    iter.Begin();
                    int lineIndex = 0;

                    do
                    {
                        cancellationToken.ThrowIfCancellationRequested();

                        if (iter.IsAtBeginningOf(PageIteratorLevel.TextLine))
                            lineIndex++;

                        string? wordText = iter.GetText(PageIteratorLevel.Word);
                        if (!string.IsNullOrWhiteSpace(wordText) &&
                            iter.TryGetBoundingBox(PageIteratorLevel.Word, out var rect))
                        {
                            blocks.Add(new PdfTextBlock
                            {
                                PageNumber = pageNumber,
                                LineIndex = lineIndex,
                                Text = wordText.Trim(),
                                X = rect.X1,
                                Y = rect.Y1,
                                Width = rect.Width,
                                Height = rect.Height,
                                Confidence = iter.GetConfidence(PageIteratorLevel.Word)
                            });
                        }
                    }
                    while (iter.Next(PageIteratorLevel.Word));
                }

                return (fullText, blocks);
            }
            finally
            {
                preprocessed?.Dispose();
            }
        }

        /// <summary>
        /// Tiền xử lý ảnh: đưa nền về trắng, chuyển sang thang xám và tăng tương phản nhẹ để cải thiện nhận diện dấu tiếng Việt.
        /// </summary>
        private static SKBitmap PreprocessForOcr(SKBitmap source)
        {
            var result = new SKBitmap(source.Width, source.Height, SKColorType.Rgba8888, SKAlphaType.Opaque);
            using var canvas = new SKCanvas(result);
            canvas.Clear(SKColors.White);

            // Grayscale + tăng tương phản 1.35x
            const float c = 1.35f;
            float t = (1f - c) / 2f;
            float[] matrix =
            {
                0.299f * c, 0.587f * c, 0.114f * c, 0, t,
                0.299f * c, 0.587f * c, 0.114f * c, 0, t,
                0.299f * c, 0.587f * c, 0.114f * c, 0, t,
                0,          0,          0,          1, 0
            };

            using var paint = new SKPaint
            {
                ColorFilter = SKColorFilter.CreateColorMatrix(matrix)
            };

            using var sourceImg = SKImage.FromBitmap(source);
            canvas.DrawImage(sourceImg, 0, 0, SKSamplingOptions.Default, paint);
            canvas.Flush();
            return result;
        }

        public void Dispose()
        {
            if (_disposed) return;
            _disposed = true;
            _engine?.Dispose();
            _engine = null;
        }
    }
}
