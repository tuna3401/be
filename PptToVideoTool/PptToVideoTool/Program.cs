using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using Microsoft.Office.Interop.PowerPoint;
using Microsoft.Office.Core;

namespace PptToVideoTool
{
    /// <summary>
    /// Tool chuyển đổi PowerPoint sang Video với khả năng phân tích và tối ưu hóa timing
    /// Xử lý đầy đủ các case: Rehearsed Timings, Animations, On Click, v.v.
    /// Version: 2.0 - Fixed all compilation errors
    /// </summary>
    class Program
    {
        static void Main(string[] args)
        {
            Console.OutputEncoding = System.Text.Encoding.UTF8;

            // Cấu hình
            var config = new VideoConfig
            {
                InputFile = args.Length > 0 ? args[0] : @"D:\Hai\input.pptx",
                OutputFile = args.Length > 1 ? args[1] : @"D:\Hai\output.mp4",
                DefaultSlideDuration = args.Length > 2 ? int.Parse(args[2]) : 10,
                Resolution = 1080,
                FrameRate = 30,
                Quality = 85,
                OptimizationMode = OptimizationMode.ConvertOnClickToAfterPrevious
            };

            var converter = new PowerPointToVideoConverter(config);
            converter.Convert();

            // Chỉ dừng màn hình nếu không có tham số (chạy thủ công để debug)
            if (args.Length == 0)
            {
                Console.WriteLine("\nNhấn Enter để thoát...");
                Console.ReadLine();
            }
        }
    }

    #region Configuration Classes

    public class VideoConfig
    {
        public string InputFile { get; set; }
        public string OutputFile { get; set; }
        public int DefaultSlideDuration { get; set; }
        public int Resolution { get; set; }
        public int FrameRate { get; set; }
        public int Quality { get; set; }
        public OptimizationMode OptimizationMode { get; set; }
        public bool EnableAnalysis { get; set; } = true;
        public bool EnableOptimization { get; set; } = true;
    }

    public enum OptimizationMode
    {
        None,                           // Không tối ưu
        ConvertOnClickToAfterPrevious,  // Convert On Click → After Previous
        UniformTiming,                   // Đồng nhất timing
        SmartTiming,                     // Tính timing thông minh
        RemoveAllAnimations             // Xóa tất cả animations
    }

    #endregion

    #region Main Converter Class

    public class PowerPointToVideoConverter
    {
        private readonly VideoConfig _config;
        private Application _pptApp;
        private Presentation _presentation;

        public PowerPointToVideoConverter(VideoConfig config)
        {
            _config = config;
        }

        public void Convert()
        {
            try
            {
                PrintHeader();

                // Bước 1: Validate
                if (!ValidateInput())
                    return;

                // Bước 2: Mở PowerPoint
                OpenPresentation();

                // Bước 3: Phân tích (nếu bật)
                TimingReport beforeReport = null;
                if (_config.EnableAnalysis)
                {
                    beforeReport = AnalyzePresentation();
                }

                // Bước 4: Tối ưu hóa (nếu bật)
                if (_config.EnableOptimization && _config.OptimizationMode != OptimizationMode.None)
                {
                    OptimizePresentation();
                }

                // Bước 5: Phân tích lại sau tối ưu
                TimingReport afterReport = null;
                if (_config.EnableAnalysis)
                {
                    afterReport = AnalyzePresentation(showDetails: false);
                    CompareReports(beforeReport, afterReport);
                }

                // Bước 6: Render video
                RenderVideo(afterReport);

                // Bước 7: Kiểm tra kết quả
                VerifyOutput();
            }
            catch (Exception ex)
            {
                LogError($"LỖI: {ex.Message}");
                if (ex.InnerException != null)
                    LogError($"Chi tiết: {ex.InnerException.Message}");
            }
            finally
            {
                Cleanup();
            }
        }

        #region Step 1: Validation

        private bool ValidateInput()
        {
            Console.WriteLine("[1/7] Kiểm tra điều kiện...");

            // Kiểm tra file input
            if (!File.Exists(_config.InputFile))
            {
                LogError($"Không tìm thấy file: {_config.InputFile}");
                return false;
            }

            // Kiểm tra định dạng
            string ext = Path.GetExtension(_config.InputFile).ToLower();
            if (ext != ".pptx" && ext != ".ppt")
            {
                LogError($"Định dạng không hợp lệ: {ext}. Chỉ chấp nhận .pptx hoặc .ppt");
                return false;
            }

            // Kiểm tra thư mục output
            string outputDir = Path.GetDirectoryName(_config.OutputFile);
            if (!Directory.Exists(outputDir))
            {
                LogError($"Thư mục không tồn tại: {outputDir}");
                return false;
            }

            // Kiểm tra quyền ghi
            try
            {
                string testFile = Path.Combine(outputDir, $"test_{Guid.NewGuid()}.tmp");
                File.WriteAllText(testFile, "test");
                File.Delete(testFile);
            }
            catch
            {
                LogError($"Không có quyền ghi vào: {outputDir}");
                return false;
            }

            // Xóa file output cũ (an toàn)
            if (File.Exists(_config.OutputFile))
            {
                Console.WriteLine("   ⚠️  File đã tồn tại, đang xóa...");
                for (int i = 0; i < 3; i++)
                {
                    try
                    {
                        File.Delete(_config.OutputFile);
                        System.Threading.Thread.Sleep(500);
                        break;
                    }
                    catch (IOException)
                    {
                        if (i == 2)
                        {
                            LogError("Không thể xóa file output cũ (có thể đang được mở)");
                            return false;
                        }
                        System.Threading.Thread.Sleep(1000);
                    }
                }
            }

            Console.WriteLine("   ✓ Validation hoàn tất\n");
            return true;
        }

        #endregion

        #region Step 2: Open Presentation

        private void OpenPresentation()
        {
            Console.WriteLine("[2/7] Khởi động PowerPoint...");

            _pptApp = new Application();
            _pptApp.Visible = MsoTriState.msoTrue;

            // Tối ưu performance
            // Lưu ý: SaveAutoRecoverInfo và CheckSpellingAsYouType không khả dụng trong COM Interop
            // Các thuộc tính này chỉ có trong PowerPoint VBA
            try
            {
                _pptApp.DisplayAlerts = PpAlertLevel.ppAlertsNone; // Tắt alerts
            }
            catch
            {
                // Ignore nếu không support
            }

            Console.WriteLine("   ✓ PowerPoint đã khởi động");
            Console.WriteLine("   Đang mở file...");

            _presentation = _pptApp.Presentations.Open(
                _config.InputFile,
                MsoTriState.msoTrue,  // ReadOnly
                MsoTriState.msoFalse, // Untitled
                MsoTriState.msoTrue   // WithWindow
            );

            Console.WriteLine($"   ✓ Đã mở: {Path.GetFileName(_config.InputFile)}");
            Console.WriteLine($"   ✓ Số slides: {_presentation.Slides.Count}\n");
        }

        #endregion

        #region Step 3: Analysis

        private TimingReport AnalyzePresentation(bool showDetails = true)
        {
            if (showDetails)
                Console.WriteLine("[3/7] Phân tích timing...");

            var analyzer = new TimingAnalyzer(_presentation, _config.DefaultSlideDuration);
            var report = analyzer.Analyze();

            if (showDetails)
            {
                report.Print();
                Console.WriteLine();
            }

            return report;
        }

        #endregion

        #region Step 4: Optimization

        private void OptimizePresentation()
        {
            Console.WriteLine($"[4/7] Tối ưu hóa (Mode: {_config.OptimizationMode})...");

            var optimizer = new TimingOptimizer(_presentation);
            optimizer.Optimize(_config.OptimizationMode);

            Console.WriteLine("   ✓ Tối ưu hóa hoàn tất\n");
        }

        private void CompareReports(TimingReport before, TimingReport after)
        {
            Console.WriteLine("📊 SO SÁNH TRƯỚC/SAU TỐI ƯU:");
            Console.WriteLine($"   Trước: {TimeSpan.FromSeconds(before.TotalDuration):hh\\:mm\\:ss}");
            Console.WriteLine($"   Sau:   {TimeSpan.FromSeconds(after.TotalDuration):hh\\:mm\\:ss}");

            float diff = after.TotalDuration - before.TotalDuration;
            if (Math.Abs(diff) > 0.1f)
            {
                var color = diff > 0 ? ConsoleColor.Yellow : ConsoleColor.Green;
                Console.ForegroundColor = color;
                string sign = diff > 0 ? "+" : "";
                Console.WriteLine($"   Chênh lệch: {sign}{TimeSpan.FromSeconds(diff):mm\\:ss}");
                Console.ResetColor();
            }
            Console.WriteLine();
        }

        #endregion

        #region Step 5: Render Video

        private void RenderVideo(TimingReport report)
        {
            Console.WriteLine("[5/7] Bắt đầu render video...");

            // Tính timeout dựa trên tổng thời gian video
            int estimatedMinutes = (int)Math.Ceiling(report.TotalDuration / 60);
            int timeoutMinutes = Math.Max(30, estimatedMinutes * 2 + 15); // 2x + buffer 15 phút

            Console.WriteLine($"   Video duration: {TimeSpan.FromSeconds(report.TotalDuration):hh\\:mm\\:ss}");
            Console.WriteLine($"   Timeout: {timeoutMinutes} phút");
            Console.WriteLine($"   Resolution: {_config.Resolution}p @ {_config.FrameRate}fps");
            Console.WriteLine($"   Quality: {_config.Quality}/100\n");

            // Gọi CreateVideo
            // Lưu ý: Không dùng named parameters vì COM Interop không hỗ trợ tốt
            _presentation.CreateVideo(
                _config.OutputFile,              // FileName
                true,                            // UseTimingsAndNarrations - QUAN TRỌNG
                _config.DefaultSlideDuration,    // DefaultSlideDuration
                _config.Resolution,              // VertResolution
                _config.FrameRate,               // FramesPerSecond
                _config.Quality                  // Quality
            );

            // Chờ đợi với progress bar
            WaitForCompletion(timeoutMinutes);
        }

        private void WaitForCompletion(int timeoutMinutes)
        {
            Console.WriteLine("[6/7] Đang render...");
            Console.Write("   Tiến độ: ");

            bool isFinished = false;
            DateTime startTime = DateTime.Now;
            int dotCount = 0;
            int lastMinute = 0;

            while (!isFinished)
            {
                PpMediaTaskStatus status = _presentation.CreateVideoStatus;

                if (status == PpMediaTaskStatus.ppMediaTaskStatusDone)
                {
                    isFinished = true;
                    Console.WriteLine(" ✓ HOÀN TẤT");
                }
                else if (status == PpMediaTaskStatus.ppMediaTaskStatusFailed)
                {
                    isFinished = true;
                    throw new Exception("PowerPoint báo lỗi trong quá trình render!");
                }
                else
                {
                    Console.Write(".");
                    dotCount++;

                    // Xuống dòng và hiển thị thời gian mỗi phút
                    TimeSpan elapsed = DateTime.Now - startTime;
                    int currentMinute = (int)elapsed.TotalMinutes;

                    if (currentMinute > lastMinute)
                    {
                        Console.WriteLine($" [{elapsed:mm\\:ss}]");
                        Console.Write("   Tiến độ: ");
                        lastMinute = currentMinute;
                    }

                    System.Threading.Thread.Sleep(1000);

                    // Gọi GC mỗi 5 phút để tránh memory leak
                    if (dotCount % 300 == 0)
                    {
                        GC.Collect();
                        GC.WaitForPendingFinalizers();
                    }
                }

                // Kiểm tra timeout
                if ((DateTime.Now - startTime).TotalMinutes > timeoutMinutes)
                {
                    throw new TimeoutException($"Quá thời gian chờ ({timeoutMinutes} phút)!");
                }
            }

            Console.WriteLine($"   ✓ Thời gian render: {DateTime.Now - startTime:hh\\:mm\\:ss}\n");
        }

        #endregion

        #region Step 6: Verify Output

        private void VerifyOutput()
        {
            Console.WriteLine("[7/7] Kiểm tra file output...");

            // Đợi file sẵn sàng (Windows có thể đang flush buffer)
            bool fileReady = WaitForFileReady(_config.OutputFile, maxWaitSeconds: 30);

            if (!fileReady)
            {
                throw new Exception("File output không tồn tại hoặc không thể truy cập!");
            }

            FileInfo fi = new FileInfo(_config.OutputFile);

            if (fi.Length == 0)
            {
                throw new Exception("File output có kích thước 0 KB!");
            }

            // Thành công
            Console.ForegroundColor = ConsoleColor.Green;
            Console.WriteLine("\n╔══════════════════════════════════════════════════════════════╗");
            Console.WriteLine("║                    ✅ THÀNH CÔNG!                            ║");
            Console.WriteLine("╚══════════════════════════════════════════════════════════════╝");
            Console.WriteLine($"\n📁 File: {_config.OutputFile}");
            Console.WriteLine($"📦 Size: {fi.Length / (1024 * 1024):F2} MB");
            Console.WriteLine($"📅 Created: {fi.CreationTime:yyyy-MM-dd HH:mm:ss}");
            Console.ResetColor();
        }

        private bool WaitForFileReady(string filePath, int maxWaitSeconds)
        {
            Console.Write("   Đợi file sẵn sàng");

            for (int i = 0; i < maxWaitSeconds; i++)
            {
                if (File.Exists(filePath))
                {
                    try
                    {
                        FileInfo fi = new FileInfo(filePath);
                        if (fi.Length > 0)
                        {
                            // Thử mở file để đảm bảo không bị lock
                            using (FileStream fs = File.Open(filePath, FileMode.Open, FileAccess.Read, FileShare.None))
                            {
                                Console.WriteLine(" ✓");
                                return true;
                            }
                        }
                    }
                    catch (IOException)
                    {
                        // File đang bị lock, đợi tiếp
                    }
                }

                Console.Write(".");
                System.Threading.Thread.Sleep(1000);
            }

            Console.WriteLine(" ✗");
            return false;
        }

        #endregion

        #region Cleanup

        private void Cleanup()
        {
            try
            {
                if (_presentation != null)
                {
                    _presentation.Close();
                    Marshal.ReleaseComObject(_presentation);
                    _presentation = null;
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"⚠️  Lỗi khi đóng presentation: {ex.Message}");
            }

            try
            {
                if (_pptApp != null)
                {
                    _pptApp.Quit();
                    Marshal.ReleaseComObject(_pptApp);
                    _pptApp = null;
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"⚠️  Lỗi khi thoát PowerPoint: {ex.Message}");
            }

            // Force cleanup
            GC.Collect();
            GC.WaitForPendingFinalizers();
            GC.Collect();
        }

        #endregion

        #region Helpers

        private void PrintHeader()
        {
            Console.Clear();
            Console.WriteLine("╔══════════════════════════════════════════════════════════════╗");
            Console.WriteLine("║          POWERPOINT TO VIDEO CONVERTER v2.0                  ║");
            Console.WriteLine("║          Phân tích & Tối ưu hóa Timing                       ║");
            Console.WriteLine("╚══════════════════════════════════════════════════════════════╝\n");
        }

        private void LogError(string message)
        {
            Console.ForegroundColor = ConsoleColor.Red;
            Console.WriteLine($"\n❌ {message}");
            Console.ResetColor();
        }

        #endregion
    }

    #endregion

    #region Timing Analyzer

    public class TimingAnalyzer
    {
        private readonly Presentation _presentation;
        private readonly int _defaultDuration;

        public TimingAnalyzer(Presentation presentation, int defaultDuration)
        {
            _presentation = presentation;
            _defaultDuration = defaultDuration;
        }

        public TimingReport Analyze()
        {
            var report = new TimingReport();

            for (int i = 1; i <= _presentation.Slides.Count; i++)
            {
                Slide slide = _presentation.Slides[i];
                var slideInfo = AnalyzeSlide(slide, i);
                report.Slides.Add(slideInfo);
            }

            report.TotalDuration = report.Slides.Sum(s => s.FinalTime);
            return report;
        }

        private SlideTimingInfo AnalyzeSlide(Slide slide, int index)
        {
            var info = new SlideTimingInfo { Index = index };

            // PRIORITY 1: Rehearsed Timing
            info.HasRehearsedTiming = slide.SlideShowTransition.AdvanceOnTime == MsoTriState.msoTrue;
            info.RehearsedTime = slide.SlideShowTransition.AdvanceTime;

            if (info.HasRehearsedTiming && info.RehearsedTime > 0)
            {
                info.FinalTime = info.RehearsedTime;
                info.TimingSource = "Rehearsed";
                return info;
            }

            // PRIORITY 2: Animation Timing
            var animResult = AnalyzeAnimations(slide);
            info.AnimationCount = animResult.TotalCount;
            info.OnClickCount = animResult.OnClickCount;
            info.AnimationTime = animResult.TotalTime;
            info.EstimatedClickTime = animResult.OnClickCount * 0.5f;

            if (info.AnimationTime > 0 || info.OnClickCount > 0)
            {
                info.FinalTime = info.AnimationTime + info.EstimatedClickTime;
                info.TimingSource = "Animation";
                return info;
            }

            // PRIORITY 3: Default Duration
            info.FinalTime = _defaultDuration;
            info.TimingSource = "Default";
            return info;
        }

        private AnimationAnalysisResult AnalyzeAnimations(Slide slide)
        {
            var result = new AnimationAnalysisResult();
            var timeline = slide.TimeLine;
            result.TotalCount = timeline.MainSequence.Count;

            if (result.TotalCount == 0)
                return result;

            float sequentialTime = 0;
            float parallelMaxTime = 0;
            bool inParallelGroup = false;

            for (int i = 1; i <= result.TotalCount; i++)
            {
                Effect effect = timeline.MainSequence[i];
                float effectTime = effect.Timing.Duration + effect.Timing.TriggerDelayTime;

                switch (effect.Timing.TriggerType)
                {
                    case MsoAnimTriggerType.msoAnimTriggerOnPageClick:
                        result.OnClickCount++;
                        // Xử lý parallel group trước
                        if (inParallelGroup)
                        {
                            sequentialTime += parallelMaxTime;
                            parallelMaxTime = 0;
                            inParallelGroup = false;
                        }
                        sequentialTime += effectTime;
                        break;

                    case MsoAnimTriggerType.msoAnimTriggerWithPrevious:
                        // Chạy song song
                        parallelMaxTime = Math.Max(parallelMaxTime, effectTime);
                        inParallelGroup = true;
                        break;

                    case MsoAnimTriggerType.msoAnimTriggerAfterPrevious:
                        // Xử lý parallel group trước
                        if (inParallelGroup)
                        {
                            sequentialTime += parallelMaxTime;
                            parallelMaxTime = 0;
                            inParallelGroup = false;
                        }
                        sequentialTime += effectTime;
                        break;
                }
            }

            // Xử lý parallel group cuối cùng
            if (inParallelGroup)
            {
                sequentialTime += parallelMaxTime;
            }

            result.TotalTime = sequentialTime;
            return result;
        }
    }

    public class AnimationAnalysisResult
    {
        public int TotalCount { get; set; }
        public int OnClickCount { get; set; }
        public float TotalTime { get; set; }
    }

    #endregion

    #region Timing Optimizer

    public class TimingOptimizer
    {
        private readonly Presentation _presentation;

        public TimingOptimizer(Presentation presentation)
        {
            _presentation = presentation;
        }

        public void Optimize(OptimizationMode mode)
        {
            for (int i = 1; i <= _presentation.Slides.Count; i++)
            {
                Slide slide = _presentation.Slides[i];

                switch (mode)
                {
                    case OptimizationMode.ConvertOnClickToAfterPrevious:
                        ConvertOnClickAnimations(slide);
                        break;

                    case OptimizationMode.UniformTiming:
                        SetUniformTiming(slide, 8.0f);
                        break;

                    case OptimizationMode.SmartTiming:
                        SetSmartTiming(slide);
                        break;

                    case OptimizationMode.RemoveAllAnimations:
                        RemoveAnimations(slide);
                        break;
                }
            }
        }

        private void ConvertOnClickAnimations(Slide slide)
        {
            int converted = 0;

            for (int i = 1; i <= slide.TimeLine.MainSequence.Count; i++)
            {
                Effect effect = slide.TimeLine.MainSequence[i];

                if (effect.Timing.TriggerType == MsoAnimTriggerType.msoAnimTriggerOnPageClick)
                {
                    effect.Timing.TriggerType = MsoAnimTriggerType.msoAnimTriggerAfterPrevious;

                    // Delay dựa trên loại animation
                    if (effect.EffectType == MsoAnimEffect.msoAnimEffectAppear ||
                        effect.EffectType == MsoAnimEffect.msoAnimEffectFade)
                    {
                        effect.Timing.TriggerDelayTime = 0.8f; // Text: đọc chậm hơn
                    }
                    else
                    {
                        effect.Timing.TriggerDelayTime = 0.3f; // Animation: nhanh hơn
                    }

                    converted++;
                }
            }

            if (converted > 0)
            {
                Console.WriteLine($"   Slide {slide.SlideIndex}: Converted {converted} animations");
            }
        }

        private void SetUniformTiming(Slide slide, float seconds)
        {
            slide.SlideShowTransition.AdvanceOnTime = MsoTriState.msoTrue;
            slide.SlideShowTransition.AdvanceTime = seconds;
        }

        private void SetSmartTiming(Slide slide)
        {
            float baseTime = 5.0f;
            int wordCount = 0;

            // Đếm từ trong slide
            // Fix: Dùng Microsoft.Office.Interop.PowerPoint.Shape để tránh ambiguous
            foreach (Microsoft.Office.Interop.PowerPoint.Shape shape in slide.Shapes)
            {
                if (shape.HasTextFrame == MsoTriState.msoTrue)
                {
                    string text = shape.TextFrame.TextRange.Text;
                    wordCount += text.Split(new[] { ' ', '\n', '\r' }, StringSplitOptions.RemoveEmptyEntries).Length;
                }
            }

            // Tính thời gian đọc (200 từ/phút = 0.3s/từ)
            float readingTime = wordCount * 0.3f;

            // Cộng thời gian animation
            float animTime = 0;
            foreach (Effect effect in slide.TimeLine.MainSequence)
            {
                animTime += effect.Timing.Duration;
            }

            // Tổng hợp
            float totalTime = Math.Max(baseTime, readingTime + animTime);
            totalTime = Math.Max(5, Math.Min(30, totalTime)); // Giới hạn 5-30s

            slide.SlideShowTransition.AdvanceOnTime = MsoTriState.msoTrue;
            slide.SlideShowTransition.AdvanceTime = totalTime;

            Console.WriteLine($"   Slide {slide.SlideIndex}: {totalTime:F1}s (Words: {wordCount}, Anims: {slide.TimeLine.MainSequence.Count})");
        }

        private void RemoveAnimations(Slide slide)
        {
            int count = slide.TimeLine.MainSequence.Count;

            for (int i = count; i >= 1; i--)
            {
                slide.TimeLine.MainSequence[i].Delete();
            }

            if (count > 0)
            {
                Console.WriteLine($"   Slide {slide.SlideIndex}: Removed {count} animations");
            }
        }
    }

    #endregion

    #region Report Classes

    public class TimingReport
    {
        public List<SlideTimingInfo> Slides { get; set; } = new List<SlideTimingInfo>();
        public float TotalDuration { get; set; }

        public void Print()
        {
            Console.WriteLine("╔══════════════════════════════════════════════════════════════╗");
            Console.WriteLine("║                  PHÂN TÍCH TIMING                            ║");
            Console.WriteLine("╚══════════════════════════════════════════════════════════════╝");

            int warningCount = 0;

            foreach (var slide in Slides)
            {
                Console.WriteLine($"\n📄 Slide {slide.Index}:");
                Console.WriteLine($"   Nguồn: {slide.TimingSource}");

                if (slide.AnimationCount > 0)
                {
                    Console.WriteLine($"   Animations: {slide.AnimationCount}");

                    if (slide.OnClickCount > 0)
                    {
                        Console.ForegroundColor = ConsoleColor.Yellow;
                        Console.WriteLine($"   ⚠️  {slide.OnClickCount} On Click (ước tính: {slide.EstimatedClickTime:F1}s)");
                        Console.ResetColor();
                        warningCount++;
                    }
                }

                Console.WriteLine($"   Thời gian: {slide.FinalTime:F1}s");
            }

            Console.WriteLine("\n" + new string('─', 62));
            Console.ForegroundColor = ConsoleColor.Cyan;
            Console.WriteLine($"📊 Tổng thời gian video: {TimeSpan.FromSeconds(TotalDuration):hh\\:mm\\:ss}");
            Console.ResetColor();

            if (warningCount > 0)
            {
                Console.ForegroundColor = ConsoleColor.Yellow;
                Console.WriteLine($"\n⚠️  Có {warningCount} slide(s) với On Click animations");
                Console.WriteLine("   Khuyến nghị: Bật OptimizationMode.ConvertOnClickToAfterPrevious");
                Console.ResetColor();
            }
        }
    }

    public class SlideTimingInfo
    {
        public int Index { get; set; }
        public bool HasRehearsedTiming { get; set; }
        public float RehearsedTime { get; set; }
        public int AnimationCount { get; set; }
        public int OnClickCount { get; set; }
        public float AnimationTime { get; set; }
        public float EstimatedClickTime { get; set; }
        public float FinalTime { get; set; }
        public string TimingSource { get; set; }
    }

    #endregion
}