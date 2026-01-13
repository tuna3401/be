using System;
using System.IO;
using System.Threading;

namespace PptToVideoTool_Mock
{
    class Program
    {
        static void Main(string[] args)
        {
            Console.WriteLine("=== MOCK PPT TO VIDEO TOOL ===");
            
            if (args.Length < 2)
            {
                Console.WriteLine("Error: Missing arguments. Usage: Tool <input> <output>");
                Environment.Exit(1);
            }

            string inputFile = args[0];
            string outputFile = args[1];

            Console.WriteLine($"[Mock] Input: {inputFile}");
            Console.WriteLine($"[Mock] Output: {outputFile}");

            if (!File.Exists(inputFile))
            {
                Console.WriteLine($"[Mock] Error: Input file not found: {inputFile}");
                Environment.Exit(1);
            }

            Console.WriteLine("[Mock] Starting conversion (simulated)...");
            
            // Giả lập tiến trình (5 bước, mỗi bước 1 giây)
            for (int i = 1; i <= 5; i++)
            {
                Thread.Sleep(500); // 0.5s cho nhanh để test
                Console.WriteLine($"[Mock] Progress: {i * 20}%");
            }

            // Tạo file output giả
            try 
            {
                File.WriteAllText(outputFile, "This is a dummy video file created by Mock Tool.");
                Console.WriteLine("[Mock] Conversion completed successfully.");
                Environment.Exit(0);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"[Mock] Error writing output: {ex.Message}");
                Environment.Exit(1);
            }
        }
    }
}