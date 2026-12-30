using System.Text;
using Transtopdf;
using Transtopdf.Core;

namespace Transtopdf.Samples;

/// <summary>
/// 手工验证命令行：把示例原始文件（docx/pptx/xlsx/txt/md/csv/tsv/odt/ods/odp/jpg/png）转为 PDF，便于人工比对版式。
/// 只做参数解析与按扩展名分派，不包含任何转换逻辑（全部走主包公开 API）。
/// </summary>
internal static class Program
{
    private static int Main(string[] args)
    {
        Console.OutputEncoding = new UTF8Encoding(false);

        if (args.Length == 0 || args[0] is "-h" or "--help" or "/?")
        {
            PrintUsage();
            return args.Length == 0 ? 1 : 0;
        }

        try
        {
            return args[0].ToLowerInvariant() switch
            {
                "convert" => RunConvert(args.Skip(1).ToArray()),
                "batch" => RunBatch(args.Skip(1).ToArray()),
                _ => UnknownCommand(args[0]),
            };
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or ConversionException)
        {
            Console.Error.WriteLine($"错误：{ex.Message}");
            return 1;
        }
    }

    private static int UnknownCommand(string command)
    {
        Console.Error.WriteLine($"未知命令：{command}");
        PrintUsage();
        return 1;
    }

    private static void PrintUsage()
    {
        Console.OutputEncoding = new UTF8Encoding(false);
        Console.WriteLine(
            """
            Transtopdf.Samples —— 手工验证命令行

            用法：
              convert <输入文件...> <输出.pdf>   单个文档转换；或把多张 JPG/PNG 按顺序合并为一本 PDF
              batch   <样本目录> <输出目录>      递归转换目录内所有支持的样本，各自生成同名 .pdf
              --help                             显示本帮助

            支持的输入：
              .docx  .pptx  .xlsx  .txt  .md / .markdown  .csv  .tsv  .odt  .ods  .odp  .jpg / .jpeg / .png

            示例：
              dotnet run --project src/Transtopdf.Samples -c Release -- convert tests/samples/docx/S1-中文排版与字体.docx scripts/tmp/S1.pdf
              dotnet run --project src/Transtopdf.Samples -c Release -- convert tests/samples/image/01-封面样例.jpg tests/samples/image/02-横向图表样例.png scripts/tmp/图片合集.pdf
              dotnet run --project src/Transtopdf.Samples -c Release -- batch tests/samples scripts/tmp/out
            """);
    }

    private static int RunConvert(string[] args)
    {
        if (args.Length < 2)
        {
            Console.Error.WriteLine("convert 需要至少 1 个输入文件与 1 个输出路径。");
            PrintUsage();
            return 1;
        }

        string outputPath = args[^1];
        string[] inputs = args[..^1];

        string? outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
        if (!string.IsNullOrEmpty(outputDir))
            Directory.CreateDirectory(outputDir);

        if (inputs.Length > 1)
        {
            // 多输入只支持图片：多张 JPG/PNG 按传入顺序合并为一本 PDF。
            foreach (string input in inputs)
            {
                if (!IsImage(input))
                {
                    Console.Error.WriteLine($"多文件合并仅支持图片（JPG/PNG），不支持：{input}");
                    return 1;
                }
            }

            EnsureExists(inputs);
            ImageConverter.Convert(inputs, outputPath);
            Report($"{inputs.Length} 张图片合并", outputPath);
            return 0;
        }

        string single = inputs[0];
        if (!File.Exists(single))
        {
            Console.Error.WriteLine($"输入文件不存在：{single}");
            return 1;
        }

        string ext = Path.GetExtension(single).ToLowerInvariant();
        switch (ext)
        {
            case ".docx":
                DocxConverter.Convert(single, outputPath);
                break;
            case ".pptx":
                PptxConverter.Convert(single, outputPath);
                break;
            case ".xlsx":
                XlsxConverter.Convert(single, outputPath);
                break;
            case ".txt":
                TxtConverter.Convert(single, outputPath);
                break;
            case ".md":
            case ".markdown":
                MarkdownConverter.Convert(single, outputPath);
                break;
            case ".csv":
                CsvConverter.Convert(single, outputPath);
                break;
            case ".tsv":
                TsvConverter.Convert(single, outputPath);
                break;
            case ".odt":
                OdtConverter.Convert(single, outputPath);
                break;
            case ".ods":
                OdsConverter.Convert(single, outputPath);
                break;
            case ".odp":
                OdpConverter.Convert(single, outputPath);
                break;
            case ".jpg":
            case ".jpeg":
            case ".png":
                ImageConverter.Convert(single, outputPath);
                break;
            default:
                Console.Error.WriteLine(
                    $"不支持的输入类型：{ext}（支持 .docx/.pptx/.xlsx/.txt/.md/.csv/.tsv/.odt/.ods/.odp/.jpg/.jpeg/.png）");
                return 1;
        }

        Report(Path.GetFileName(single), outputPath);
        return 0;
    }

    private static int RunBatch(string[] args)
    {
        if (args.Length != 2)
        {
            Console.Error.WriteLine("batch 需要 <样本目录> <输出目录> 两个参数。");
            PrintUsage();
            return 1;
        }

        string sourceDir = Path.GetFullPath(args[0]);
        string outDir = Path.GetFullPath(args[1]);
        if (!Directory.Exists(sourceDir))
        {
            Console.Error.WriteLine($"样本目录不存在：{sourceDir}");
            return 1;
        }

        Directory.CreateDirectory(outDir);

        string[] files = Directory
            .EnumerateFiles(sourceDir, "*", SearchOption.AllDirectories)
            .OrderBy(p => p, StringComparer.OrdinalIgnoreCase)
            .ToArray();

        int ok = 0, skipped = 0, failed = 0;
        foreach (string file in files)
        {
            string ext = Path.GetExtension(file).ToLowerInvariant();
            if (!IsSupported(ext))
            {
                skipped++;
                continue;
            }

            string relative = Path.GetRelativePath(sourceDir, file);
            string target = Path.Combine(outDir, Path.ChangeExtension(relative, ".pdf"));
            Directory.CreateDirectory(Path.GetDirectoryName(target)!);

            try
            {
                // Markdown 走路径重载：相对路径图片自动按源 md 所在目录解析。
                ConvertByExtension(file, target);
                ok++;
                Report(relative, target);
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or ConversionException)
            {
                failed++;
                Console.Error.WriteLine($"[失败] {relative}：{ex.Message}");
            }
        }

        Console.WriteLine($"完成：成功 {ok}，跳过 {skipped}（非支持类型），失败 {failed}。输出目录：{outDir}");
        return failed == 0 ? 0 : 1;
    }

    private static void ConvertByExtension(string input, string output)
    {
        switch (Path.GetExtension(input).ToLowerInvariant())
        {
            case ".docx":
                DocxConverter.Convert(input, output);
                break;
            case ".pptx":
                PptxConverter.Convert(input, output);
                break;
            case ".xlsx":
                XlsxConverter.Convert(input, output);
                break;
            case ".txt":
                TxtConverter.Convert(input, output);
                break;
            case ".md":
            case ".markdown":
                MarkdownConverter.Convert(input, output);
                break;
            case ".csv":
                CsvConverter.Convert(input, output);
                break;
            case ".tsv":
                TsvConverter.Convert(input, output);
                break;
            case ".odt":
                OdtConverter.Convert(input, output);
                break;
            case ".ods":
                OdsConverter.Convert(input, output);
                break;
            case ".odp":
                OdpConverter.Convert(input, output);
                break;
            case ".jpg":
            case ".jpeg":
            case ".png":
                ImageConverter.Convert(input, output);
                break;
            default:
                throw new ArgumentOutOfRangeException(nameof(input), input, "非支持类型不应进入转换。");
        }
    }

    private static bool IsImage(string path)
    {
        string ext = Path.GetExtension(path).ToLowerInvariant();
        return ext is ".jpg" or ".jpeg" or ".png";
    }

    private static bool IsSupported(string ext) =>
        ext is ".docx" or ".pptx" or ".xlsx" or ".txt" or ".md" or ".markdown"
            or ".csv" or ".tsv" or ".odt" or ".ods" or ".odp"
            or ".jpg" or ".jpeg" or ".png";

    private static void EnsureExists(string[] inputs)
    {
        foreach (string input in inputs)
        {
            if (!File.Exists(input))
                throw new FileNotFoundException($"输入文件不存在：{input}", input);
        }
    }

    private static void Report(string label, string outputPath)
    {
        long size = File.Exists(outputPath) ? new FileInfo(outputPath).Length : 0;
        Console.WriteLine($"[OK] {label} → {outputPath}（{size:N0} B）");
    }
}
