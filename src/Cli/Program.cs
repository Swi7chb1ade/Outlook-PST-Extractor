using PstExtractor.Core;

namespace PSTExporterApp;

internal static class Program
{
    private const int ExitFailed = 1;
    private const int ExitPartial = 2;

    [STAThread]
    private static int Main(string[] args)
    {
        if (HasHelpArgument(args))
        {
            PrintUsage();
            return 0;
        }

        if (args.Length != 2)
        {
            PrintUsage();
            return ExitFailed;
        }

        var pstPath = Path.GetFullPath(args[0]);
        var outputPath = Path.GetFullPath(args[1]);

        if (!File.Exists(pstPath))
        {
            Console.Error.WriteLine($"PST file not found: {pstPath}");
            return ExitFailed;
        }

        Console.WriteLine("Opening PST in Outlook...");
        if (PstPassword.Detect(pstPath) != PasswordState.None)
        {
            Console.WriteLine("If the PST is password protected, Outlook may show a password prompt.");
            Console.WriteLine("If you do not see it, check behind other windows and complete it to continue.");
        }

        Console.WriteLine();

        ExportResult result;
        try
        {
            result = PstExporter.Export(pstPath, outputPath, new ConsoleObserver());
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine(ex.GetBaseException().Message);
            return ExitFailed;
        }

        Console.WriteLine($"Exported {result.Exported} mail item(s) to {outputPath}");
        if (result.Skipped > 0)
        {
            Console.WriteLine($"Skipped {result.Skipped} non-mail item(s).");
        }

        if (result.Failed > 0)
        {
            Console.Error.WriteLine($"Failed to export {result.Failed} item(s) or folder(s). See the errors above.");
            return ExitPartial;
        }

        return 0;
    }

    private static bool HasHelpArgument(IEnumerable<string> args) =>
        args.Any(arg => string.Equals(arg, "--help", StringComparison.OrdinalIgnoreCase) ||
                        string.Equals(arg, "-h", StringComparison.OrdinalIgnoreCase) ||
                        string.Equals(arg, "/?", StringComparison.OrdinalIgnoreCase));

    private static void PrintUsage()
    {
        Console.WriteLine("Usage:");
        Console.WriteLine("  PSTExporterApp.exe <path-to-pst> <output-folder>");
        Console.WriteLine();
        Console.WriteLine("Example:");
        Console.WriteLine(@"  PSTExporterApp.exe C:\Mail\archive.pst C:\Exports\archive");
        Console.WriteLine();
        Console.WriteLine("Requirements:");
        Console.WriteLine("  Microsoft Outlook must be installed on this machine.");
    }

    private sealed class ConsoleObserver : IExportObserver
    {
        public void StoreOpened()
        {
        }

        public void Progress(string folder, int exported)
        {
        }

        public void Error(string message) => Console.Error.WriteLine(message);
    }
}
