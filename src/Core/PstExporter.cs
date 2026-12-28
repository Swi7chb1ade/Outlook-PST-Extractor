using System.Runtime.InteropServices;

namespace PstExtractor.Core;

public sealed record ExportResult(int Exported, int Skipped, int Failed);

/// <summary>Receives updates on the thread that runs the export.</summary>
public interface IExportObserver
{
    void StoreOpened();

    void Progress(string folder, int exported);

    void Error(string message);
}

/// <summary>Exports the mail items in a PST to .msg files through Outlook.</summary>
public static class PstExporter
{
    private const string DefaultSubject = "No Subject";
    private const int OlObjectClassMail = 43;
    private const int OlSaveAsTypeMsgUnicode = 9;

    /// <summary>Runs the export. Call this from an STA thread.</summary>
    public static ExportResult Export(string pstPath, string outputPath, IExportObserver observer, CancellationToken cancellationToken = default)
    {
        object? application = null;
        object? session = null;

        try
        {
            Directory.CreateDirectory(outputPath);

            var outlookType = Type.GetTypeFromProgID("Outlook.Application")
                ?? throw new InvalidOperationException("Microsoft Outlook is not installed or is not registered correctly.");

            application = Activator.CreateInstance(outlookType)
                ?? throw new InvalidOperationException("Unable to start Microsoft Outlook.");

            session = application.GetType().InvokeMember("Session", System.Reflection.BindingFlags.GetProperty, null, application, null)
                ?? throw new InvalidOperationException("Unable to access the Outlook MAPI session.");

            return ExportStore(session, pstPath, outputPath, observer, cancellationToken);
        }
        finally
        {
            ReleaseComObject(session);
            ReleaseComObject(application);
        }
    }

    private static ExportResult ExportStore(object session, string pstPath, string outputPath, IExportObserver observer, CancellationToken cancellationToken)
    {
        object? store = null;
        object? rootFolder = null;
        var addedStore = false;

        try
        {
            // Only a PST that this app opened is removed from Outlook afterwards.
            store = FindStore(session, pstPath);
            if (store is null)
            {
                session.GetType().InvokeMember("AddStore", System.Reflection.BindingFlags.InvokeMethod, null, session, [pstPath]);
                addedStore = true;
                store = FindStore(session, pstPath)
                    ?? throw new InvalidOperationException($"Unable to open PST store: {pstPath}");
            }

            rootFolder = store.GetType().InvokeMember("GetRootFolder", System.Reflection.BindingFlags.InvokeMethod, null, store, null)
                ?? throw new InvalidOperationException("Unable to read the root folder from the PST.");

            observer.StoreOpened();

            var exporter = new MailExporter(observer, cancellationToken);
            exporter.ExportFolder(rootFolder, outputPath);
            return new ExportResult(exporter.ExportedCount, exporter.SkippedItemCount, exporter.FailedCount);
        }
        finally
        {
            if (addedStore && rootFolder is not null)
            {
                try
                {
                    session.GetType().InvokeMember("RemoveStore", System.Reflection.BindingFlags.InvokeMethod, null, session, [rootFolder]);
                }
                catch
                {
                }
            }

            ReleaseComObject(rootFolder);
            ReleaseComObject(store);
        }
    }

    private static object? FindStore(object session, string pstPath)
    {
        var normalizedPstPath = Path.GetFullPath(pstPath);
        object? stores = null;

        try
        {
            stores = session.GetType().InvokeMember("Stores", System.Reflection.BindingFlags.GetProperty, null, session, null);
            var count = Convert.ToInt32(stores!.GetType().InvokeMember("Count", System.Reflection.BindingFlags.GetProperty, null, stores, null));

            for (var i = 1; i <= count; i++)
            {
                object? candidate = null;
                try
                {
                    candidate = stores.GetType().InvokeMember("Item", System.Reflection.BindingFlags.GetProperty, null, stores, [i]);
                    var filePath = candidate?.GetType().InvokeMember("FilePath", System.Reflection.BindingFlags.GetProperty, null, candidate, null) as string;
                    if (candidate is not null &&
                        !string.IsNullOrWhiteSpace(filePath) &&
                        string.Equals(Path.GetFullPath(filePath), normalizedPstPath, StringComparison.OrdinalIgnoreCase))
                    {
                        return candidate;
                    }
                }
                catch (Exception ex) when (!IsOutlookUnavailable(ex))
                {
                    // Some stores do not expose a file path, so they cannot be the PST.
                }

                ReleaseComObject(candidate);
            }
        }
        finally
        {
            ReleaseComObject(stores);
        }

        return null;
    }

    // Once Outlook has closed or crashed, every further call would fail too.
    private static bool IsOutlookUnavailable(Exception ex) =>
        ex.GetBaseException().HResult is
            unchecked((int)0x800706BA) or // RPC server unavailable
            unchecked((int)0x800706BE) or // RPC call failed
            unchecked((int)0x80010108);   // Object disconnected from its clients

    private static void ReleaseComObject(object? value)
    {
        if (value is not null && Marshal.IsComObject(value))
        {
            Marshal.FinalReleaseComObject(value);
        }
    }

    private sealed class MailExporter(IExportObserver observer, CancellationToken cancellationToken)
    {
        private const int MaxNameLength = 120;
        private const int MinNameLength = 20;
        private const int MaxOutlookPathLength = 259;

        public int ExportedCount { get; private set; }

        public int SkippedItemCount { get; private set; }

        public int FailedCount { get; private set; }

        public void ExportFolder(object folder, string parentOutputPath)
        {
            var folderName = folder.GetType().InvokeMember("Name", System.Reflection.BindingFlags.GetProperty, null, folder, null) as string;
            var currentOutputPath = CreateFolderPath(parentOutputPath, folderName ?? "Root");
            observer.Progress(folderName ?? "Root", ExportedCount);

            TryExport(() => ExportItems(folder, currentOutputPath), $"items in {currentOutputPath}");
            TryExport(() => ExportSubfolders(folder, currentOutputPath), $"subfolders of {currentOutputPath}");
        }

        private void TryExport(Action export, string description)
        {
            try
            {
                export();
            }
            catch (Exception ex) when (ex is not OperationCanceledException && !IsOutlookUnavailable(ex))
            {
                FailedCount++;
                observer.Error($"Failed to export {description}: {ex.GetBaseException().Message}");
            }
        }

        private void ExportItems(object folder, string outputPath)
        {
            object? items = null;

            try
            {
                items = folder.GetType().InvokeMember("Items", System.Reflection.BindingFlags.GetProperty, null, folder, null);
                var count = Convert.ToInt32(items!.GetType().InvokeMember("Count", System.Reflection.BindingFlags.GetProperty, null, items, null));

                for (var i = 1; i <= count; i++)
                {
                    var index = i;
                    TryExport(() => ExportItem(items, index, outputPath), $"item {index} in {outputPath}");
                }
            }
            finally
            {
                ReleaseComObject(items);
            }
        }

        private void ExportItem(object items, int index, string outputPath)
        {
            cancellationToken.ThrowIfCancellationRequested();

            object? item = null;
            try
            {
                item = items.GetType().InvokeMember("Item", System.Reflection.BindingFlags.GetProperty, null, items, [index]);
                var objectClass = Convert.ToInt32(item?.GetType().InvokeMember("Class", System.Reflection.BindingFlags.GetProperty, null, item, null));

                if (objectClass == OlObjectClassMail)
                {
                    ExportMailItem(item!, outputPath);
                    observer.Progress(Path.GetFileName(outputPath), ExportedCount);
                }
                else
                {
                    SkippedItemCount++;
                }
            }
            finally
            {
                ReleaseComObject(item);
            }
        }

        private void ExportSubfolders(object folder, string outputPath)
        {
            object? folders = null;

            try
            {
                folders = folder.GetType().InvokeMember("Folders", System.Reflection.BindingFlags.GetProperty, null, folder, null);
                var count = Convert.ToInt32(folders!.GetType().InvokeMember("Count", System.Reflection.BindingFlags.GetProperty, null, folders, null));

                for (var i = 1; i <= count; i++)
                {
                    var index = i;
                    TryExport(() => ExportSubfolder(folders, index, outputPath), $"subfolder {index} of {outputPath}");
                }
            }
            finally
            {
                ReleaseComObject(folders);
            }
        }

        private void ExportSubfolder(object folders, int index, string outputPath)
        {
            object? childFolder = null;
            try
            {
                childFolder = folders.GetType().InvokeMember("Item", System.Reflection.BindingFlags.GetProperty, null, folders, [index]);
                if (childFolder is not null)
                {
                    ExportFolder(childFolder, outputPath);
                }
            }
            finally
            {
                ReleaseComObject(childFolder);
            }
        }

        private void ExportMailItem(object mailItem, string outputPath)
        {
            var subject = mailItem.GetType().InvokeMember("Subject", System.Reflection.BindingFlags.GetProperty, null, mailItem, null) as string;
            var baseFileName = SanitizeName(string.IsNullOrWhiteSpace(subject) ? DefaultSubject : subject);
            var filePath = GetUniquePath(outputPath, baseFileName, ".msg");

            // Outlook cannot save to long paths, but .NET can move a file to one.
            var savePath = filePath.Length <= MaxOutlookPathLength
                ? filePath
                : Path.Combine(Path.GetTempPath(), $"{Guid.NewGuid():N}.msg");

            try
            {
                mailItem.GetType().InvokeMember("SaveAs", System.Reflection.BindingFlags.InvokeMethod, null, mailItem, [savePath, OlSaveAsTypeMsgUnicode]);
                if (savePath != filePath)
                {
                    File.Move(savePath, filePath);
                }
            }
            catch
            {
                DeletePartialFile(savePath);
                throw;
            }

            ExportedCount++;
        }

        private void DeletePartialFile(string path)
        {
            try
            {
                File.Delete(path);
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                observer.Error($"Could not delete incomplete file {path}: {ex.Message}");
            }
        }

        private static string CreateFolderPath(string parentOutputPath, string folderName)
        {
            var safeFolderName = SanitizeName(string.IsNullOrWhiteSpace(folderName) ? "Root" : folderName);
            var folderPath = GetUniqueDirectoryPath(parentOutputPath, safeFolderName);
            Directory.CreateDirectory(folderPath);
            return folderPath;
        }

        private static string GetUniqueDirectoryPath(string parentPath, string baseName)
        {
            var candidate = Path.Combine(parentPath, baseName);
            if (!Directory.Exists(candidate))
            {
                return candidate;
            }

            for (var index = 1; ; index++)
            {
                candidate = Path.Combine(parentPath, $"{baseName} ({index})");
                if (!Directory.Exists(candidate))
                {
                    return candidate;
                }
            }
        }

        private static string GetUniquePath(string directoryPath, string baseName, string extension)
        {
            for (var index = 0; ; index++)
            {
                var suffix = index == 0 ? extension : $" ({index}){extension}";

                // Shorten the name where that keeps the full path within Outlook's limit.
                var availableLength = MaxOutlookPathLength - directoryPath.Length - 1 - suffix.Length;
                var name = Shorten(baseName, Math.Clamp(availableLength, MinNameLength, MaxNameLength));
                var candidate = Path.Combine(directoryPath, $"{name}{suffix}");
                if (!File.Exists(candidate))
                {
                    return candidate;
                }
            }
        }

        private static string Shorten(string value, int maxLength)
        {
            if (value.Length <= maxLength)
            {
                return value;
            }

            // Do not cut an emoji or other surrogate pair in half.
            var length = char.IsHighSurrogate(value[maxLength - 1]) ? maxLength - 1 : maxLength;
            return value[..length].TrimEnd('.', ' ');
        }

        private static string SanitizeName(string value)
        {
            var invalidChars = Path.GetInvalidFileNameChars();
            var sanitizedChars = value
                .Select(ch => invalidChars.Contains(ch) ? '_' : ch)
                .ToArray();

            var sanitized = new string(sanitizedChars).Trim().TrimEnd('.', ' ');

            if (string.IsNullOrWhiteSpace(sanitized))
            {
                return DefaultSubject;
            }

            if (IsReservedWindowsName(sanitized))
            {
                sanitized = $"{sanitized}_";
            }

            return Shorten(sanitized, MaxNameLength);
        }

        private static bool IsReservedWindowsName(string value)
        {
            var reservedNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
            {
                "CON",
                "PRN",
                "AUX",
                "NUL",
                "COM1",
                "COM2",
                "COM3",
                "COM4",
                "COM5",
                "COM6",
                "COM7",
                "COM8",
                "COM9",
                "LPT1",
                "LPT2",
                "LPT3",
                "LPT4",
                "LPT5",
                "LPT6",
                "LPT7",
                "LPT8",
                "LPT9"
            };

            return reservedNames.Contains(value);
        }
    }
}
