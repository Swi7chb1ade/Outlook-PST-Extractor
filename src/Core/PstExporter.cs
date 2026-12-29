using System.Globalization;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;

namespace PstExtractor.Core;

/// <summary>What to export. Everything else in the PST is skipped and counted.</summary>
[Flags]
public enum ItemKinds
{
    None = 0,

    /// <summary>Emails, saved as .msg.</summary>
    Emails = 1,

    /// <summary>
    /// Contacts, saved as .vcf, and contact groups, saved as .msg. A contact with attached files
    /// also gets a .msg copy, because .vcf cannot hold them.
    /// </summary>
    Contacts = 2,

    /// <summary>
    /// Calendar items, saved as .ics, and meeting and sharing invites, saved as .msg. A calendar item
    /// with an attached email or other embedded item also gets a .msg copy, because .ics cannot hold it.
    /// </summary>
    Calendar = 4,

    All = Emails | Contacts | Calendar
}

public sealed record ExportResult(int Emails, int Contacts, int CalendarItems, int Skipped, int Failed)
{
    public int Exported => Emails + Contacts + CalendarItems;
}

/// <param name="Folder">The folder being exported.</param>
/// <param name="Exported">Items saved so far.</param>
/// <param name="Processed">Items handled so far, including skipped and failed ones.</param>
/// <param name="Total">Items in the whole PST.</param>
public sealed record ExportProgress(string Folder, int Exported, int Processed, int Total);

/// <summary>Receives updates on the thread that runs the export.</summary>
public interface IExportObserver
{
    void StoreOpened();

    /// <summary>Outlook is answering, during steps that have no progress to report.</summary>
    void Working()
    {
    }

    void Progress(ExportProgress progress);

    void Error(string message);

    /// <summary>The PST was opened for the export but is, or may be, still open in Outlook.</summary>
    void StoreNotClosed(string message);
}

/// <summary>Exports the items in a PST to separate files through Outlook.</summary>
public static class PstExporter
{
    private const int ServerExecutionFailed = unchecked((int)0x80080005);
    private static readonly TimeSpan BusyTimeout = TimeSpan.FromMinutes(2);
    private static readonly TimeSpan CleanupBusyTimeout = TimeSpan.FromSeconds(10);

    /// <summary>Runs the export. Call this from an STA thread.</summary>
    public static ExportResult Export(string pstPath, string outputPath, ItemKinds kinds, IExportObserver observer, CancellationToken cancellationToken = default)
    {
        // Outlook would create a new, empty PST if the file did not exist.
        if (!File.Exists(pstPath))
        {
            throw new FileNotFoundException($"PST file not found: {pstPath}");
        }

        object? application = null;
        object? session = null;

        try
        {
            Directory.CreateDirectory(outputPath);

            var outlookType = Type.GetTypeFromProgID("Outlook.Application")
                ?? throw new InvalidOperationException("Microsoft Outlook is not installed or is not registered correctly.");

            application = StartOutlook(outlookType);
            cancellationToken.ThrowIfCancellationRequested();
            session = new OutlookCom(BusyTimeout, cancellationToken).Get(application, "Session")
                ?? throw new InvalidOperationException("Unable to access the Outlook MAPI session.");

            return ExportStore(session, pstPath, outputPath, kinds, observer, cancellationToken);
        }
        finally
        {
            OutlookCom.Release(session);
            OutlookCom.Release(application);
        }
    }

    private static object StartOutlook(Type outlookType)
    {
        try
        {
            return Activator.CreateInstance(outlookType)
                ?? throw new InvalidOperationException("Unable to start Microsoft Outlook.");
        }
        catch (COMException ex) when (ex.HResult == ServerExecutionFailed)
        {
            throw new InvalidOperationException("Unable to connect to Outlook. If only one of Outlook and this app is running as administrator, restart it so both run the same way.");
        }
    }

    private static ExportResult ExportStore(object session, string pstPath, string outputPath, ItemKinds kinds, IExportObserver observer, CancellationToken cancellationToken)
    {
        var com = new OutlookCom(BusyTimeout, cancellationToken);
        object? store = null;
        object? rootFolder = null;
        List<string?>? idsBeforeAdding = null;
        string? addedId = null;
        var added = false;

        try
        {
            store = FindStore(com, session, candidate => HasPath(com, candidate, pstPath));
            if (store is null)
            {
                var ids = StoreIds(com, session);
                try
                {
                    com.Call(session, "AddStore", pstPath);
                    added = true;
                }
                catch (Exception ex) when (ex is not OperationCanceledException && !OutlookCom.IsUnavailable(ex))
                {
                    idsBeforeAdding = ids; // Outlook may have opened the PST all the same.
                    throw;
                }

                idsBeforeAdding = ids;

                // With a store that could not be identified, only a higher count shows that the PST is new.
                var mayBeOld = ids.Contains(null) && StoreCount(com, session) <= ids.Count;

                store = FindStore(com, session, candidate => HasPath(com, candidate, pstPath))
                    ?? FindAddedStore(com, session, pstPath, ids, allowGuess: true)
                    ?? throw new InvalidOperationException($"Unable to find the PST in Outlook. If it is already open there, close it and try again: {pstPath}");

                addedId = StoreId(com, store);
                if (addedId is not null && (ids.Contains(addedId) || mayBeOld))
                {
                    idsBeforeAdding = null; // It was already open, so it stays open.
                }
            }

            rootFolder = com.Call(store, "GetRootFolder")
                ?? throw new InvalidOperationException("Unable to read the root folder from the PST.");

            observer.StoreOpened();

            using var awake = new KeepAwake();
            var exporter = new FolderExporter(com, kinds, observer, cancellationToken);
            exporter.Export(rootFolder, outputPath);
            return exporter.Result;
        }
        finally
        {
            OutlookCom.Release(rootFolder);
            OutlookCom.Release(store);

            if (idsBeforeAdding is not null)
            {
                CloseAddedStore(session, pstPath, idsBeforeAdding, addedId, mayGuess: added && store is null, observer);
            }
        }
    }

    // Only a PST that this app opened is removed from Outlook. This runs however the export
    // ended, so it finds the store again and ignores cancellation.
    private static void CloseAddedStore(object session, string pstPath, List<string?> idsBefore, string? addedId, bool mayGuess, IExportObserver observer)
    {
        var com = new OutlookCom(CleanupBusyTimeout, CancellationToken.None);
        object? store = null;
        object? rootFolder = null;

        try
        {
            // Stores can come and go during the export, so close exactly the one that was found.
            // Only guess if opening the PST was interrupted before it was found.
            if (addedId is not null)
            {
                store = FindStore(com, session, candidate => com.Get(candidate, "StoreID") as string == addedId);
            }

            store ??= FindAddedStore(com, session, pstPath, idsBefore, mayGuess);
            if (store is null)
            {
                var ids = StoreIds(com, session);
                var mayBeOpen = addedId is null
                    ? ids.Count > idsBefore.Count || (!idsBefore.Contains(null) && ids.Except(idsBefore).Any())
                    : ids.Count(id => id is null) > idsBefore.Count(id => id is null);
                if (mayBeOpen)
                {
                    observer.StoreNotClosed("The PST may still be open in Outlook. You can close it there yourself.");
                }

                return;
            }

            rootFolder = com.Call(store, "GetRootFolder")!;
            com.Call(session, "RemoveStore", rootFolder);
        }
        catch (Exception ex)
        {
            observer.StoreNotClosed($"The PST could not be closed in Outlook. You can close it there yourself. {ex.GetBaseException().Message}");
        }
        finally
        {
            OutlookCom.Release(rootFolder);
            OutlookCom.Release(store);
        }
    }

    private static bool HasPath(OutlookCom com, object store, string pstPath) =>
        com.Get(store, "FilePath") is string path &&
        !string.IsNullOrWhiteSpace(path) &&
        string.Equals(Path.GetFullPath(path), Path.GetFullPath(pstPath), StringComparison.OrdinalIgnoreCase);

    // Finds the store that AddStore created, or null if none was created or it is not certain which.
    private static object? FindAddedStore(OutlookCom com, object session, string pstPath, List<string?> idsBefore, bool allowGuess)
    {
        var idsAfter = StoreIds(com, session);
        var hasMoreStores = idsAfter.Count > idsBefore.Count;
        if (idsBefore.Contains(null) && !hasMoreStores)
        {
            return null; // The PST may be the store that could not be identified, so already open.
        }

        var byPath = FindStore(com, session, candidate =>
            HasPath(com, candidate, pstPath) && com.Get(candidate, "StoreID") is string id && !idsBefore.Contains(id));
        if (byPath is not null)
        {
            return byPath;
        }

        // Outlook can report another form of the path, such as a network path for a mapped drive.
        // The only new store is then the PST, as long as every store could be identified.
        if (!allowGuess || !hasMoreStores || idsBefore.Contains(null) || idsAfter.Contains(null) || idsAfter.Except(idsBefore).ToList() is not [{ } newId])
        {
            return null;
        }

        return FindStore(com, session, candidate => com.Get(candidate, "StoreID") as string == newId);
    }

    private static string? StoreId(OutlookCom com, object store)
    {
        try
        {
            return com.Get(store, "StoreID") as string;
        }
        catch (Exception ex) when (ex is not OperationCanceledException && !OutlookCom.IsUnavailable(ex))
        {
            return null;
        }
    }

    private static int StoreCount(OutlookCom com, object session)
    {
        var stores = com.Get(session, "Stores")!;
        try
        {
            return com.GetInt(stores, "Count");
        }
        finally
        {
            OutlookCom.Release(stores);
        }
    }

    // One entry per store. A null marks a store whose ID could not be read.
    private static List<string?> StoreIds(OutlookCom com, object session)
    {
        var ids = new List<string?>();
        var stores = com.Get(session, "Stores")!;
        try
        {
            var count = com.GetInt(stores, "Count");
            for (var i = 1; i <= count; i++)
            {
                object? store = null;
                string? id = null;
                try
                {
                    store = com.Get(stores, "Item", i);
                    id = store is null ? null : com.Get(store, "StoreID") as string;
                }
                catch (Exception ex) when (ex is not OperationCanceledException && !OutlookCom.IsUnavailable(ex))
                {
                    // Recorded as null below.
                }
                finally
                {
                    OutlookCom.Release(store);
                }

                ids.Add(id);
            }
        }
        finally
        {
            OutlookCom.Release(stores);
        }

        return ids;
    }

    private static object? FindStore(OutlookCom com, object session, Func<object, bool> isMatch)
    {
        object? stores = null;

        try
        {
            stores = com.Get(session, "Stores")!;
            var count = com.GetInt(stores, "Count");

            for (var i = 1; i <= count; i++)
            {
                object? candidate = null;
                try
                {
                    candidate = com.Get(stores, "Item", i);
                    if (candidate is not null && isMatch(candidate))
                    {
                        return candidate;
                    }
                }
                catch (Exception ex) when (ex is not OperationCanceledException && !OutlookCom.IsUnavailable(ex))
                {
                    // Some stores do not expose these properties, so they cannot be the PST.
                }

                OutlookCom.Release(candidate);
            }
        }
        finally
        {
            OutlookCom.Release(stores);
        }

        return null;
    }

    private sealed class FolderRecord
    {
        public string Path = "";

        /// <summary>Items in the folder once it had been exported, or null if they could not be read.</summary>
        public int? ItemCount;
        public bool SubfoldersRead;
    }

    private sealed class FolderExporter(OutlookCom com, ItemKinds kinds, IExportObserver observer, CancellationToken cancellationToken)
    {
        // Outlook item classes (OlObjectClass).
        private const int AppointmentClass = 26;
        private const int ContactClass = 40;
        private const int MailClass = 43;
        private const int MeetingRequestClass = 53;
        private const int MeetingCancellationClass = 54;
        private const int MeetingDeclinedClass = 55;
        private const int MeetingAcceptedClass = 56;
        private const int MeetingTentativeClass = 57;
        private const int ContactGroupClass = 69;
        private const int SharingClass = 104;
        private const int MeetingForwardedClass = 181;

        // Outlook file formats (OlSaveAsType).
        private const int VCardFormat = 6;
        private const int ICalendarFormat = 8;
        private const int UnicodeMsgFormat = 9;

        private const int AttachedByValue = 1; // OlAttachmentType: an ordinary file
        private const string MsgExtension = ".msg";
        private const string ContactPictureName = "ContactPicture.jpg";
        private const string NoSubject = "No Subject";
        private const string NoName = "No Name";

        private const int MaxNameLength = 120;
        private const int MinNameLength = 20;
        private const int MaxOutlookPathLength = 259;
        private const int FileExists = unchecked((int)0x80070050);
        private const string LongestNumber = " (999999)"; // Room kept for the number after a repeated name

        private static readonly char[] InvalidNameChars = Path.GetInvalidFileNameChars();

        private static readonly HashSet<string> ReservedNames = new(StringComparer.OrdinalIgnoreCase)
        {
            "CON", "PRN", "AUX", "NUL",
            "COM1", "COM2", "COM3", "COM4", "COM5", "COM6", "COM7", "COM8", "COM9",
            "LPT1", "LPT2", "LPT3", "LPT4", "LPT5", "LPT6", "LPT7", "LPT8", "LPT9"
        };

        // The folders reached so far, by ID.
        private readonly Dictionary<string, FolderRecord> _folders = [];

        // The next number to try for each repeated name, so finding a free one stays fast.
        private readonly Dictionary<string, int> _nextNumber = new(StringComparer.OrdinalIgnoreCase);
        private int _processed;
        private int _total;

        private int _emails;
        private int _contacts;
        private int _calendarItems;
        private int _skipped;
        private int _failed;

        public ExportResult Result => new(_emails, _contacts, _calendarItems, _skipped, _failed);

        public void Export(object rootFolder, string outputPath)
        {
            _total = CountItems(rootFolder);
            ExportFolder(rootFolder, outputPath);

            if (FolderId(rootFolder) is { } id && _folders.TryGetValue(id, out var record))
            {
                ReportMissed(rootFolder, record);
            }
        }

        // Folders and items are read one after another, so any that the user adds or moves in Outlook
        // meanwhile can be passed over. This looks through the folders again for them.
        private void ReportMissed(object folder, FolderRecord record)
        {
            cancellationToken.ThrowIfCancellationRequested();
            observer.Working();

            CountWhereReadable(folder, "Items", (_, count) =>
            {
                if (count > record.ItemCount)
                {
                    ReportChanged(record.Path);
                }
            });

            // If the subfolders could not be read, that has been reported already.
            if (!record.SubfoldersRead)
            {
                return;
            }

            CountWhereReadable(folder, "Folders", (folders, count) =>
            {
                for (var i = 1; i <= count; i++)
                {
                    WithSubfolder(folders, i, child =>
                    {
                        if (FolderId(child) is not { } id)
                        {
                            return;
                        }

                        if (_folders.TryGetValue(id, out var childRecord))
                        {
                            ReportMissed(child, childRecord);
                            return;
                        }

                        _failed++;
                        var name = SanitizeName(TextOrNull(child, "Name"), "(name unreadable)");
                        observer.Error($"The folder {name} in {record.Path} may be missing, because folders changed in Outlook during the export. Export the PST again.");
                    });
                }
            });
        }

        private void ReportChanged(string outputPath)
        {
            _failed++;
            observer.Error($"{outputPath} changed in Outlook during the export, so some items may be missing. Export the PST again.");
        }

        private string? FolderId(object folder) => TextOrNull(folder, "EntryID");

        private string? TextOrNull(object target, string property)
        {
            try
            {
                return com.Get(target, property) as string;
            }
            catch (Exception ex) when (ex is not OperationCanceledException && !OutlookCom.IsUnavailable(ex))
            {
                return null;
            }
        }

        // Skips a subfolder that cannot be read. The export itself reports it.
        private void WithSubfolder(object folders, int index, Action<object> action)
        {
            object? child = null;
            try
            {
                child = com.Get(folders, "Item", index);
                if (child is not null)
                {
                    action(child);
                }
            }
            catch (Exception ex) when (ex is not OperationCanceledException && !OutlookCom.IsUnavailable(ex))
            {
                // Leave out only this folder.
            }
            finally
            {
                OutlookCom.Release(child);
            }
        }

        // Reads only the folder sizes, so this is quick even for a large PST.
        private int CountItems(object folder)
        {
            cancellationToken.ThrowIfCancellationRequested();
            observer.Working();

            var total = 0;
            CountWhereReadable(folder, "Items", (_, count) => total += count);
            CountWhereReadable(folder, "Folders", (folders, count) =>
            {
                for (var i = 1; i <= count; i++)
                {
                    WithSubfolder(folders, i, child => total += CountItems(child));
                }
            });
            return total;
        }

        private void CountWhereReadable(object folder, string collectionName, Action<object, int> count)
        {
            object? collection = null;
            try
            {
                collection = com.Get(folder, collectionName)!;
                count(collection, com.GetInt(collection, "Count"));
            }
            catch (Exception ex) when (ex is not OperationCanceledException && !OutlookCom.IsUnavailable(ex))
            {
                // The export itself reports folders that cannot be read.
            }
            finally
            {
                OutlookCom.Release(collection);
            }
        }

        private void ReportProgress(string folder) =>
            observer.Progress(new ExportProgress(folder, Result.Exported, _processed, Math.Max(_total, _processed)));

        private void ExportFolder(object folder, string parentOutputPath)
        {
            cancellationToken.ThrowIfCancellationRequested();

            var record = new FolderRecord();
            if (FolderId(folder) is { } id)
            {
                _folders[id] = record;
            }

            var folderName = com.Get(folder, "Name") as string;
            var currentOutputPath = CreateFolderPath(parentOutputPath, folderName ?? "Root");
            record.Path = currentOutputPath;
            ReportProgress(Path.GetFileName(currentOutputPath));

            TryExport(() => record.ItemCount = ExportItems(folder, currentOutputPath), $"items in {currentOutputPath}");
            TryExport(() =>
            {
                ExportSubfolders(folder, currentOutputPath);
                record.SubfoldersRead = true;
            }, $"subfolders of {currentOutputPath}");

            // Most folders hold only emails, so do not leave them behind empty when emails are not wanted.
            if (!kinds.HasFlag(ItemKinds.Emails) && !Directory.EnumerateFileSystemEntries(currentOutputPath).Any())
            {
                try
                {
                    Directory.Delete(currentOutputPath);
                }
                catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
                {
                    // Harmless: an empty folder is left behind.
                }
            }
        }

        private void TryExport(Action export, string description)
        {
            try
            {
                export();
            }
            catch (Exception ex) when (ex is not OperationCanceledException && !OutlookCom.IsUnavailable(ex))
            {
                _failed++;
                observer.Error($"Failed to export {description}: {ex.GetBaseException().Message}");
            }
        }

        // Returns how many items the folder held afterwards.
        private int ExportItems(object folder, string outputPath)
        {
            object? items = null;

            try
            {
                items = com.Get(folder, "Items");
                var count = com.GetInt(items!, "Count");
                var lastId = LastItemId(items!, count);

                for (var i = 1; i <= count; i++)
                {
                    var index = i;
                    TryExport(() => ExportItem(items!, index, outputPath), $"item {index} in {outputPath}");
                    _processed++;
                    ReportProgress(Path.GetFileName(outputPath));
                }

                // Items are read by position, so removing one in Outlook shifts the rest and can hide another.
                var countAfter = com.GetInt(items!, "Count");
                if (countAfter != count || LastItemId(items!, countAfter) != lastId)
                {
                    ReportChanged(outputPath);
                }

                return countAfter;
            }
            finally
            {
                OutlookCom.Release(items);
            }
        }

        private string? LastItemId(object items, int count)
        {
            object? item = null;
            try
            {
                item = count == 0 ? null : com.Get(items, "Item", count);
                return item is null ? null : com.Get(item, "EntryID") as string;
            }
            catch (Exception ex) when (ex is not OperationCanceledException && !OutlookCom.IsUnavailable(ex))
            {
                return null;
            }
            finally
            {
                OutlookCom.Release(item);
            }
        }

        private void ExportItem(object items, int index, string outputPath)
        {
            cancellationToken.ThrowIfCancellationRequested();

            object? item = null;
            try
            {
                item = com.Get(items, "Item", index);
                switch (item is null ? 0 : com.GetInt(item, "Class"))
                {
                    case MailClass when kinds.HasFlag(ItemKinds.Emails):
                        Save(item!, outputPath, Text(item!, "Subject"), NoSubject, MsgExtension, UnicodeMsgFormat);
                        _emails++;
                        break;

                    case ContactClass when kinds.HasFlag(ItemKinds.Contacts):
                        SaveWithCopy(item!, outputPath, ContactName(item!), NoName, ".vcf", VCardFormat, file => !IsContactPicture(file));
                        _contacts++;
                        break;

                    // vCard has no widely supported way to hold a group.
                    case ContactGroupClass when kinds.HasFlag(ItemKinds.Contacts):
                        Save(item!, outputPath, Text(item!, "DLName"), NoName, MsgExtension, UnicodeMsgFormat);
                        _contacts++;
                        break;

                    case AppointmentClass when kinds.HasFlag(ItemKinds.Calendar):
                        SaveWithCopy(item!, outputPath, AppointmentName(item!), NoSubject, ".ics", ICalendarFormat, file => com.GetInt(file, "Type") != AttachedByValue);
                        _calendarItems++;
                        break;

                    // These arrive as messages, and .msg keeps the sender and any note.
                    case MeetingRequestClass or MeetingCancellationClass or MeetingDeclinedClass or MeetingAcceptedClass
                        or MeetingTentativeClass or MeetingForwardedClass or SharingClass when kinds.HasFlag(ItemKinds.Calendar):
                        Save(item!, outputPath, Text(item!, "Subject"), NoSubject, MsgExtension, UnicodeMsgFormat);
                        _calendarItems++;
                        break;

                    default:
                        _skipped++;
                        break;
                }
            }
            finally
            {
                OutlookCom.Release(item);
            }
        }

        private void ExportSubfolders(object folder, string outputPath)
        {
            object? folders = null;

            try
            {
                folders = com.Get(folder, "Folders");
                var count = com.GetInt(folders!, "Count");

                for (var i = 1; i <= count; i++)
                {
                    var index = i;
                    TryExport(() => ExportSubfolder(folders!, index, outputPath), $"subfolder {index} of {outputPath}");
                }
            }
            finally
            {
                OutlookCom.Release(folders);
            }
        }

        private void ExportSubfolder(object folders, int index, string outputPath)
        {
            object? childFolder = null;
            try
            {
                childFolder = com.Get(folders, "Item", index);
                if (childFolder is not null)
                {
                    ExportFolder(childFolder, outputPath);
                }
            }
            finally
            {
                OutlookCom.Release(childFolder);
            }
        }

        private bool HasAttachment(object item, Func<object, bool> isMatch)
        {
            object? attachments = null;
            try
            {
                attachments = com.Get(item, "Attachments");
                var count = attachments is null ? 0 : com.GetInt(attachments, "Count");
                for (var i = 1; i <= count; i++)
                {
                    object? attachment = null;
                    try
                    {
                        attachment = com.Get(attachments!, "Item", i);
                        if (attachment is not null && isMatch(attachment))
                        {
                            return true;
                        }
                    }
                    finally
                    {
                        OutlookCom.Release(attachment);
                    }
                }

                return false;
            }
            finally
            {
                OutlookCom.Release(attachments);
            }
        }

        // Outlook keeps a contact's photo as an attachment, and .vcf does include that. FileName can
        // only be read for ordinary files.
        private bool IsContactPicture(object attachment) =>
            com.GetInt(attachment, "Type") == AttachedByValue &&
            string.Equals(Text(attachment, "FileName"), ContactPictureName, StringComparison.OrdinalIgnoreCase);

        private string? Text(object item, string property) =>
            com.Get(item, property) is string value && !string.IsNullOrWhiteSpace(value) ? value : null;

        private string? ContactName(object contact) =>
            Text(contact, "FullName") ?? Text(contact, "CompanyName") ?? Text(contact, "FileAs");

        // Starts with the date, so a calendar folder sorts in order.
        private string AppointmentName(object appointment)
        {
            var subject = Text(appointment, "Subject") ?? NoSubject;
            return com.Get(appointment, "Start") is DateTime start
                ? string.Create(CultureInfo.InvariantCulture, $"{start:yyyy-MM-dd} {subject}")
                : subject;
        }

        private void Save(object item, string outputPath, string? name, string nameIfBlank, string extension, int format) =>
            SaveTo(item, GetUniquePath(outputPath, SanitizeName(name, nameIfBlank), extension) + extension, format);

        // Also saves a .msg copy, under the same name, if the format cannot hold one of the attachments.
        private void SaveWithCopy(object item, string outputPath, string? name, string nameIfBlank, string extension, int format, Func<object, bool> needsCopy)
        {
            bool copy;
            try
            {
                copy = HasAttachment(item, needsCopy);
            }
            catch (Exception ex) when (ex is not OperationCanceledException && !OutlookCom.IsUnavailable(ex))
            {
                // Keep what can be saved, but report the item because an attachment may be missing.
                Save(item, outputPath, name, nameIfBlank, extension, format);
                throw;
            }

            if (!copy)
            {
                Save(item, outputPath, name, nameIfBlank, extension, format);
                return;
            }

            var path = GetUniquePath(outputPath, SanitizeName(name, nameIfBlank), extension, MsgExtension);
            SaveTo(item, path + extension, format);
            SaveTo(item, path + MsgExtension, UnicodeMsgFormat);
        }

        private void SaveTo(object item, string filePath, int format)
        {
            // Outlook cannot save to long paths, but .NET can copy a file to one.
            var isLong = filePath.Length > MaxOutlookPathLength;
            var savePath = isLong
                ? Path.Combine(Path.GetTempPath(), $"{Guid.NewGuid():N}{Path.GetExtension(filePath)}")
                : filePath;

            try
            {
                com.Call(item, "SaveAs", savePath, format);
            }
            catch
            {
                DeleteFile(savePath);
                throw;
            }

            if (isLong)
            {
                CopyFromTemp(savePath, filePath);
            }
        }

        // A copy takes on the output folder's permissions. A moved file would keep the temp folder's.
        private void CopyFromTemp(string tempPath, string filePath)
        {
            try
            {
                File.Copy(tempPath, filePath);
            }
            catch (Exception ex) when (ex.HResult != FileExists)
            {
                DeleteFile(filePath);
                throw;
            }
            finally
            {
                DeleteFile(tempPath);
            }
        }

        private void DeleteFile(string path)
        {
            try
            {
                File.Delete(path);
            }
            catch (DirectoryNotFoundException)
            {
                // The file has gone along with its folder.
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                observer.Error($"Could not delete incomplete or temporary file {path}: {ex.Message}");
            }
        }

        private static string CreateFolderPath(string parentOutputPath, string folderName)
        {
            // File Explorer shows a Windows feature, not the files, for a folder whose name ends in a dot and its ID.
            var safeFolderName = Regex.Replace(SanitizeName(folderName, "Root"), @"\.(?=\{[0-9A-Fa-f-]{36}\}$)", "_");
            var folderPath = GetUniqueDirectoryPath(parentOutputPath, safeFolderName);
            Directory.CreateDirectory(folderPath);
            return folderPath;
        }

        private static string GetUniqueDirectoryPath(string parentPath, string baseName)
        {
            var candidate = Path.Combine(parentPath, baseName);
            if (!Path.Exists(candidate))
            {
                return candidate;
            }

            for (var index = 1; ; index++)
            {
                candidate = Path.Combine(parentPath, $"{baseName} ({index})");
                if (!Path.Exists(candidate))
                {
                    return candidate;
                }
            }
        }

        // Returns a path without an extension that is free with every one of the extensions.
        private string GetUniquePath(string directoryPath, string baseName, params string[] extensions)
        {
            // Shorten the name where that keeps the full path within Outlook's limit.
            var availableLength = MaxOutlookPathLength - directoryPath.Length - 1 - extensions.Max(extension => extension.Length);
            var candidate = Path.Combine(directoryPath, ShortenToFit(baseName, availableLength));
            if (IsFree(candidate))
            {
                return candidate;
            }

            // Different names can be the same once shortened, so they share one name and one count.
            var name = ShortenToFit(baseName, availableLength - LongestNumber.Length);
            var key = Path.Combine(directoryPath, name + string.Concat(extensions));
            for (var index = _nextNumber.GetValueOrDefault(key, 1); ; index++)
            {
                candidate = Path.Combine(directoryPath, $"{name} ({index})");
                if (IsFree(candidate))
                {
                    _nextNumber[key] = index;
                    return candidate;
                }
            }

            bool IsFree(string path) => !extensions.Any(extension => Path.Exists(path + extension));
        }

        private static string ShortenToFit(string value, int availableLength)
        {
            var name = Shorten(value, Math.Clamp(availableLength, MinNameLength, MaxNameLength));
            return name.Length > 0 ? name : "_"; // A name that starts with many dots can lose everything.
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

        private static string SanitizeName(string? value, string nameIfBlank)
        {
            var sanitizedChars = (value ?? "")
                .Select(ch => InvalidNameChars.Contains(ch) ? '_' : ch)
                .ToArray();

            var sanitized = Shorten(new string(sanitizedChars).Trim().TrimEnd('.', ' '), MaxNameLength);

            if (string.IsNullOrWhiteSpace(sanitized))
            {
                return nameIfBlank;
            }

            // Some Windows versions also reserve these names when a dot and more text follow, as in "NUL.txt".
            var stem = sanitized.Split('.')[0].TrimEnd(' ');
            return ReservedNames.Contains(stem) ? $"{stem}_{sanitized[stem.Length..]}" : sanitized;
        }
    }
}
