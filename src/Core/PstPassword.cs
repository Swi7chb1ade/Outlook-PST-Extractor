using System.Buffers.Binary;

namespace PstExtractor.Core;

public enum PasswordState
{
    None,
    Protected,

    /// <summary>The file is locked, damaged or in a format this reader does not cover.</summary>
    Unknown
}

/// <summary>
/// Checks whether a PST has a password without opening it in Outlook. The message
/// store's PidTagPstPassword property is zero or missing when there is none.
/// Layouts are from Microsoft's [MS-PST] specification.
/// </summary>
public static class PstPassword
{
    private const uint HeaderMagic = 0x4E444221; // "!BDN"
    private const ulong MessageStoreNodeId = 0x21;
    private const ushort PstPasswordPropertyId = 0x67FF;
    private const int PageSize = 512;
    private const int MaxTreeDepth = 16;

    public static PasswordState Detect(string path)
    {
        try
        {
            // Unbuffered: Outlook locks bytes just past the header of an open PST, and read-ahead would hit them.
            using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete, bufferSize: 0);
            var reader = new Reader(stream);
            return reader.ReadPasswordHash() == 0 ? PasswordState.None : PasswordState.Protected;
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or InvalidDataException or ArgumentException)
        {
            return PasswordState.Unknown;
        }
    }

    private sealed class Reader
    {
        private readonly Stream _stream;
        private readonly bool _unicode;
        private readonly byte _encryption;
        private readonly long _nodeTree;
        private readonly long _blockTree;

        public Reader(Stream stream)
        {
            _stream = stream;
            var header = Read(0, 520);
            var version = BinaryPrimitives.ReadUInt16LittleEndian(header.AsSpan(10));
            if (BinaryPrimitives.ReadUInt32LittleEndian(header) != HeaderMagic || version is not (14 or 15 or 23))
            {
                throw new InvalidDataException("Not a supported PST file.");
            }

            _unicode = version == 23;
            _nodeTree = (long)Id(header, _unicode ? 224 : 188);
            _blockTree = (long)Id(header, _unicode ? 240 : 196);
            _encryption = header[_unicode ? 513 : 461];
        }

        private int IdSize => _unicode ? 8 : 4;

        public uint ReadPasswordHash()
        {
            // Node entry: node ID, data block ID. Block entry: block ID, offset, size.
            var node = FindEntry(_nodeTree, MessageStoreNodeId, 0);
            var blockId = Id(node, IdSize);
            if ((blockId & 2) != 0)
            {
                throw new InvalidDataException("The message store spans several blocks.");
            }

            var block = FindEntry(_blockTree, blockId, 1);
            var size = BinaryPrimitives.ReadUInt16LittleEndian(block.AsSpan(IdSize * 2));
            var heap = Read((long)Id(block, IdSize), size);
            Decode(heap);

            if (heap.Length < 12 || heap[2] != 0xEC || heap[3] != 0xBC)
            {
                throw new InvalidDataException("The message store is not a property list.");
            }

            var tree = HeapItem(heap, BinaryPrimitives.ReadUInt32LittleEndian(heap.AsSpan(4)));
            if (tree.Length < 8 || tree[0] != 0xB5 || tree[1] != 2 || tree[2] != 6 || tree[3] != 0)
            {
                throw new InvalidDataException("The property list has an unexpected layout.");
            }

            // Property record: ID (2 bytes), type (2 bytes), value (4 bytes).
            var records = HeapItem(heap, BinaryPrimitives.ReadUInt32LittleEndian(tree[4..]));
            for (; records.Length >= 8; records = records[8..])
            {
                if (BinaryPrimitives.ReadUInt16LittleEndian(records) == PstPasswordPropertyId)
                {
                    return BinaryPrimitives.ReadUInt32LittleEndian(records[4..]);
                }
            }

            return 0;
        }

        private byte[] FindEntry(long pageOffset, ulong key, ulong ignoredBits)
        {
            for (var depth = 0; depth < MaxTreeDepth; depth++)
            {
                var page = Read(pageOffset, PageSize);
                var footer = _unicode ? 488 : 496;
                int count = page[footer], entrySize = page[footer + 2], level = page[footer + 3];
                if (entrySize < IdSize * 3 - (level == 0 ? IdSize - 4 : 0) || count * entrySize > footer)
                {
                    throw new InvalidDataException("Damaged index page.");
                }

                var match = -1;
                for (var i = 0; i < count; i++)
                {
                    var entryKey = Id(page, i * entrySize) & ~ignoredBits;
                    if (level > 0 ? entryKey <= (key & ~ignoredBits) : entryKey == (key & ~ignoredBits))
                    {
                        match = i;
                    }
                }

                if (match < 0)
                {
                    throw new InvalidDataException("Index entry not found.");
                }

                var entry = page.AsSpan(match * entrySize, entrySize).ToArray();
                if (level == 0)
                {
                    return entry;
                }

                pageOffset = (long)Id(entry, IdSize * 2);
            }

            throw new InvalidDataException("Index is too deep.");
        }

        private static ReadOnlySpan<byte> HeapItem(byte[] heap, uint id)
        {
            // Bits 5-15 are a one-based index; higher bits select another heap block.
            var index = (int)(id >> 5) & 0x7FF;
            if (id >> 16 != 0 || index == 0)
            {
                throw new InvalidDataException("Heap item is outside the first block.");
            }

            var map = BinaryPrimitives.ReadUInt16LittleEndian(heap) + 4 + ((index - 1) * 2);
            var start = BinaryPrimitives.ReadUInt16LittleEndian(heap.AsSpan(map));
            var end = BinaryPrimitives.ReadUInt16LittleEndian(heap.AsSpan(map + 2));
            return heap.AsSpan(start, end - start);
        }

        private void Decode(byte[] data)
        {
            switch (_encryption)
            {
                case 0:
                    return;
                case 1:
                    for (var i = 0; i < data.Length; i++)
                    {
                        data[i] = PermuteTable[data[i]];
                    }

                    return;
                default:
                    throw new InvalidDataException("Unsupported block encoding.");
            }
        }

        private ulong Id(byte[] data, int offset) => _unicode
            ? BinaryPrimitives.ReadUInt64LittleEndian(data.AsSpan(offset))
            : BinaryPrimitives.ReadUInt32LittleEndian(data.AsSpan(offset));

        private byte[] Read(long offset, int count)
        {
            var buffer = new byte[count];
            _stream.Position = offset;
            _stream.ReadExactly(buffer);
            return buffer;
        }
    }

    // Decoding table for "compressible encryption", the PST default ([MS-PST] 5.1).
    private static readonly byte[] PermuteTable = Convert.FromHexString(
        "47F1B4E60B6A7248854E9EEBE2F89453E0BBA002E85A09ABDBE3BAC67CC310DD" +
        "39059630F53760828CC9134A6B1DF3FB8F2697CA911701C4322D6E3195FFD923" +
        "D1005E79DC443B1A28C5615720903D83B943BE67D2464276C06D5B7EB20F1629" +
        "3CA903540DDA5DDFF6B7C762CD8D06D3695C86D614F7A56675ACB1E94521700C" +
        "879F74A4224C6FBF1F56AA2EB3783350B0A392BCCF191CA763CB1E4D3E4B1B9B" +
        "4FE7F0EEAD3AB55904EA40552551E57A893868527BFC27AED7BDFA07F4CC8E5FEF359C842B15D5773449B6120A7F7188FD9D18417D93D8582CCEFE24AFDEB836" +
        "C8A180A69998A82F0E816573E4C2A28AD4E111D0088B2AF2ED9A643FC16CF9EC");
}
