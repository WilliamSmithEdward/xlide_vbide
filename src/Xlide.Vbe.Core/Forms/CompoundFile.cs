using System.Buffers.Binary;

namespace Xlide.Vbe.Core.Forms;

/// <summary>
/// A compound file (MS-CFB), read from bytes already in hand rather than off a handle - because
/// the bytes this product wants are `xl/vbaProject.bin`, which arrives out of a ZIP.
///
/// This is the mechanism and nothing above it: sectors, the FAT, the mini stream, and the
/// directory tree flattened to paths. What the streams inside MEAN is <see cref="SavedDesign"/>.
///
/// It exists because a workbook's saved VBA storage is the only place that says which properties a
/// developer actually changed, and reading it costs no COM, no export and no running Excel. The
/// harness twin is tools\harness\vba-storage.mjs, which is where the road was proven first.
/// </summary>
public sealed class CompoundFile
{
    private const ulong Signature = 0xE11AB1A1E011CFD0;
    private const uint EndOfChain = 0xFFFFFFFE;
    private const uint FreeSector = 0xFFFFFFFF;

    /// <summary>A runaway chain is a corrupt file, not a big one. No real VBA storage is anywhere
    /// near this, and a cycle in the FAT would otherwise spin for ever inside the editor.</summary>
    private const int MostSectors = 100_000;
    private readonly byte[] bytes;
    private readonly int sectorSize;
    private readonly int miniSize;
    private readonly uint miniCutoff;
    private readonly uint[] fat;
    private readonly uint[] miniFat;
    private readonly byte[] miniStream;

    /// <summary>Every stream and storage by path, `/EntryForm/f` style (case-insensitive per MS-CFB 2.6.4).</summary>
    public Dictionary<string, Entry> Paths { get; } = [with(StringComparer.OrdinalIgnoreCase)];

    public readonly record struct Entry(byte Type, uint Start, int Size);

    /// <summary>A storage rather than a stream: 1 is a storage, 2 a stream, 5 the root.</summary>
    public const byte StorageType = 1;

    private CompoundFile(byte[] source)
    {
        bytes = source;

        // MS-CFB 2.2: 512-byte sectors in version 3, 4096 in version 4, 64-byte mini sectors in
        // both. Any other shift is not a compound file, and `1 << shift` of an arbitrary one can
        // be 1, negative, or wrap.
        var version = Read16(26);
        var shift = Read16(30);

        if (shift != (version == 3 ? 9 : version == 4 ? 12 : -1) || Read16(32) != 6)
        {
            throw new InvalidDataException($"Not a version 3 or 4 compound file (version {version}, shift {shift}).");
        }

        sectorSize = 1 << shift;
        miniSize = 64;
        miniCutoff = Read32(56);

        // The FAT reaches through the DIFAT: 109 entries live in the header, the rest in a chain
        // of sectors each ending with the next one's number.
        var fatSectors = new List<uint>();

        for (var i = 0; i < 109; i++)
        {
            var sector = Read32(76 + (i * 4));

            if (sector == FreeSector)
            {
                break;
            }

            fatSectors.Add(sector);
        }

        // The header's count is only a claim, up to four billion: a chain that loops back on
        // itself would add 127 sectors a step for that long, inside Excel's process.
        var difat = Read32(68);
        var difatCount = Read32(72);
        var visited = new HashSet<uint>();

        for (var n = 0; n < difatCount && difat != FreeSector && difat != EndOfChain; n++)
        {
            if (!visited.Add(difat) || visited.Count > MostSectors)
            {
                throw new InvalidDataException($"The DIFAT chain returns to sector {difat}.");
            }

            var here = Offset(difat);

            for (var i = 0; i < (sectorSize / 4) - 1; i++)
            {
                var sector = Read32(here + (i * 4));

                if (sector != FreeSector)
                {
                    fatSectors.Add(sector);
                }
            }

            difat = Read32(here + sectorSize - 4);
        }

        // Every FAT sector is in the file, so there are no more of them than the file has room for;
        // checked before the table is sized from the count.
        if (fatSectors.Count > bytes.Length / sectorSize)
        {
            throw new InvalidDataException(
                $"{fatSectors.Count} FAT sectors do not fit a file of {bytes.Length} bytes."
            );
        }

        var entries = new uint[fatSectors.Count * (sectorSize / 4)];
        var written = 0;

        foreach (var sector in fatSectors)
        {
            var here = Offset(sector);

            for (var i = 0; i < sectorSize / 4; i++)
            {
                entries[written++] = Read32(here + (i * 4));
            }
        }

        fat = entries;

        var directory = ReadChain(Read32(48), -1);
        var found = new List<DirEntry>();

        for (var i = 0; (i + 1) * 128 <= directory.Length; i++)
        {
            var at = i * 128;
            var nameLength = BinaryPrimitives.ReadUInt16LittleEndian(directory.AsSpan(at + 64));

            if (nameLength is < 2 or > 64 || (nameLength & 1) != 0)
            {
                found.Add(default);
                continue;
            }

            // MS-CFB 2.6.1: version 3 directory entries store a 32-bit stream size; the upper
            // 32 bits may hold uninitialized garbage in older writers and must be ignored.
            var rawSize = version == 3
                ? BinaryPrimitives.ReadUInt32LittleEndian(directory.AsSpan(at + 120))
                : BinaryPrimitives.ReadUInt64LittleEndian(directory.AsSpan(at + 120));
            found.Add(
                new DirEntry(
                    System.Text.Encoding.Unicode.GetString(directory, at, nameLength - 2),
                    directory[at + 66],
                    BinaryPrimitives.ReadUInt32LittleEndian(directory.AsSpan(at + 68)),
                    BinaryPrimitives.ReadUInt32LittleEndian(directory.AsSpan(at + 72)),
                    BinaryPrimitives.ReadUInt32LittleEndian(directory.AsSpan(at + 76)),
                    BinaryPrimitives.ReadUInt32LittleEndian(directory.AsSpan(at + 116)),
                    (int)Math.Min(rawSize, int.MaxValue)
                )
            );
        }

        // Small streams are cut out of the mini stream, which hangs off the root entry.
        var rootIndex = found.FindIndex(one => one.Type == 5);

        if (rootIndex < 0)
        {
            throw new InvalidDataException("Compound file has no root directory entry.");
        }

        var root = found[rootIndex];
        miniStream = root.Size > 0 ? ReadChain(root.Start, root.Size) : [];
        var miniFatBytes = Read32(60) == EndOfChain ? [] : ReadChain(Read32(60), -1);
        miniFat = new uint[miniFatBytes.Length / 4];

        for (var i = 0; i < miniFat.Length; i++)
        {
            miniFat[i] = BinaryPrimitives.ReadUInt32LittleEndian(miniFatBytes.AsSpan(i * 4));
        }

        Walk(found, root.Child);
    }

    private readonly record struct DirEntry(
        string Name,
        byte Type,
        uint Left,
        uint Right,
        uint Child,
        uint Start,
        int Size
    );

    /// <summary>
    /// The reader, or null when the bytes are not a compound file or are too damaged to walk.
    /// Never throws: a workbook this cannot read is a form without a saved baseline, which the
    /// projection already knows how to be.
    /// </summary>
    public static CompoundFile? TryRead(byte[] source)
    {
        try
        {
            if (source.Length < 512 || BinaryPrimitives.ReadUInt64LittleEndian(source) != Signature)
            {
                return null;
            }

            return new CompoundFile(source);
        }

        catch
        {
            return null;
        }
    }

    /// <summary>One stream's bytes, or an empty array when the path names nothing.</summary>
    public byte[] Read(string path)
    {
        if (!Paths.TryGetValue(path, out var entry) || entry.Type != 2 || entry.Size <= 0)
        {
            return [];
        }

        if (entry.Size >= miniCutoff)
        {
            return ReadChain(entry.Start, entry.Size);
        }

        // Walk the mini-FAT chain first so we allocate only for reachable mini-sectors and never
        // return synthetic trailing zero bytes on truncated or cyclic chains.
        var miniSectors = new List<uint>();
        var seen = new HashSet<uint>();
        var sector = entry.Start;
        var maxMiniSectors = ((long)entry.Size + miniSize - 1) / miniSize;

        for (
            var n = 0;
            n < MostSectors
                && miniSectors.Count < maxMiniSectors
                && sector != EndOfChain
                && sector != FreeSector
                && seen.Add(sector);
            n++
        )
        {
            var from = (long)sector * miniSize;

            if (from >= miniStream.Length)
            {
                break;
            }

            miniSectors.Add(sector);

            if (sector >= miniFat.Length)
            {
                break;
            }

            sector = miniFat[sector];
        }

        if (miniSectors.Count == 0)
        {
            return [];
        }

        var capacity = Math.Min(entry.Size, Math.Min(miniStream.Length, (long)miniSectors.Count * miniSize));
        var whole = new byte[capacity];
        var written = 0;

        foreach (var one in miniSectors)
        {
            var from = (long)one * miniSize;

            if (from >= miniStream.Length || written >= whole.Length)
            {
                break;
            }

            var take = (int)Math.Min(miniSize, Math.Min(miniStream.Length - from, whole.Length - written));
            Array.Copy(miniStream, from, whole, written, take);
            written += take;
        }

        return written == whole.Length ? whole : whole[..written];
    }

    /// <summary>
    /// Where a sector starts. The header takes the whole first sector: 512 bytes in version 3,
    /// and 512 bytes padded to 4096 in version 4 (MS-CFB 2.2), so sector n starts at
    /// (n + 1) * sectorSize, not after the 512 header bytes. Long, because a damaged file's
    /// sector number times 4096 does not fit an int.
    /// </summary>
    private long At(uint sector) => ((long)sector + 1) * sectorSize;

    /// <summary>A sector the reader must have: one past the end of the file is a damaged file.</summary>
    private int Offset(uint sector)
    {
        var at = At(sector);

        if (at + sectorSize > bytes.Length)
        {
            throw new InvalidDataException($"Sector {sector} is past the end of the file.");
        }

        return (int)at;
    }

    private ushort Read16(int at) => BinaryPrimitives.ReadUInt16LittleEndian(bytes.AsSpan(at));

    private uint Read32(int at) => BinaryPrimitives.ReadUInt32LittleEndian(bytes.AsSpan(at));

    private byte[] ReadChain(uint start, int size)
    {
        // Each sector once: a chain that loops is cut where it returns, rather than read round
        // and round to the cap.
        var sectors = new List<uint>();
        var seen = new HashSet<uint>();
        var sector = start;

        for (var n = 0; n < MostSectors && sector != EndOfChain && sector != FreeSector && seen.Add(sector); n++)
        {
            sectors.Add(sector);

            if (sector >= fat.Length)
            {
                break;
            }

            sector = fat[sector];
        }

        // Bound allocation by reachable sectors as well as claimed size and file length so a
        // corrupt directory entry claiming 60 MB with 0 sectors cannot amplify allocations.
        var reachableBytes = (long)sectors.Count * sectorSize;
        var length = size >= 0 ? Math.Min((long)size, reachableBytes) : reachableBytes;
        var capacity = Math.Min(length, bytes.Length);

        if (capacity <= 0)
        {
            return [];
        }

        var whole = new byte[capacity];
        var written = 0;

        foreach (var one in sectors)
        {
            var from = At(one);

            if (from >= bytes.Length || written >= whole.Length)
            {
                break;
            }

            var take = (int)Math.Min(sectorSize, Math.Min(bytes.Length - from, whole.Length - written));
            Array.Copy(bytes, from, whole, written, take);
            written += take;
        }

        return written == whole.Length ? whole : whole[..written];
    }

    /// <summary>
    /// Paths, by walking the red-black sibling trees iteratively. Storage nesting is bounded to
    /// 64 levels, while sibling links stay at the same storage depth so unbalanced sibling trees
    /// with more than 64 entries are walked in full without stack recursion.
    /// </summary>
    private void Walk(List<DirEntry> found, uint rootChild)
    {
        var visited = new HashSet<uint>();
        var stack = new Stack<(uint Index, string Prefix, int StorageDepth)>();
        stack.Push((rootChild, string.Empty, 0));

        while (stack.Count > 0)
        {
            var (index, prefix, storageDepth) = stack.Pop();

            if (index == FreeSector || index >= found.Count || storageDepth > 64 || !visited.Add(index))
            {
                continue;
            }

            var entry = found[(int)index];

            if (entry.Name is null)
            {
                continue;
            }

            var path = $"{prefix}/{entry.Name}";
            Paths[path] = new Entry(entry.Type, entry.Start, entry.Size);

            if (entry.Right != FreeSector)
            {
                stack.Push((entry.Right, prefix, storageDepth));
            }

            if (entry.Type == StorageType && entry.Child != FreeSector)
            {
                stack.Push((entry.Child, path, storageDepth + 1));
            }

            if (entry.Left != FreeSector)
            {
                stack.Push((entry.Left, prefix, storageDepth));
            }
        }
    }
}
