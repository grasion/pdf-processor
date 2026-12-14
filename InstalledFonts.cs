using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;

namespace PDFProcessor
{
    /// <summary>One face of an installed TrueType font file (a .ttc collection holds several).</summary>
    internal sealed class InstalledFontFace
    {
        internal string Path;
        internal int Index;
        internal bool IsCollection;
        internal bool Bold, Italic;
        /// <summary>usWeightClass: 400 regular, 700 bold.</summary>
        internal int Weight = 400;
        /// <summary>Family name for display, Korean when the font has one.</summary>
        internal string DisplayFamily;
        /// <summary>English (or first) family name, as WPF and Windows know it.</summary>
        internal string Family;
        /// <summary>Normalized PostScript, full and family+style names that identify this exact face.</summary>
        internal readonly HashSet<string> FaceNames = new();
        /// <summary>Normalized family names of this face (without style).</summary>
        internal readonly HashSet<string> FamilyNames = new();
        private HashSet<int> coverage;

        /// <summary>Face name for PDFsharp's font resolver: the file path, with "#index" inside collections.</summary>
        internal string Key => IsCollection ? $"{Path}#{Index}" : Path;

        internal bool Covers(int codePoint)
        {
            coverage ??= InstalledFonts.ReadCoverage(this) ?? new HashSet<int>();
            return coverage.Contains(codePoint);
        }

        /// <summary>Returns the first character of the text that this face cannot draw, or null.</summary>
        internal string FirstMissing(string text)
        {
            for (int index = 0; index < text.Length; index++)
            {
                int code = char.IsSurrogatePair(text, index) ? char.ConvertToUtf32(text, index) : text[index];
                if (code > 0xFFFF) index++;
                if (code < 0x20 || code == ' ' || code == 0xA0) continue;
                if (!Covers(code)) return char.ConvertFromUtf32(code);
            }
            return null;
        }
    }

    /// <summary>Index of the TrueType fonts installed on this PC, looked up by the names PDF files use for them.</summary>
    internal static class InstalledFonts
    {
        private static readonly Lazy<List<InstalledFontFace>> faces = new(Scan);
        private static readonly Dictionary<string, InstalledFontFace> byKey = new(StringComparer.OrdinalIgnoreCase);

        internal static IReadOnlyList<InstalledFontFace> Faces => faces.Value;

        /// <summary>Starts indexing in the background so the first edit does not wait for it.</summary>
        internal static void Warm() => System.Threading.Tasks.Task.Run(() => faces.Value);

        /// <summary>Finds the face for a resolver face name ("path" or "path#index"), reading it when it is not indexed.</summary>
        internal static InstalledFontFace FromKey(string key)
        {
            lock (byKey)
            {
                if (byKey.TryGetValue(key, out var known)) return known;
                var (path, index) = SplitKey(key);
                var face = Faces.FirstOrDefault(item => string.Equals(item.Path, path, StringComparison.OrdinalIgnoreCase) && item.Index == index)
                    ?? SafeRead(path).FirstOrDefault(item => item.Index == index);
                byKey[key] = face;
                return face;
            }
        }

        internal static (string Path, int Index) SplitKey(string key)
        {
            int hash = key.LastIndexOf('#');
            if (hash > 0 && int.TryParse(key.Substring(hash + 1), out int index) && File.Exists(key.Substring(0, hash)))
                return (key.Substring(0, hash), index);
            return (key, 0);
        }

        /// <summary>Lowercase letters and digits only, so "Malgun Gothic Bold", "MalgunGothic-Bold" and "MalgunGothicBold" agree.</summary>
        internal static string Normalize(string name)
        {
            var text = new StringBuilder();
            foreach (char value in name ?? "")
                if (char.IsLetterOrDigit(value)) text.Append(char.ToLowerInvariant(value));
            return text.ToString();
        }

        /// <summary>The exact installed face for a PDF font name (e.g. "ABCDEF+NanumGothicBold"), or null.</summary>
        internal static InstalledFontFace FindExact(string name)
        {
            string key = Normalize(name);
            if (key.Length == 0) return null;
            return Faces.FirstOrDefault(face => face.FaceNames.Contains(key));
        }

        /// <summary>A face of the named family with the closest weight (100 thin … 400 regular … 900 black) and slant.</summary>
        internal static InstalledFontFace FindFamily(string family, int weight, bool italic = false)
        {
            string key = Normalize(family);
            if (key.Length == 0) return null;
            return Faces.Where(face => face.FamilyNames.Contains(key))
                .OrderBy(face => face.Italic == italic ? 0 : 1)
                .ThenBy(face => Math.Abs(face.Weight - weight))
                .ThenBy(face => face.Weight) // Between two equally close weights, prefer the lighter one.
                .FirstOrDefault();
        }

        /// <summary>Weight implied by a font name such as "NanumGothic-ExtraBold" or "HYGothic-Medium".</summary>
        internal static int WeightFromName(string name, bool bold)
        {
            string value = Normalize(name);
            if (value.Contains("extrabold") || value.Contains("ultrabold")) return 800;
            if (value.Contains("black") || value.Contains("heavy")) return 900;
            if (value.Contains("semibold") || value.Contains("demibold")) return 600;
            if (bold || value.EndsWith("bold") || value.Contains("bold")) return 700;
            if (value.Contains("medium")) return 500;
            if (value.Contains("extralight") || value.Contains("ultralight")) return 200;
            if (value.Contains("semilight")) return 350;
            if (value.Contains("light")) return 300;
            if (value.Contains("thin") || value.Contains("hairline")) return 100;
            return 400;
        }

        private static List<InstalledFontFace> Scan()
        {
            var result = new List<InstalledFontFace>();
            var folders = new[]
            {
                Environment.GetFolderPath(Environment.SpecialFolder.Fonts),
                System.IO.Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Microsoft", "Windows", "Fonts"),
            };
            foreach (string folder in folders.Where(Directory.Exists))
            {
                IEnumerable<string> files;
                try { files = Directory.EnumerateFiles(folder).ToList(); }
                catch (Exception) { continue; }
                foreach (string file in files)
                {
                    string extension = System.IO.Path.GetExtension(file).ToLowerInvariant();
                    if (extension is ".ttf" or ".ttc" or ".otf") result.AddRange(SafeRead(file));
                }
            }
            return result;
        }

        private static List<InstalledFontFace> SafeRead(string path)
        {
            try { return ReadFaces(path); }
            catch (Exception) { return new List<InstalledFontFace>(); }
        }

        private static List<InstalledFontFace> ReadFaces(string path)
        {
            var result = new List<InstalledFontFace>();
            using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read);
            var header = Read(stream, 0, 12);
            bool collection = Encoding.ASCII.GetString(header, 0, 4) == "ttcf";
            var offsets = new List<long>();
            if (collection)
            {
                uint count = U32(header, 8);
                var table = Read(stream, 12, (int)Math.Min(count, 64) * 4);
                for (int index = 0; index < table.Length / 4; index++) offsets.Add(U32(table, index * 4));
            }
            else offsets.Add(0);
            for (int index = 0; index < offsets.Count; index++)
            {
                var tables = ReadTables(stream, offsets[index]);
                // PDFsharp embeds TrueType outlines only; CFF-based OpenType fonts cannot be used. Variable fonts would be
                // embedded in their default instance (often Thin), not the weight of the original text.
                if (!tables.ContainsKey("glyf") || tables.ContainsKey("fvar") || !tables.TryGetValue("name", out var name)) continue;
                var face = new InstalledFontFace { Path = path, Index = index, IsCollection = collection };
                ReadNames(stream, name, face);
                if (face.Family == null) continue;
                if (tables.TryGetValue("head", out var head) && head.Length >= 46)
                {
                    var data = Read(stream, head.Offset + 44, 2);
                    int macStyle = data[0] << 8 | data[1];
                    face.Bold |= (macStyle & 1) != 0;
                    if ((macStyle & 1) != 0) face.Weight = Math.Max(face.Weight, 700);
                    face.Italic |= (macStyle & 2) != 0;
                }
                if (tables.TryGetValue("OS/2", out var os2) && os2.Length >= 64)
                {
                    var data = Read(stream, os2.Offset, 64);
                    int weight = data[4] << 8 | data[5];
                    int selection = data[62] << 8 | data[63];
                    if (weight is >= 1 and <= 1000) face.Weight = weight;
                    face.Bold |= weight >= 600 || (selection & 0x20) != 0;
                    face.Italic |= (selection & 1) != 0;
                }
                result.Add(face);
            }
            return result;
        }

        private static Dictionary<string, (long Offset, int Length)> ReadTables(Stream stream, long offset)
        {
            var directory = Read(stream, offset, 12);
            int count = directory[4] << 8 | directory[5];
            var records = Read(stream, offset + 12, count * 16);
            var result = new Dictionary<string, (long, int)>();
            for (int index = 0; index < count; index++)
                result[Encoding.ASCII.GetString(records, index * 16, 4)] = (U32(records, index * 16 + 8), (int)U32(records, index * 16 + 12));
            return result;
        }

        private static void ReadNames(Stream stream, (long Offset, int Length) table, InstalledFontFace face)
        {
            var data = Read(stream, table.Offset, Math.Min(table.Length, 1 << 20));
            int count = data[2] << 8 | data[3];
            int strings = data[4] << 8 | data[5];
            var names = new List<(int Id, int Language, string Value)>();
            for (int index = 0; index < count && 6 + index * 12 + 12 <= data.Length; index++)
            {
                int record = 6 + index * 12;
                int platform = data[record] << 8 | data[record + 1];
                int encoding = data[record + 2] << 8 | data[record + 3];
                int language = data[record + 4] << 8 | data[record + 5];
                int id = data[record + 6] << 8 | data[record + 7];
                int length = data[record + 8] << 8 | data[record + 9];
                int start = strings + (data[record + 10] << 8 | data[record + 11]);
                if (id is not (1 or 2 or 4 or 6 or 16 or 17) || start + length > data.Length) continue;
                string value = platform == 0 || platform == 3 && encoding is 0 or 1 or 10
                    ? Encoding.BigEndianUnicode.GetString(data, start, length)
                    : platform == 1 && encoding == 0 ? Encoding.Latin1.GetString(data, start, length) : null;
                if (!string.IsNullOrWhiteSpace(value)) names.Add((id, platform == 3 ? language : 0x409, value.Trim()));
            }
            string Pick(int id, int language) => names.FirstOrDefault(name => name.Id == id && name.Language == language).Value;
            string First(int id) => names.FirstOrDefault(name => name.Id == id).Value;
            face.Family = Pick(1, 0x409) ?? First(1);
            face.DisplayFamily = Pick(1, 0x412) ?? face.Family;
            foreach (var name in names)
            {
                if (name.Id is 4 or 6) face.FaceNames.Add(Normalize(name.Value));
                if (name.Id is 1 or 16) face.FamilyNames.Add(Normalize(name.Value));
            }
            foreach (var family in names.Where(name => name.Id is 1 or 16))
            foreach (var style in names.Where(name => name.Id == (family.Id == 1 ? 2 : 17)))
            {
                face.FaceNames.Add(Normalize(family.Value + style.Value));
                if (Normalize(style.Value) is "regular" or "normal" or "roman" or "book") face.FaceNames.Add(Normalize(family.Value));
            }
            face.FaceNames.Remove("");
            face.FamilyNames.Remove("");
        }

        /// <summary>Unicode code points the face maps to a glyph (from its Windows Unicode cmap).</summary>
        internal static HashSet<int> ReadCoverage(InstalledFontFace face)
        {
            try
            {
                using var stream = new FileStream(face.Path, FileMode.Open, FileAccess.Read, FileShare.Read);
                long offset = 0;
                if (face.IsCollection) offset = U32(Read(stream, 12 + face.Index * 4, 4), 0);
                if (!ReadTables(stream, offset).TryGetValue("cmap", out var table)) return null;
                var data = Read(stream, table.Offset, table.Length);
                int count = data[2] << 8 | data[3];
                int best = -1, bestRank = 0;
                for (int index = 0; index < count; index++)
                {
                    int record = 4 + index * 8;
                    int platform = data[record] << 8 | data[record + 1];
                    int encoding = data[record + 2] << 8 | data[record + 3];
                    int rank = platform == 3 && encoding == 10 ? 4 : platform == 0 && encoding >= 4 ? 3 : platform == 3 && encoding == 1 ? 2 : platform == 0 ? 1 : 0;
                    if (rank > bestRank) { bestRank = rank; best = (int)U32(data, record + 4); }
                }
                if (best < 0) return null;
                var result = new HashSet<int>();
                int format = data[best] << 8 | data[best + 1];
                if (format == 4)
                {
                    int segments = (data[best + 6] << 8 | data[best + 7]) / 2;
                    int ends = best + 14, starts = ends + segments * 2 + 2, deltas = starts + segments * 2, ranges = deltas + segments * 2;
                    for (int segment = 0; segment < segments; segment++)
                    {
                        int end = data[ends + segment * 2] << 8 | data[ends + segment * 2 + 1];
                        int start = data[starts + segment * 2] << 8 | data[starts + segment * 2 + 1];
                        int delta = (short)(data[deltas + segment * 2] << 8 | data[deltas + segment * 2 + 1]);
                        int rangeOffset = data[ranges + segment * 2] << 8 | data[ranges + segment * 2 + 1];
                        for (int code = start; code <= end && code != 0xFFFF; code++)
                        {
                            int glyph;
                            if (rangeOffset == 0) glyph = (code + delta) & 0xFFFF;
                            else
                            {
                                int at = ranges + segment * 2 + rangeOffset + (code - start) * 2;
                                if (at + 1 >= data.Length) break;
                                glyph = data[at] << 8 | data[at + 1];
                                if (glyph != 0) glyph = (glyph + delta) & 0xFFFF;
                            }
                            if (glyph != 0) result.Add(code);
                        }
                    }
                }
                else if (format == 12)
                {
                    uint groups = U32(data, best + 12);
                    for (uint group = 0; group < groups; group++)
                    {
                        int record = best + 16 + (int)group * 12;
                        uint start = U32(data, record), end = U32(data, record + 4), glyph = U32(data, record + 8);
                        for (uint code = start; code <= end && code <= 0x10FFFF; code++, glyph++)
                            if (glyph != 0) result.Add((int)code);
                    }
                }
                else return null;
                return result;
            }
            catch (Exception) { return null; }
        }

        private static byte[] Read(Stream stream, long offset, int length)
        {
            var buffer = new byte[length];
            stream.Seek(offset, SeekOrigin.Begin);
            int read = 0;
            while (read < length)
            {
                int count = stream.Read(buffer, read, length - read);
                if (count == 0) throw new EndOfStreamException();
                read += count;
            }
            return buffer;
        }

        private static uint U32(byte[] data, int offset) =>
            (uint)(data[offset] << 24 | data[offset + 1] << 16 | data[offset + 2] << 8 | data[offset + 3]);
    }
}
