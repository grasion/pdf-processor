using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using PdfSharp.Fonts;

namespace PDFProcessor
{
    /// <summary>
    /// Supplies Windows system fonts to PDFsharp so replacement text (Korean included) can be embedded.
    /// </summary>
    internal sealed class PdfFontResolver : IFontResolver
    {
        internal const string DefaultFamily = "Malgun Gothic";
        private static readonly object Gate = new();
        private static bool installed;

        private static readonly string FontDirectory = Environment.GetFolderPath(Environment.SpecialFolder.Fonts);

        // family -> (regular, bold) file candidates, in order of preference.
        private static readonly Dictionary<string, (string[] Regular, string[] Bold)> Families =
            new(StringComparer.OrdinalIgnoreCase)
            {
                [DefaultFamily] = (new[] { "malgun.ttf", "gulim.ttc", "arial.ttf" }, new[] { "malgunbd.ttf", "malgun.ttf", "arialbd.ttf" }),
                ["Arial"] = (new[] { "arial.ttf" }, new[] { "arialbd.ttf", "arial.ttf" }),
                ["Times New Roman"] = (new[] { "times.ttf" }, new[] { "timesbd.ttf", "times.ttf" }),
                ["Courier New"] = (new[] { "cour.ttf" }, new[] { "courbd.ttf", "cour.ttf" }),
            };

        internal static void EnsureInstalled()
        {
            lock (Gate)
            {
                if (installed) return;
                if (GlobalFontSettings.FontResolver == null) GlobalFontSettings.FontResolver = new PdfFontResolver();
                installed = true;
            }
        }

        /// <summary>The font used to rewrite text that the embedded (subset) font cannot draw.</summary>
        internal sealed class FontChoice
        {
            /// <summary>Family name to pass to XFont.</summary>
            internal string Family;
            internal bool Bold;
            internal string DisplayName;
            /// <summary>True when this is the original font itself, installed on this PC.</summary>
            internal bool SameFont;
        }

        // Installed faces chosen for replacement text, addressed by XFont family names "PdfProcessorFace{n}".
        private const string FacePrefix = "PdfProcessorFace";
        private static readonly List<InstalledFontFace> chosenFaces = new();

        /// <summary>
        /// Picks the installed font closest to the original PDF font that can draw the text: the same font when it is
        /// installed (e.g. a subset of "NanumGothic" in the PDF and NanumGothic on this PC), otherwise a font of the same
        /// kind (serif text stays serif), and finally Malgun Gothic.
        /// </summary>
        internal static FontChoice Choose(string pdfFontName, string text, bool bold)
        {
            string name = CleanName(pdfFontName);
            bool italic = Regex.IsMatch(name, "(Italic|Oblique)", RegexOptions.IgnoreCase);
            int weight = InstalledFonts.WeightFromName(name, bold);
            var candidates = new List<(InstalledFontFace Face, bool Same)>();
            var exact = InstalledFonts.FindExact(name);
            if (exact != null) candidates.Add((exact, true));
            var family = InstalledFonts.FindFamily(BaseName(name), weight, italic);
            if (family != null) candidates.Add((family, true));
            foreach (string similar in SimilarFamilies(name))
            {
                var face = InstalledFonts.FindFamily(similar, weight, italic);
                if (face != null) candidates.Add((face, false));
            }
            foreach (var (face, same) in candidates)
            {
                if (face.FirstMissing(text ?? "") != null) continue;
                string key;
                lock (chosenFaces)
                {
                    int index = chosenFaces.FindIndex(item => item.Key == face.Key);
                    if (index < 0) { chosenFaces.Add(face); index = chosenFaces.Count - 1; }
                    key = FacePrefix + index;
                }
                return new FontChoice { Family = key, Bold = bold, DisplayName = face.DisplayFamily, SameFont = same };
            }
            return new FontChoice { Family = DefaultFamily, Bold = bold, DisplayName = "맑은 고딕" };
        }

        /// <summary>Family name of the installed original font for the on-screen editor, or null.</summary>
        internal static InstalledFontFace InstalledFace(string pdfFontName)
        {
            string name = CleanName(pdfFontName);
            return InstalledFonts.FindExact(name) ?? InstalledFonts.FindFamily(BaseName(name), InstalledFonts.WeightFromName(name, false));
        }

        /// <summary>Family part of a PDF font name: "NanumGothic-ExtraBold" → "NanumGothic", "Arial,Bold" → "Arial".</summary>
        private static string BaseName(string name) => Regex.Replace(name,
            @"[-,_ ]?(Bold|Italic|Oblique|Regular|Roman|Normal|Book|Medium|Light|Thin|Black|Heavy|Extra|Ultra|Semi|Demi|Hairline)+$", "", RegexOptions.IgnoreCase);

        /// <summary>Base font name without the leading slash and subset tag, with byte-encoded Korean names decoded.</summary>
        internal static string CleanName(string pdfFontName)
        {
            string name = Regex.Replace((pdfFontName ?? "").TrimStart('/'), @"^[A-Z]{6}\+", "");
            if (name.Any(value => value >= 0x80) && name.All(value => value <= 0xFF))
            {
                byte[] bytes = Encoding.Latin1.GetBytes(name);
                try { name = new UTF8Encoding(false, true).GetString(bytes); }
                catch (DecoderFallbackException)
                {
                    try
                    {
                        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
                        name = Encoding.GetEncoding(949).GetString(bytes); // Korean names written by older Korean software.
                    }
                    catch (Exception) { }
                }
            }
            return name;
        }

        private static IEnumerable<string> SimilarFamilies(string name)
        {
            string value = name.ToLowerInvariant();
            if (value.Contains("gungsuh") || value.Contains("궁서")) yield return "Gungsuh";
            if (Regex.IsMatch(value, "batang|myeong|myung|명조|바탕|mincho|song|ming") || value.Contains("serif") && !value.Contains("sans"))
            {
                yield return "Batang";
                yield return "Times New Roman";
            }
            if (Regex.IsMatch(value, "times|georgia|garamond|cambria|roman"))
            {
                yield return "Times New Roman";
                yield return "Batang";
            }
            if (value.Contains("courier") || value.Contains("mono") || value.Contains("consol")) yield return "Courier New";
            if (value.Contains("gulim") || value.Contains("굴림")) yield return "Gulim";
            if (value.Contains("dotum") || value.Contains("돋움")) yield return "Dotum";
            if (Regex.IsMatch(value, "arial|helvetica|sans|calibri|segoe|verdana|tahoma")) yield return "Arial";
        }

        /// <summary>Returns the first character of the text that the resolved font cannot draw, or null.</summary>
        internal static string FirstMissing(string family, bool bold, string text)
        {
            var info = new PdfFontResolver().ResolveTypeface(family, bold, false);
            if (info == null) return string.IsNullOrEmpty(text) ? null : text.Substring(0, 1);
            return InstalledFonts.FromKey(info.FaceName)?.FirstMissing(text);
        }

        private static string Find(IEnumerable<string> candidates)
        {
            foreach (string file in candidates)
            {
                string path = Path.Combine(FontDirectory, file);
                if (File.Exists(path)) return path;
            }
            return null;
        }

        public FontResolverInfo ResolveTypeface(string familyName, bool bold, bool italic)
        {
            if (familyName != null && familyName.StartsWith(FacePrefix, StringComparison.Ordinal) &&
                int.TryParse(familyName.Substring(FacePrefix.Length), out int chosen))
            {
                InstalledFontFace face;
                lock (chosenFaces) face = chosen < chosenFaces.Count ? chosenFaces[chosen] : null;
                if (face != null) return new FontResolverInfo(face.Key, bold && !face.Bold, italic && !face.Italic);
            }
            if (!Families.TryGetValue(familyName ?? "", out var files)) files = Families[DefaultFamily];
            string path = Find(bold ? files.Bold : files.Regular) ?? Find(Families[DefaultFamily].Regular);
            if (path == null) return null;
            bool simulateBold = bold && !Path.GetFileNameWithoutExtension(path).EndsWith("bd", StringComparison.OrdinalIgnoreCase);
            return new FontResolverInfo(path, simulateBold, italic);
        }

        public byte[] GetFont(string faceName)
        {
            var (path, index) = InstalledFonts.SplitKey(faceName);
            byte[] bytes = File.ReadAllBytes(path);
            if (!path.EndsWith(".ttc", StringComparison.OrdinalIgnoreCase)) return bytes;
            return ExtractFace(bytes, index);
        }

        // PDFsharp expects a single TrueType face. Rebuild one face of a collection as a standalone font.
        private static byte[] ExtractFace(byte[] collection, int face)
        {
            uint ReadU32(byte[] data, int offset) => (uint)(data[offset] << 24 | data[offset + 1] << 16 | data[offset + 2] << 8 | data[offset + 3]);
            ushort ReadU16(byte[] data, int offset) => (ushort)(data[offset] << 8 | data[offset + 1]);
            int faceOffset = (int)ReadU32(collection, 12 + face * 4);
            int tableCount = ReadU16(collection, faceOffset + 4);
            int headerLength = 12 + tableCount * 16;
            var tables = new List<(int Record, int Offset, int Length)>();
            for (int index = 0; index < tableCount; index++)
            {
                int record = faceOffset + 12 + index * 16;
                tables.Add((record, (int)ReadU32(collection, record + 8), (int)ReadU32(collection, record + 12)));
            }
            using var output = new MemoryStream();
            output.Write(collection, faceOffset, headerLength);
            var header = output.ToArray();
            int position = headerLength;
            var body = new MemoryStream();
            for (int index = 0; index < tables.Count; index++)
            {
                var table = tables[index];
                int recordInHeader = 12 + index * 16;
                header[recordInHeader + 8] = (byte)(position >> 24);
                header[recordInHeader + 9] = (byte)(position >> 16);
                header[recordInHeader + 10] = (byte)(position >> 8);
                header[recordInHeader + 11] = (byte)position;
                body.Write(collection, table.Offset, table.Length);
                position += table.Length;
                while (position % 4 != 0) { body.WriteByte(0); position++; }
            }
            var result = new MemoryStream();
            result.Write(header, 0, header.Length);
            body.Position = 0;
            body.CopyTo(result);
            return result.ToArray();
        }
    }
}
