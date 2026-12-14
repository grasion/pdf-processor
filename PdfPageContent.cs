using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using PdfSharp.Pdf;
using PdfSharp.Pdf.Advanced;
using PdfSharp.Pdf.Content;
using PdfSharp.Pdf.Content.Objects;

namespace PDFProcessor
{
    /// <summary>
    /// Reads and writes a page content stream through PDFsharp's parser without damaging it.
    /// PDFsharp 6.1 cannot write parsed content back faithfully: it drops inline images ("BI … ID … EI"), joins
    /// numbers inside arrays ("[1 1 1] 2 d" becomes "[111] 2 d") and writes escaped names unescaped ("/A#20B"
    /// becomes "/A B"). Inline images are therefore replaced by placeholders before parsing and restored afterwards,
    /// and the content is serialized here instead of with CSequence.ToContent().
    /// </summary>
    internal static class PdfPageContent
    {
        private const string Marker = "PdfProcessorInlineImage";
        private static readonly Encoding Bytes = Encoding.Latin1;

        /// <param name="inlineImages">Original inline images, or null when the page cannot be written back safely.</param>
        internal static CSequence Read(PdfPage page, out List<byte[]> inlineImages)
        {
            byte[] raw = ReadBytes(page);
            byte[] content;
            try { content = Extract(raw, out inlineImages); }
            catch (InvalidOperationException)
            {
                // Still readable for display and selection; editing falls back to drawing over the text.
                inlineImages = null;
                content = raw;
            }
            return ContentReader.ReadContent(content);
        }

        internal static void Write(PdfPage page, CSequence sequence, List<byte[]> inlineImages)
        {
            if (inlineImages == null) throw new InvalidOperationException("이 페이지의 인라인 이미지를 보존할 수 없어 내용을 다시 쓰지 않습니다.");
            byte[] bytes = Restore(Serialize(sequence), inlineImages);
            page.Contents.ReplaceContent(new CSequence());
            var item = page.Contents.Elements[0];
            var stream = (item is PdfReference reference ? reference.Value : item) as PdfDictionary
                ?? throw new InvalidOperationException("페이지 내용을 쓸 수 없습니다.");
            // Left uncompressed here; PdfSaving compresses it with a valid zlib stream.
            if (stream.Stream == null) stream.CreateStream(bytes);
            else stream.Stream.Value = bytes;
            stream.Elements.Remove("/Filter");
            stream.Elements.Remove("/DecodeParms");
        }

        internal static byte[] Serialize(CSequence sequence)
        {
            var text = new StringBuilder();
            foreach (var item in sequence)
            {
                if (item is COperator op)
                {
                    foreach (var operand in op.Operands)
                    {
                        WriteValue(text, operand);
                        text.Append(' ');
                    }
                    // "/Tag <<…>> BDC" is parsed as a pseudo operator holding the operands, followed by an empty BDC.
                    if (op.OpCode.OpCodeName != OpCodeName.Dictionary) text.Append(op.Name);
                }
                else WriteValue(text, item);
                text.Append('\n');
            }
            return Bytes.GetBytes(text.ToString());
        }

        private static void WriteValue(StringBuilder text, CObject value)
        {
            switch (value)
            {
                case CArray array:
                    text.Append('[');
                    for (int index = 0; index < array.Count; index++)
                    {
                        if (index > 0) text.Append(' ');
                        WriteValue(text, array[index]);
                    }
                    text.Append(']');
                    break;
                case CString { CStringType: CStringType.Dictionary } dictionary:
                    text.Append(dictionary.Value); // Original bytes of the inline dictionary.
                    break;
                case CString str:
                    text.Append('<');
                    if (str.CStringType is CStringType.UnicodeString or CStringType.UnicodeHexString)
                        text.Append("FEFF").Append(Convert.ToHexString(Encoding.BigEndianUnicode.GetBytes(str.Value)));
                    else
                        foreach (char character in str.Value)
                        {
                            if (character > 0xFF) throw new InvalidOperationException("페이지의 문자열을 그대로 다시 쓸 수 없습니다.");
                            text.Append(((int)character).ToString("X2", CultureInfo.InvariantCulture));
                        }
                    text.Append('>');
                    break;
                case CName name:
                    text.Append(EscapeName(name.Name));
                    break;
                case CInteger integer:
                    text.Append(integer.Value.ToString(CultureInfo.InvariantCulture));
                    break;
                case CReal real:
                    text.Append(FormatReal(real.Value));
                    break;
                default:
                    throw new InvalidOperationException($"페이지 내용({value.GetType().Name})을 그대로 다시 쓸 수 없습니다.");
            }
        }

        private static string FormatReal(double value)
        {
            if (double.IsNaN(value) || double.IsInfinity(value)) throw new InvalidOperationException("페이지에 잘못된 숫자가 있습니다.");
            string result = value.ToString("0.##########", CultureInfo.InvariantCulture);
            return result == "-0" ? "0" : result;
        }

        private static string EscapeName(string name)
        {
            // Names are parsed with #xx escapes resolved into byte characters. Raw non-ASCII bytes are not recoverable.
            if (name.Contains('\uFFFD')) throw new InvalidOperationException("페이지의 이름 형식을 그대로 다시 쓸 수 없습니다.");
            var text = new StringBuilder("/");
            foreach (char character in name.StartsWith('/') ? name.Substring(1) : name)
            {
                if (character > 0xFF) throw new InvalidOperationException("페이지의 이름 형식을 그대로 다시 쓸 수 없습니다.");
                if (character < 0x21 || character > 0x7E || "#()<>[]{}/%".IndexOf(character) >= 0)
                    text.Append('#').Append(((int)character).ToString("X2", CultureInfo.InvariantCulture));
                else text.Append(character);
            }
            return text.ToString();
        }

        /// <summary>Decoded bytes of all content streams of the page, in drawing order.</summary>
        internal static byte[] ReadBytes(PdfPage page)
        {
            using var output = new MemoryStream();
            foreach (var item in page.Contents.Elements)
            {
                var dictionary = (item is PdfReference reference ? reference.Value : item) as PdfDictionary;
                if (dictionary?.Stream == null) continue;
                byte[] data = dictionary.Stream.UnfilteredValue;
                output.Write(data, 0, data.Length);
                output.WriteByte((byte)'\n');
            }
            return output.ToArray();
        }

        internal static byte[] Extract(byte[] data, out List<byte[]> images)
        {
            images = new List<byte[]>();
            if (IndexOf(data, "BI", 0) < 0) return data;
            var output = new MemoryStream(data.Length);
            int copied = 0;
            for (int index = 0; index < data.Length;)
            {
                byte value = data[index];
                if (value == '%') { index = SkipComment(data, index); continue; }
                if (value == '(') { index = SkipLiteral(data, index); continue; }
                if (value == '<') { index = index + 1 < data.Length && data[index + 1] == '<' ? index + 2 : SkipHex(data, index); continue; }
                if (IsWhite(value) || IsDelimiter(value)) { index++; continue; }
                int end = TokenEnd(data, index);
                if (end - index == 2 && data[index] == 'B' && data[index + 1] == 'I')
                {
                    int imageEnd = InlineImageEnd(data, end);
                    if (imageEnd < 0) throw new InvalidOperationException("페이지의 인라인 이미지를 읽을 수 없어 수정할 수 없습니다.");
                    output.Write(data, copied, index - copied);
                    byte[] marker = Bytes.GetBytes($" /{Marker}{images.Count} Do ");
                    output.Write(marker, 0, marker.Length);
                    images.Add(data[index..imageEnd]);
                    index = copied = imageEnd;
                    continue;
                }
                index = end;
            }
            output.Write(data, copied, data.Length - copied);
            return output.ToArray();
        }

        internal static byte[] Restore(byte[] content, List<byte[]> images)
        {
            if (images == null || images.Count == 0) return content;
            string text = Bytes.GetString(content);
            string restored = Regex.Replace(text, "/" + Marker + @"(\d+)\s+Do\b", match =>
            {
                int number = int.Parse(match.Groups[1].Value, CultureInfo.InvariantCulture);
                return Bytes.GetString(images[number]);
            });
            return Bytes.GetBytes(restored);
        }

        /// <summary>Returns the index just after the "EI" operator of an inline image whose "BI" ends at start.</summary>
        private static int InlineImageEnd(byte[] data, int start)
        {
            int id = -1;
            for (int index = start; index < data.Length;)
            {
                byte value = data[index];
                if (value == '%') { index = SkipComment(data, index); continue; }
                if (value == '(') { index = SkipLiteral(data, index); continue; }
                if (value == '<') { index = index + 1 < data.Length && data[index + 1] == '<' ? index + 2 : SkipHex(data, index); continue; }
                if (IsWhite(value) || IsDelimiter(value)) { index++; continue; }
                int end = TokenEnd(data, index);
                if (end - index == 2 && data[index] == 'I' && data[index + 1] == 'D') { id = end; break; }
                index = end;
            }
            if (id < 0 || id >= data.Length) return -1;
            string dictionary = Bytes.GetString(data, start, id - 2 - start);
            int dataStart = id + 1; // A single white-space character follows ID.
            int? length = ExpectedLength(dictionary);
            if (length.HasValue)
            {
                int after = dataStart + length.Value;
                while (after < data.Length && IsWhite(data[after])) after++;
                if (after + 1 < data.Length && data[after] == 'E' && data[after + 1] == 'I' &&
                    (after + 2 == data.Length || IsWhite(data[after + 2]) || IsDelimiter(data[after + 2])))
                    return after + 2;
            }
            // Filtered data: the first "EI" surrounded by white space that is followed by plausible content.
            for (int index = dataStart; index + 1 < data.Length; index++)
            {
                if (data[index] != 'E' || data[index + 1] != 'I' || index == dataStart || !IsWhite(data[index - 1])) continue;
                int after = index + 2;
                if (after < data.Length && !IsWhite(data[after]) && !IsDelimiter(data[after])) continue;
                if (LooksLikeContent(data, after)) return after;
            }
            return -1;
        }

        /// <summary>Byte count of unfiltered inline image data, or null when it cannot be computed.</summary>
        private static int? ExpectedLength(string dictionary)
        {
            string Value(params string[] keys)
            {
                foreach (string key in keys)
                {
                    var match = Regex.Match(dictionary, "/" + key + @"(?![A-Za-z])\s*(/[^\s/\[\]<>()]+|\[[^\]]*\]|[-+0-9.]+|true|false)");
                    if (match.Success) return match.Groups[1].Value;
                }
                return null;
            }
            if (Value("F", "Filter") != null) return null;
            if (!int.TryParse(Value("W", "Width"), out int width) || !int.TryParse(Value("H", "Height"), out int height)) return null;
            bool mask = Value("IM", "ImageMask") == "true";
            int bits = mask ? 1 : int.TryParse(Value("BPC", "BitsPerComponent"), out int parsed) ? parsed : 0;
            string space = Value("CS", "ColorSpace");
            int components = mask ? 1 : space switch
            {
                "/G" or "/DeviceGray" or "/CalGray" => 1,
                "/RGB" or "/DeviceRGB" or "/CalRGB" => 3,
                "/CMYK" or "/DeviceCMYK" => 4,
                _ when space != null && space.StartsWith("[") && Regex.IsMatch(space, @"^\[\s*/(I|Indexed)\b") => 1,
                _ => 0,
            };
            if (bits <= 0 || components == 0 || width <= 0 || height <= 0) return null;
            long length = (long)height * (((long)width * components * bits + 7) / 8);
            return length > int.MaxValue ? null : (int)length;
        }

        private static bool LooksLikeContent(byte[] data, int start)
        {
            int end = Math.Min(data.Length, start + 32);
            for (int index = start; index < end; index++)
                if (data[index] > 0x7E || data[index] < 0x20 && !IsWhite(data[index])) return false;
            return true;
        }

        private static int TokenEnd(byte[] data, int index)
        {
            while (index < data.Length && !IsWhite(data[index]) && !IsDelimiter(data[index])) index++;
            return index;
        }

        private static int SkipComment(byte[] data, int index)
        {
            while (index < data.Length && data[index] != '\n' && data[index] != '\r') index++;
            return index;
        }

        private static int SkipLiteral(byte[] data, int index)
        {
            int depth = 0;
            for (; index < data.Length; index++)
            {
                if (data[index] == '\\') { index++; continue; }
                if (data[index] == '(') depth++;
                else if (data[index] == ')' && --depth == 0) return index + 1;
            }
            return data.Length;
        }

        private static int SkipHex(byte[] data, int index)
        {
            while (index < data.Length && data[index] != '>') index++;
            return Math.Min(data.Length, index + 1);
        }

        private static int IndexOf(byte[] data, string value, int start)
        {
            for (int index = start; index + value.Length <= data.Length; index++)
                if (data[index] == value[0] && data[index + 1] == value[1]) return index;
            return -1;
        }

        private static bool IsWhite(byte value) => value is 0 or 9 or 10 or 12 or 13 or 32;
        private static bool IsDelimiter(byte value) => value is (byte)'(' or (byte)')' or (byte)'<' or (byte)'>' or (byte)'[' or (byte)']' or (byte)'{' or (byte)'}' or (byte)'/' or (byte)'%';
    }
}
