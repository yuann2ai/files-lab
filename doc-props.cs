// hwp, doc, xls, ppt, pdf 의 작성자/마지막 저장자/회사 속성을 읽는다. 파일은 읽기만 한다.
// sort.ps1 이 Add-Type 으로 불러온다. Windows PowerShell 5.1 의 컴파일러에 맞춰 C# 5 문법만 쓴다.
using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;
using Microsoft.Win32.SafeHandles;
using System.Text;
using System.Text.RegularExpressions;

namespace FilesLab
{
    public static class DocProps
    {
        static readonly Encoding Latin1 = Encoding.GetEncoding(28591);

        // ---- 다운로드 출처 (Zone.Identifier 스트림) ----

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        static extern SafeFileHandle CreateFile(string name, uint access, uint share, IntPtr security, uint disposition, uint flags, IntPtr template);

        // 다운로드한 사이트의 호스트 이름. 정보가 없으면 null
        public static string ReadDownloadHost(string path)
        {
            using (var handle = CreateFile(path + ":Zone.Identifier", 0x80000000, 7, IntPtr.Zero, 3, 0, IntPtr.Zero))
            {
                if (handle.IsInvalid) return null;
                using (var stream = new FileStream(handle, FileAccess.Read))
                {
                    var m = Regex.Match(Encoding.UTF8.GetString(ReadBytes(stream, 64 * 1024)), @"^HostUrl=(\S+)", RegexOptions.Multiline);
                    Uri uri;
                    return m.Success && Uri.TryCreate(m.Groups[1].Value, UriKind.Absolute, out uri) ? uri.Host : null;
                }
            }
        }

        // ---- OLE 복합 문서 (hwp 5.x, doc, xls, ppt) ----

        // 필요한 메서드까지만 선언한다. 순서는 COM 정의와 같아야 한다
        [ComImport, Guid("0000000B-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
        interface IStorage
        {
            void CreateStream([MarshalAs(UnmanagedType.LPWStr)] string name, uint mode, uint r1, uint r2, out IStream stream);
            [PreserveSig]
            int OpenStream([MarshalAs(UnmanagedType.LPWStr)] string name, IntPtr r1, uint mode, uint r2, out IStream stream);
        }

        [DllImport("ole32.dll", CharSet = CharSet.Unicode)]
        static extern int StgIsStorageFile(string path);

        [DllImport("ole32.dll", CharSet = CharSet.Unicode)]
        static extern int StgOpenStorage(string path, IntPtr priority, uint mode, IntPtr exclude, uint reserved, out IStorage storage);

        // OLE 형식이 아니면(hwp 3.0 등) null
        public static Dictionary<string, string> ReadOle(string path)
        {
            if (StgIsStorageFile(path) != 0) return null;
            var result = new Dictionary<string, string>();
            IStorage storage;
            Marshal.ThrowExceptionForHR(StgOpenStorage(path, IntPtr.Zero, 0x20, IntPtr.Zero, 0, out storage)); // 읽기 전용
            try
            {
                foreach (var name in new[] { "\u0005HwpSummaryInformation", "\u0005SummaryInformation" })
                {
                    var data = ReadStream(storage, name);
                    if (data == null) continue;
                    var p = ParsePropertySet(data);
                    Put(result, "author", p, 4);
                    Put(result, "saver", p, 8);
                }
                var doc = ReadStream(storage, "\u0005DocumentSummaryInformation");
                if (doc != null) Put(result, "company", ParsePropertySet(doc), 15);
            }
            finally { Marshal.ReleaseComObject(storage); }
            return result;
        }

        static void Put(Dictionary<string, string> result, string key, Dictionary<uint, string> props, uint id)
        {
            string value;
            if (!result.ContainsKey(key) && props.TryGetValue(id, out value) && value.Length > 0) result[key] = value;
        }

        static byte[] ReadStream(IStorage storage, string name)
        {
            IStream stream;
            if (storage.OpenStream(name, IntPtr.Zero, 0x10, 0, out stream) != 0) return null;
            try
            {
                System.Runtime.InteropServices.ComTypes.STATSTG stat;
                stream.Stat(out stat, 1);
                if (stat.cbSize > 1024 * 1024) return null;
                var data = new byte[stat.cbSize];
                stream.Read(data, data.Length, IntPtr.Zero);
                return data;
            }
            finally { Marshal.ReleaseComObject(stream); }
        }

        // 첫 번째 섹션의 문자열 속성만 읽는다. 손상된 값은 건너뛴다
        static Dictionary<uint, string> ParsePropertySet(byte[] d)
        {
            var props = new Dictionary<uint, string>();
            if (d.Length < 48) return props;
            long section = BitConverter.ToUInt32(d, 44);
            if (section + 8 > d.Length) return props;
            long count = BitConverter.ToUInt32(d, (int)section + 4);
            if (section + 8 + count * 8 > d.Length) return props;

            var offsets = new Dictionary<uint, long>();
            for (int i = 0; i < count; i++)
            {
                int at = (int)section + 8 + i * 8;
                offsets[BitConverter.ToUInt32(d, at)] = section + BitConverter.ToUInt32(d, at + 4);
            }

            int codePage = Encoding.Default.CodePage;
            long cp;
            if (offsets.TryGetValue(1, out cp) && cp + 6 <= d.Length) codePage = BitConverter.ToUInt16(d, (int)cp + 4);

            foreach (var pair in offsets)
            {
                if (pair.Key < 2 || pair.Value + 8 > d.Length) continue;
                int at = (int)pair.Value;
                uint type = BitConverter.ToUInt32(d, at);
                if (type != 30 && type != 31) continue; // VT_LPSTR, VT_LPWSTR
                long size = BitConverter.ToUInt32(d, at + 4);
                if (type == 31) size *= 2;
                if (at + 8 + size > d.Length) continue;
                try
                {
                    var encoding = type == 31 ? Encoding.Unicode : Encoding.GetEncoding(codePage);
                    var text = encoding.GetString(d, at + 8, (int)size);
                    int end = text.IndexOf('\0');
                    props[pair.Key] = (end >= 0 ? text.Substring(0, end) : text).Trim();
                }
                catch (ArgumentException) { }
                catch (NotSupportedException) { }
            }
            return props;
        }

        // ---- PDF ----

        const int WholeLimit = 32 * 1024 * 1024;

        public static Dictionary<string, string> ReadPdf(string path)
        {
            var result = new Dictionary<string, string>();
            var raw = ReadPdfText(path);
            if (raw.IndexOf("%PDF-", 0, Math.Min(raw.Length, 1024), StringComparison.Ordinal) < 0)
                throw new InvalidDataException("PDF 형식이 아닙니다.");

            // 암호화된 PDF 는 Info 문자열도 암호화돼 있으므로 XMP 만 본다
            if (!Regex.IsMatch(raw, @"/Encrypt\s*(\d+\s+\d+\s+R|<<)"))
            {
                foreach (var key in new[] { "Author", "Company" })
                {
                    var value = FindPdfString(raw, raw, key);
                    if (value != null) result[key.ToLowerInvariant()] = value;
                }
                if (!result.ContainsKey("author")) ReadObjectStreams(raw, result);
            }
            if (!result.ContainsKey("author"))
            {
                var m = Regex.Match(raw, @"<dc:creator>.{0,200}?<rdf:li[^>]*>(.{1,400}?)</rdf:li>", RegexOptions.Singleline);
                if (m.Success)
                {
                    var text = Encoding.UTF8.GetString(Latin1.GetBytes(m.Groups[1].Value));
                    AddClean(result, "author", System.Net.WebUtility.HtmlDecode(text));
                }
            }
            return result;
        }

        // 큰 파일은 속성이 주로 있는 앞뒤만 읽는다
        static string ReadPdfText(string path)
        {
            using (var f = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
            {
                if (f.Length <= WholeLimit) return Latin1.GetString(ReadBytes(f, (int)f.Length));
                var head = Latin1.GetString(ReadBytes(f, 2 * 1024 * 1024));
                f.Seek(-8 * 1024 * 1024, SeekOrigin.End);
                return head + "\n" + Latin1.GetString(ReadBytes(f, 8 * 1024 * 1024));
            }
        }

        static byte[] ReadBytes(Stream s, int count)
        {
            var data = new byte[count];
            int done = 0, n;
            while (done < count && (n = s.Read(data, done, count - done)) > 0) done += n;
            if (done < count) Array.Resize(ref data, done);
            return data;
        }

        // PDF 1.5 이상은 Info 가 압축된 객체 스트림 안에 있을 수 있다
        static void ReadObjectStreams(string raw, Dictionary<string, string> result)
        {
            var streams = Regex.Matches(raw, @"/Type\s*/ObjStm");
            for (int i = streams.Count - 1; i >= 0 && i >= streams.Count - 300; i--)
            {
                int start = raw.IndexOf("stream", streams[i].Index, StringComparison.Ordinal);
                if (start < 0 || start - streams[i].Index > 1000) continue;
                start += 6;
                if (start < raw.Length && raw[start] == '\r') start++;
                if (start < raw.Length && raw[start] == '\n') start++;
                int end = raw.IndexOf("endstream", start, StringComparison.Ordinal);
                if (end < start + 3) continue;

                string text;
                try
                {
                    // zlib 머리 2바이트를 건너뛴다
                    using (var input = new MemoryStream(Latin1.GetBytes(raw.Substring(start + 2, end - start - 2))))
                    using (var inflate = new DeflateStream(input, CompressionMode.Decompress))
                        text = Latin1.GetString(ReadBytes(inflate, 4 * 1024 * 1024));
                }
                catch (InvalidDataException) { continue; }

                foreach (var key in new[] { "Author", "Company" })
                {
                    if (result.ContainsKey(key.ToLowerInvariant())) continue;
                    var value = FindPdfString(text, raw, key);
                    if (value != null) result[key.ToLowerInvariant()] = value;
                }
                if (result.ContainsKey("author")) return;
            }
        }

        // 여러 번 저장된 파일은 마지막 값이 최신이다
        static string FindPdfString(string text, string raw, string key)
        {
            var matches = Regex.Matches(text, "/" + key + @"\s*(?:(?=\()|(?=<[^<])|(\d+)\s+(\d+)\s+R)");
            for (int i = matches.Count - 1; i >= 0; i--)
            {
                var m = matches[i];
                string value = null;
                if (m.Groups[1].Success)
                {
                    var target = Regex.Match(raw, @"(?<!\d)" + m.Groups[1].Value + @"\s+" + m.Groups[2].Value + @"\s+obj\s*(?=[(<])");
                    if (target.Success) value = ParsePdfString(raw, target.Index + target.Length);
                }
                else value = ParsePdfString(text, m.Index + m.Length);
                value = Clean(value);
                if (value != null) return value;
            }
            return null;
        }

        static string ParsePdfString(string s, int at)
        {
            var bytes = new List<byte>();
            int limit = Math.Min(s.Length, at + 4000);
            if (s[at] == '<')
            {
                var hex = new StringBuilder();
                for (int i = at + 1; i < limit && s[i] != '>'; i++) if (Uri.IsHexDigit(s[i])) hex.Append(s[i]);
                if (hex.Length % 2 == 1) hex.Append('0');
                for (int i = 0; i < hex.Length; i += 2) bytes.Add(Convert.ToByte(hex.ToString(i, 2), 16));
            }
            else
            {
                int depth = 1;
                for (int i = at + 1; i < limit; i++)
                {
                    char c = s[i];
                    if (c == '\\' && i + 1 < limit)
                    {
                        c = s[++i];
                        if (c >= '0' && c <= '7')
                        {
                            int value = 0, n = 0;
                            while (n < 3 && i < limit && s[i] >= '0' && s[i] <= '7') { value = value * 8 + (s[i] - '0'); i++; n++; }
                            i--;
                            bytes.Add((byte)value);
                            continue;
                        }
                        if (c == '\r') { if (i + 1 < limit && s[i + 1] == '\n') i++; continue; }
                        if (c == '\n') continue;
                        int k = "nrtbf".IndexOf(c);
                        bytes.Add((byte)(k >= 0 ? "\n\r\t\b\f"[k] : c));
                        continue;
                    }
                    if (c == '(') depth++;
                    if (c == ')' && --depth == 0) break;
                    bytes.Add((byte)c);
                }
            }
            return DecodePdfBytes(bytes.ToArray());
        }

        static string DecodePdfBytes(byte[] b)
        {
            if (b.Length >= 2 && b[0] == 0xFE && b[1] == 0xFF) return Encoding.BigEndianUnicode.GetString(b, 2, b.Length - 2);
            if (b.Length >= 2 && b[0] == 0xFF && b[1] == 0xFE) return Encoding.Unicode.GetString(b, 2, b.Length - 2);
            // 표준은 아니지만 UTF-8 이나 CP949 를 그대로 넣는 한국어 프로그램이 있다
            foreach (var page in new[] { 65001, 949 })
            {
                try
                {
                    return Encoding.GetEncoding(page, EncoderFallback.ExceptionFallback, DecoderFallback.ExceptionFallback).GetString(b).TrimStart('\uFEFF');
                }
                catch (DecoderFallbackException) { }
            }
            return Latin1.GetString(b);
        }

        static void AddClean(Dictionary<string, string> result, string key, string value)
        {
            value = Clean(value);
            if (value != null) result[key] = value;
        }

        static string Clean(string value)
        {
            if (value == null) return null;
            value = value.Trim('\0', ' ', '\t', '\r', '\n');
            if (value.Length == 0 || value.Length > 200) return null;
            foreach (char c in value) if (char.IsControl(c) || c == '\uFFFD') return null;
            return value;
        }
    }
}
