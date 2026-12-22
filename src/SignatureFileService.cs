using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;

namespace OCSigInstaller
{
    public static class SignatureFileService
    {
        private static readonly Regex RoamingEmailSuffixRegex = new Regex(@"\([^()\s]+@[^()\s]+\)\s*$", RegexOptions.Compiled);
        private static readonly Regex StyleBlockRegex = new Regex(@"<style\b[^>]*>[\s\S]*?</style>", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex ScriptBlockRegex = new Regex(@"<script\b[^>]*>[\s\S]*?</script>", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex HeadBlockRegex = new Regex(@"<head\b[^>]*>[\s\S]*?</head>", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex ConditionalCommentRegex = new Regex(@"<!--\[if[\s\S]*?\]>|<!\[endif\]-->", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex HtmlCommentRegex = new Regex(@"<!--[\s\S]*?-->", RegexOptions.Compiled);
        private static readonly Regex LineBreakTagRegex = new Regex(@"<br\s*/?>|</tr\s*>|</p\s*>|</div\s*>|</h[1-6]\s*>|</li\s*>", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex AnyTagRegex = new Regex(@"<[^>]+>", RegexOptions.Compiled);
        private static readonly Regex NumericEntityRegex = new Regex(@"&#(x?[0-9a-fA-F]+);", RegexOptions.Compiled);
        private static readonly Regex MultiSpaceRegex = new Regex(@"[ \t]{2,}", RegexOptions.Compiled);
        private static readonly Regex MultiNewlineRegex = new Regex(@"(\r?\n){3,}", RegexOptions.Compiled);

        public static List<SignatureInfo> ListSignatures(string signaturesDir)
        {
            Dictionary<string, SignatureInfo> map = new Dictionary<string, SignatureInfo>(StringComparer.OrdinalIgnoreCase);

            if (string.IsNullOrEmpty(signaturesDir) || !Directory.Exists(signaturesDir))
            {
                return new List<SignatureInfo>();
            }

            string[] files = Directory.GetFiles(signaturesDir);
            for (int i = 0; i < files.Length; i++)
            {
                string file = files[i];
                string ext = Path.GetExtension(file).ToLowerInvariant();
                if (ext != ".htm" && ext != ".html" && ext != ".rtf" && ext != ".txt")
                {
                    continue;
                }

                string baseName = Path.GetFileNameWithoutExtension(file);
                if (string.IsNullOrEmpty(baseName))
                {
                    continue;
                }

                SignatureInfo info;
                if (!map.TryGetValue(baseName, out info))
                {
                    info = new SignatureInfo();
                    info.Name = baseName;
                    info.IsRoamingNamed = RoamingEmailSuffixRegex.IsMatch(baseName);
                    string filesFolder = Path.Combine(signaturesDir, baseName + "_files");
                    if (Directory.Exists(filesFolder))
                    {
                        info.HasFilesFolder = true;
                        info.FilesFolderPath = filesFolder;
                    }
                    map[baseName] = info;
                }

                FileInfo fi = new FileInfo(file);
                if (fi.LastWriteTime > info.LastModified)
                {
                    info.LastModified = fi.LastWriteTime;
                }
                info.SizeBytes += fi.Length;

                if (ext == ".htm" || ext == ".html")
                {
                    if (!info.HasHtm || ext == ".htm")
                    {
                        info.HasHtm = true;
                        info.HtmPath = file;
                    }
                }
                else if (ext == ".rtf")
                {
                    info.HasRtf = true;
                    info.RtfPath = file;
                }
                else if (ext == ".txt")
                {
                    info.HasTxt = true;
                    info.TxtPath = file;
                }
            }

            List<SignatureInfo> list = new List<SignatureInfo>(map.Values);
            list.Sort(delegate(SignatureInfo a, SignatureInfo b)
            {
                return string.Compare(a.Name, b.Name, StringComparison.OrdinalIgnoreCase);
            });
            return list;
        }

        public static string SanitizeSignatureName(string rawName)
        {
            if (string.IsNullOrEmpty(rawName))
            {
                return "";
            }

            string cleaned = rawName.Trim();
            char[] invalid = Path.GetInvalidFileNameChars();
            StringBuilder sb = new StringBuilder(cleaned.Length);
            for (int i = 0; i < cleaned.Length; i++)
            {
                char c = cleaned[i];
                bool isInvalid = false;
                for (int j = 0; j < invalid.Length; j++)
                {
                    if (c == invalid[j])
                    {
                        isInvalid = true;
                        break;
                    }
                }
                if (!isInvalid)
                {
                    sb.Append(c);
                }
            }

            string result = sb.ToString().Trim().TrimEnd('.');
            return result;
        }

        public static SignatureInfo InstallSignature(string sourceHtmPath, string signatureName, string signaturesDir, bool autoGenerateTxtAndRtf)
        {
            if (string.IsNullOrEmpty(sourceHtmPath) || !File.Exists(sourceHtmPath))
            {
                throw new FileNotFoundException("Source HTML signature file not found.", sourceHtmPath);
            }

            string safeName = SanitizeSignatureName(signatureName);
            if (string.IsNullOrEmpty(safeName))
            {
                throw new ArgumentException("Signature name cannot be empty or contain only invalid characters.", "signatureName");
            }

            if (string.IsNullOrEmpty(signaturesDir))
            {
                throw new ArgumentException("Signatures directory cannot be empty.", "signaturesDir");
            }

            if (!Directory.Exists(signaturesDir))
            {
                Directory.CreateDirectory(signaturesDir);
            }

            string sourceDir = Path.GetDirectoryName(sourceHtmPath);
            string sourceBase = Path.GetFileNameWithoutExtension(sourceHtmPath);

            string destHtm = Path.Combine(signaturesDir, safeName + ".htm");
            string destTxt = Path.Combine(signaturesDir, safeName + ".txt");
            string destRtf = Path.Combine(signaturesDir, safeName + ".rtf");
            string destFilesDir = Path.Combine(signaturesDir, safeName + "_files");

            string htmlContent = File.ReadAllText(sourceHtmPath, Encoding.UTF8);

            // Copy sibling _files folder if present
            string sourceFilesDir = Path.Combine(sourceDir, sourceBase + "_files");
            bool hasFilesFolder = false;
            if (Directory.Exists(sourceFilesDir))
            {
                if (Directory.Exists(destFilesDir) && !PathsEqual(sourceFilesDir, destFilesDir))
                {
                    Directory.Delete(destFilesDir, true);
                }
                if (!PathsEqual(sourceFilesDir, destFilesDir))
                {
                    CopyDirectoryRecursive(sourceFilesDir, destFilesDir);
                }
                hasFilesFolder = true;

                // Rewrite references if renamed
                if (!string.Equals(sourceBase, safeName, StringComparison.OrdinalIgnoreCase))
                {
                    htmlContent = ReplaceFolderReferences(htmlContent, sourceBase + "_files", safeName + "_files");
                }
            }

            File.WriteAllText(destHtm, htmlContent, new UTF8Encoding(false));

            string plainText = "";
            string sourceTxt = Path.Combine(sourceDir, sourceBase + ".txt");
            bool hasTxt = false;
            if (File.Exists(sourceTxt))
            {
                if (!PathsEqual(sourceTxt, destTxt))
                {
                    File.Copy(sourceTxt, destTxt, true);
                }
                plainText = File.ReadAllText(destTxt, Encoding.UTF8);
                hasTxt = true;
            }
            else if (autoGenerateTxtAndRtf)
            {
                plainText = ConvertHtmlToPlainText(htmlContent);
                File.WriteAllText(destTxt, plainText, new UTF8Encoding(false));
                hasTxt = true;
            }

            string sourceRtf = Path.Combine(sourceDir, sourceBase + ".rtf");
            bool hasRtf = false;
            if (File.Exists(sourceRtf))
            {
                if (!PathsEqual(sourceRtf, destRtf))
                {
                    File.Copy(sourceRtf, destRtf, true);
                }
                hasRtf = true;
            }
            else if (autoGenerateTxtAndRtf)
            {
                if (string.IsNullOrEmpty(plainText))
                {
                    plainText = ConvertHtmlToPlainText(htmlContent);
                }
                string rtfContent = ConvertPlainTextToRtf(plainText);
                File.WriteAllText(destRtf, rtfContent, Encoding.ASCII);
                hasRtf = true;
            }

            SignatureInfo info = new SignatureInfo();
            info.Name = safeName;
            info.HtmPath = destHtm;
            info.HasHtm = true;
            info.TxtPath = hasTxt ? destTxt : "";
            info.HasTxt = hasTxt;
            info.RtfPath = hasRtf ? destRtf : "";
            info.HasRtf = hasRtf;
            info.FilesFolderPath = hasFilesFolder ? destFilesDir : "";
            info.HasFilesFolder = hasFilesFolder;
            info.LastModified = DateTime.Now;
            info.IsRoamingNamed = RoamingEmailSuffixRegex.IsMatch(safeName);
            return info;
        }

        public static void DeleteSignature(string signatureName, string signaturesDir)
        {
            if (string.IsNullOrEmpty(signatureName) || string.IsNullOrEmpty(signaturesDir))
            {
                return;
            }

            string[] exts = new string[] { ".htm", ".html", ".rtf", ".txt" };
            for (int i = 0; i < exts.Length; i++)
            {
                string path = Path.Combine(signaturesDir, signatureName + exts[i]);
                if (File.Exists(path))
                {
                    File.Delete(path);
                }
            }

            string filesDir = Path.Combine(signaturesDir, signatureName + "_files");
            if (Directory.Exists(filesDir))
            {
                Directory.Delete(filesDir, true);
            }
        }

        public static string ConvertHtmlToPlainText(string html)
        {
            if (string.IsNullOrEmpty(html))
            {
                return "";
            }

            string text = html;
            text = HeadBlockRegex.Replace(text, "");
            text = StyleBlockRegex.Replace(text, "");
            text = ScriptBlockRegex.Replace(text, "");
            text = ConditionalCommentRegex.Replace(text, "");
            text = HtmlCommentRegex.Replace(text, "");
            text = LineBreakTagRegex.Replace(text, "\r\n");
            text = AnyTagRegex.Replace(text, "");
            text = DecodeHtmlEntities(text);

            // Normalize lines
            text = text.Replace("\r\n", "\n").Replace("\r", "\n");
            string[] lines = text.Split('\n');
            List<string> cleanedLines = new List<string>();
            for (int i = 0; i < lines.Length; i++)
            {
                string line = lines[i].Replace('\u00A0', ' ').Trim();
                line = MultiSpaceRegex.Replace(line, " ");
                cleanedLines.Add(line);
            }

            string joined = string.Join("\r\n", cleanedLines.ToArray());
            joined = MultiNewlineRegex.Replace(joined, "\r\n\r\n");
            return joined.Trim();
        }

        public static string ConvertPlainTextToRtf(string plainText)
        {
            StringBuilder sb = new StringBuilder();
            sb.Append(@"{\rtf1\ansi\ansicpg1252\deff0{\fonttbl{\f0\fswiss\fcharset0 Arial;}}");
            sb.Append(@"\viewkind4\uc1\pard\f0\fs20 ");

            if (!string.IsNullOrEmpty(plainText))
            {
                string normalized = plainText.Replace("\r\n", "\n").Replace("\r", "\n");
                for (int i = 0; i < normalized.Length; i++)
                {
                    char c = normalized[i];
                    if (c == '\\')
                    {
                        sb.Append(@"\\");
                    }
                    else if (c == '{')
                    {
                        sb.Append(@"\{");
                    }
                    else if (c == '}')
                    {
                        sb.Append(@"\}");
                    }
                    else if (c == '\n')
                    {
                        sb.Append(@"\par ");
                    }
                    else if (c == '\t')
                    {
                        sb.Append(@"\tab ");
                    }
                    else if (c >= 0x20 && c <= 0x7E)
                    {
                        sb.Append(c);
                    }
                    else
                    {
                        int code = (int)c;
                        if (code > 32767)
                        {
                            code -= 65536;
                        }
                        sb.Append(@"\u");
                        sb.Append(code.ToString(CultureInfo.InvariantCulture));
                        sb.Append('?');
                    }
                }
            }

            sb.Append('}');
            return sb.ToString();
        }

        private static string DecodeHtmlEntities(string input)
        {
            if (string.IsNullOrEmpty(input)) return "";

            string text = input;
            text = text.Replace("&nbsp;", " ");
            text = text.Replace("&amp;", "&");
            text = text.Replace("&lt;", "<");
            text = text.Replace("&gt;", ">");
            text = text.Replace("&quot;", "\"");
            text = text.Replace("&apos;", "'");
            text = text.Replace("&#39;", "'");
            text = text.Replace("&copy;", "\u00A9");
            text = text.Replace("&reg;", "\u00AE");
            text = text.Replace("&trade;", "\u2122");
            text = text.Replace("&mdash;", "\u2014");
            text = text.Replace("&ndash;", "\u2013");
            text = text.Replace("&bull;", "\u2022");
            text = text.Replace("&middot;", "\u00B7");

            text = NumericEntityRegex.Replace(text, delegate(Match m)
            {
                string val = m.Groups[1].Value;
                int codePoint;
                bool ok;
                if (val.StartsWith("x", StringComparison.OrdinalIgnoreCase))
                {
                    ok = int.TryParse(val.Substring(1), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out codePoint);
                }
                else
                {
                    ok = int.TryParse(val, NumberStyles.Integer, CultureInfo.InvariantCulture, out codePoint);
                }
                if (ok && codePoint > 0 && codePoint <= 0x10FFFF)
                {
                    try
                    {
                        return char.ConvertFromUtf32(codePoint);
                    }
                    catch
                    {
                        return m.Value;
                    }
                }
                return m.Value;
            });

            return text;
        }

        private static string ReplaceFolderReferences(string html, string oldFolderName, string newFolderName)
        {
            string result = Regex.Replace(html, Regex.Escape(oldFolderName) + @"(?=[/\\""'])", newFolderName, RegexOptions.IgnoreCase);
            string oldEncoded = Uri.EscapeDataString(oldFolderName);
            string newEncoded = Uri.EscapeDataString(newFolderName);
            if (!string.Equals(oldEncoded, oldFolderName, StringComparison.OrdinalIgnoreCase))
            {
                result = Regex.Replace(result, Regex.Escape(oldEncoded) + @"(?=[/\\""'])", newEncoded, RegexOptions.IgnoreCase);
            }
            return result;
        }

        private static void CopyDirectoryRecursive(string sourceDir, string targetDir)
        {
            if (!Directory.Exists(targetDir))
            {
                Directory.CreateDirectory(targetDir);
            }

            string[] files = Directory.GetFiles(sourceDir);
            for (int i = 0; i < files.Length; i++)
            {
                string file = files[i];
                string destFile = Path.Combine(targetDir, Path.GetFileName(file));
                File.Copy(file, destFile, true);
            }

            string[] subDirs = Directory.GetDirectories(sourceDir);
            for (int i = 0; i < subDirs.Length; i++)
            {
                string subDir = subDirs[i];
                string destSubDir = Path.Combine(targetDir, Path.GetFileName(subDir));
                CopyDirectoryRecursive(subDir, destSubDir);
            }
        }

        private static bool PathsEqual(string a, string b)
        {
            string fullA = Path.GetFullPath(a).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
            string fullB = Path.GetFullPath(b).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
            return string.Equals(fullA, fullB, StringComparison.OrdinalIgnoreCase);
        }
    }
}
