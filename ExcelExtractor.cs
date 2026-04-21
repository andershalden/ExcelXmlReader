using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml;
using System.Xml.Linq;

namespace ExcelXmlReader
{
    /// <summary>Represents one customXml part found inside the workbook ZIP.</summary>
    public class CustomXmlPart
    {
        public string ZipEntry       { get; init; } = "";
        public string RawXml         { get; init; } = "";
        public string FormattedXml   { get; init; } = "";
        public string DisplayName    { get; init; } = "";
        public string SuggestedFileName { get; init; } = "";
    }

    /// <summary>Opens an Excel file (OOXML ZIP) and extracts all customXml parts.</summary>
    public static class ExcelCustomXmlExtractor
    {
        public static List<CustomXmlPart> Extract(string filePath)
        {
            var results = new List<CustomXmlPart>();

            using var zip = ZipFile.OpenRead(filePath);

            int index = 0;
            foreach (var entry in zip.Entries)
            {
                // customXml parts live under customXml/ and end with .xml
                // Skip the _rels sub-folder entries
                if (!entry.FullName.StartsWith("customXml/", StringComparison.OrdinalIgnoreCase))
                    continue;
                if (entry.FullName.Contains("/_rels/", StringComparison.OrdinalIgnoreCase))
                    continue;
                if (!entry.Name.EndsWith(".xml", StringComparison.OrdinalIgnoreCase))
                    continue;

                index++;
                string raw = ReadEntry(entry);

                // Detect root element / namespace for a nice display name
                string displayName = BuildDisplayName(raw, index, entry.Name);
                string formatted   = PrettyPrint(raw);
                string suggested   = $"{Path.GetFileNameWithoutExtension(filePath)}_customXml_{index}.xml";

                results.Add(new CustomXmlPart
                {
                    ZipEntry          = entry.FullName,
                    RawXml            = raw,
                    FormattedXml      = formatted,
                    DisplayName       = displayName,
                    SuggestedFileName = suggested
                });
            }

            return results;
        }

        // ── Helpers ───────────────────────────────────────────────────────────
        private static string ReadEntry(ZipArchiveEntry entry)
        {
            using var stream = entry.Open();
            using var reader = new StreamReader(stream, Encoding.UTF8, detectEncodingFromByteOrderMarks: true);
            return reader.ReadToEnd();
        }

        private static string PrettyPrint(string xml)
        {
            try
            {
                var doc = XDocument.Parse(xml, LoadOptions.None);
                var sb  = new StringBuilder();
                var settings = new XmlWriterSettings
                {
                    Indent             = true,
                    IndentChars        = "  ",
                    OmitXmlDeclaration = false,
                    Encoding           = new UTF8Encoding(false),
                    NewLineOnAttributes = false
                };
                using (var writer = XmlWriter.Create(sb, settings))
                    doc.Save(writer);

                return sb.ToString();
            }
            catch
            {
                // If parsing fails return raw
                return xml;
            }
        }

        private static string BuildDisplayName(string xml, int index, string entryName)
        {
            try
            {
                var doc  = XDocument.Parse(xml, LoadOptions.None);
                var root = doc.Root;
                if (root == null) return $"Part {index} ({entryName})";

                string local = root.Name.LocalName;
                string ns    = root.Name.NamespaceName;

                // Truncate long namespace URIs to last segment
                if (!string.IsNullOrEmpty(ns))
                {
                    var nsShort = ns.Length > 60 ? "…" + ns[^40..] : ns;
                    return $"Part {index}: <{local}> [{nsShort}]";
                }
                return $"Part {index}: <{local}>";
            }
            catch
            {
                return $"Part {index} ({entryName})";
            }
        }
    }
}
