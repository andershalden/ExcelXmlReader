using System;
using System.Collections.Generic;
using System.Drawing;
using System.Text.RegularExpressions;

namespace ExcelXmlReader
{
    /// <summary>Very lightweight XML syntax highlighter for RichTextBox.</summary>
    public static class XmlColorizer
    {
        // Token colours (dark-theme)
        private static readonly Color ColText       = Color.FromArgb(220, 220, 170);  // plain text / values
        private static readonly Color ColBracket    = Color.FromArgb(128, 128, 128);  // < > / ? !
        private static readonly Color ColElement    = Color.FromArgb(86,  156, 214);  // element names
        private static readonly Color ColAttrName   = Color.FromArgb(156, 220, 254);  // attribute names
        private static readonly Color ColAttrValue  = Color.FromArgb(206, 145, 120);  // attribute values
        private static readonly Color ColComment    = Color.FromArgb(106, 153,  85);  // <!-- … -->
        private static readonly Color ColProcInstr  = Color.FromArgb(189, 183, 107);  // <?xml … ?>
        private static readonly Color ColCdata      = Color.FromArgb(200, 200, 200);
        private static readonly Color ColDecl       = Color.FromArgb(86,  156, 214);

        // Pattern order matters
        private static readonly Regex _tokenizer = new Regex(
            @"(<!--[\s\S]*?-->)" +                      // 1 comment
            @"|(<!\[CDATA\[[\s\S]*?\]\]>)" +            // 2 cdata
            @"|(<\?[\s\S]*?\?>)" +                      // 3 proc instr / xml decl
            @"|(</?[A-Za-z_][\w:.-]*)" +                // 4 open/close tag name
            @"|(/>|>)" +                                // 5 close bracket
            @"|([A-Za-z_][\w:.-]*)\s*=\s*(""[^""]*""|'[^']*')" +  // 6+7 attr=value
            @"|([^<]+)",                                // 8 text content
            RegexOptions.Compiled | RegexOptions.Multiline);

        public static IEnumerable<(string text, Color color)> Tokenize(string xml)
        {
            int pos = 0;
            foreach (Match m in _tokenizer.Matches(xml))
            {
                // Gap fill
                if (m.Index > pos)
                    yield return (xml[pos..m.Index], ColText);

                if (m.Groups[1].Success)        // comment
                    yield return (m.Value, ColComment);
                else if (m.Groups[2].Success)   // CDATA
                    yield return (m.Value, ColCdata);
                else if (m.Groups[3].Success)   // proc instr
                {
                    // colour <?xml specially
                    yield return ("<", ColBracket);
                    yield return (m.Value[1..^1].TrimEnd('?'), ColProcInstr);
                    yield return ("?>", ColBracket);
                }
                else if (m.Groups[4].Success)   // tag name
                {
                    string tag = m.Groups[4].Value;
                    // Leading < and optional /
                    int nameStart = tag.IndexOfAny(new[]{'<'});
                    yield return ("<", ColBracket);
                    if (tag.Length > 1 && tag[1] == '/')
                        yield return ("/", ColBracket);
                    yield return (tag.TrimStart('<').TrimStart('/'), ColElement);
                }
                else if (m.Groups[5].Success)   // /> or >
                    yield return (m.Value, ColBracket);
                else if (m.Groups[6].Success)   // attr name = value
                {
                    yield return (" " + m.Groups[6].Value, ColAttrName);
                    yield return ("=", ColBracket);
                    yield return (m.Groups[7].Value, ColAttrValue);
                }
                else                             // text
                    yield return (m.Value, ColText);

                pos = m.Index + m.Length;
            }
            if (pos < xml.Length)
                yield return (xml[pos..], ColText);
        }
    }
}
