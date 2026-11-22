using System.Globalization;
using System.Text;

using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace E2e4.Office.Reflow.Word;

/// <summary>Where one <c>XE</c> field landed: the page number to print (or a range), and the physical page, for sorting.</summary>
internal sealed record IndexOccurrence(int FieldIndex, string Code, int Page, string Number, string? EndNumber);

/// <summary>A run of index text, bold or italic as the <c>XE</c> field's <c>\b</c> and <c>\i</c> ask.</summary>
internal sealed record IndexRun(string Text, bool Bold = false, bool Italic = false);

/// <summary>A paragraph of an index: an entry at a level (1 for a main entry, 2 for a subentry, and so on), or a letter heading (0).</summary>
internal sealed record IndexLine(int Level, IReadOnlyList<IndexRun> Runs)
{
    public string Text => string.Concat(Runs.Select(r => r.Text));
}

/// <summary>
/// Builds the result of an <c>INDEX</c> field from the document's <c>XE</c> fields, as Word does, and writes it as paragraphs in the
/// built-in Index styles.
/// </summary>
/// <remarks>
/// <c>XE</c>: the entry text (<c>Main:Sub:Subsub</c>, with <c>\:</c> for a colon), <c>\b</c> and <c>\i</c> (bold and italic page
/// number), <c>\t</c> (text instead of the page number, such as "See Fruit"), <c>\r</c> (the pages of a bookmark, as a range) and
/// <c>\f</c> (the entry type). <c>INDEX</c>: <c>\e</c> (between an entry and its page numbers, default ", "), <c>\l</c> (between page
/// numbers, default ", "), <c>\g</c> (in a page range, default an en dash), <c>\h</c> (letter headings, the template's "A" becoming
/// each letter), <c>\f</c> (only entries of that type; without it, entries without a type), <c>\k</c> (between an entry and a
/// cross-reference, default as <c>\e</c>), <c>\p</c> (only entries from one letter to another, such as "a--m") and <c>\r</c> (run-in:
/// subentries on the main entry's line). <c>\b</c> (only entries within a bookmark) and <c>\s</c>/<c>\d</c> (chapter-page numbers from a
/// SEQ field) are applied by the caller, which knows where the entries are. <c>\c</c> (columns), <c>\z</c> (language), <c>\a</c> and
/// <c>\y</c> change nothing here. Other switches are reported and otherwise ignored.
/// </remarks>
internal static class WordIndex
{
    private static readonly HashSet<char> XeSwitchesWithArgument = ['t', 'r', 'f', 'y'];
    private static readonly HashSet<char> IndexSwitchesWithArgument = ['e', 'l', 'g', 'h', 'f', 'c', 'z', 'b', 'd', 'k', 'p', 's', 'y'];
    private static readonly HashSet<char> IndexSwitchesIgnored = ['c', 'z', 'y', 'a'];
    private const string IndexSwitchesBuilt = "elghfkprbsd";

    private static readonly StringComparer EntryOrder = StringComparer.Create(CultureInfo.InvariantCulture, CompareOptions.IgnoreCase);

    /// <summary>The switches of an <c>INDEX</c> field, each with its argument (null for one without).</summary>
    public static Dictionary<char, string?> IndexSwitches(string indexCode)
    {
        return Parse(indexCode, IndexSwitchesWithArgument).Switches;
    }

    /// <summary>The identifier and switches of a <c>SEQ</c> field: <c>\c</c> (repeat), <c>\r n</c> (reset to n), <c>\s n</c> (reset at
    /// heading level n).</summary>
    public static (string? Identifier, Dictionary<char, string?> Switches) Sequence(string seqCode)
    {
        (List<string> args, Dictionary<char, string?> switches) = Parse(seqCode, ['r', 's']);
        return (args.Count > 0 ? args[0] : null, switches);
    }

    /// <summary>The bookmark of an <c>XE</c> field's <c>\r</c> switch, or null.</summary>
    public static string? RangeBookmark(string xeCode)
    {
        return Parse(xeCode, XeSwitchesWithArgument).Switches.GetValueOrDefault('r');
    }

    /// <summary>The paragraphs of the index that <paramref name="indexCode"/> asks for, from the <c>XE</c> fields found.</summary>
    /// <param name="indexCode">The INDEX field's code.</param>
    /// <param name="occurrences">Every XE field whose page was found.</param>
    /// <param name="unsupported">The switches of the INDEX field that were ignored.</param>
    public static List<IndexLine> Build(string indexCode, IReadOnlyList<IndexOccurrence> occurrences, out List<string> unsupported)
    {
        (_, Dictionary<char, string?> switches) = Parse(indexCode, IndexSwitchesWithArgument);
        unsupported = [.. switches.Keys.Where(k => !IndexSwitchesBuilt.Contains(k, StringComparison.Ordinal) && !IndexSwitchesIgnored.Contains(k)).Select(k => "\\" + k)];
        string entrySeparator = switches.GetValueOrDefault('e') ?? ", ";
        string crossSeparator = switches.GetValueOrDefault('k') ?? entrySeparator;
        bool runIn = switches.ContainsKey('r');
        (char First, char Last)? letters = LetterRange(switches.GetValueOrDefault('p'));
        string pageSeparator = switches.GetValueOrDefault('l') ?? ", ";
        string rangeSeparator = switches.GetValueOrDefault('g') ?? "–";
        string? headingTemplate = switches.TryGetValue('h', out string? h) ? h ?? string.Empty : null;
        string? type = switches.GetValueOrDefault('f');

        //The tree of entries: each node's page items, in the order of the levels of its text.
        Node root = new(string.Empty);
        foreach (IndexOccurrence occurrence in occurrences)
        {
            (List<string> args, Dictionary<char, string?> xe) = Parse(occurrence.Code, XeSwitchesWithArgument);
            string? entryType = xe.GetValueOrDefault('f');
            bool wanted = type == null
                ? entryType == null || string.Equals(entryType, "I", StringComparison.OrdinalIgnoreCase)
                : string.Equals(entryType, type, StringComparison.OrdinalIgnoreCase);
            if (!wanted || args.Count == 0 || args[0].Trim().Length == 0)
            {
                continue;
            }

            Node node = root;
            foreach (string level in Levels(args[0]))
            {
                node = node.Child(level);
            }
            if (xe.TryGetValue('t', out string? crossReference))
            {
                node.CrossReferences.Add(crossReference ?? string.Empty);
                continue;
            }
            string number = occurrence.EndNumber == null || occurrence.EndNumber == occurrence.Number
                ? occurrence.Number
                : occurrence.Number + rangeSeparator + occurrence.EndNumber;
            node.Pages.Add((occurrence.Page, number, xe.ContainsKey('b'), xe.ContainsKey('i')));
        }

        List<IndexLine> lines = [];
        string? group = null;
        foreach (Node entry in root.Sorted())
        {
            if (letters is (char from, char to) && GroupOf(entry.Text) is { Length: > 0 } group0
                && (char.ToUpperInvariant(group0[0]) < from || char.ToUpperInvariant(group0[0]) > to))
            {
                continue;
            }
            if (headingTemplate != null)
            {
                string letter = GroupOf(entry.Text);
                if (letter != group)
                {
                    group = letter;
                    int at = headingTemplate.IndexOf('A', StringComparison.Ordinal);
                    string heading = at < 0 ? headingTemplate : headingTemplate[..at] + letter + headingTemplate[(at + 1)..];
                    lines.Add(new IndexLine(0, [new IndexRun(heading)]));
                }
            }
            if (runIn)
            {
                lines.Add(new IndexLine(1, RunIn(entry, entrySeparator, pageSeparator, crossSeparator)));
            }
            else
            {
                AddLines(entry, 1, lines, entrySeparator, pageSeparator, crossSeparator);
            }
        }
        if (lines.Count == 0)
        {
            lines.Add(new IndexLine(1, [new IndexRun("No index entries found.")]));
        }
        return lines;
    }

    private static void AddLines(Node node, int level, List<IndexLine> lines, string entrySeparator, string pageSeparator, string crossSeparator)
    {
        lines.Add(new IndexLine(level, EntryRuns(node, entrySeparator, pageSeparator, crossSeparator)));
        foreach (Node child in node.Sorted())
        {
            AddLines(child, level + 1, lines, entrySeparator, pageSeparator, crossSeparator);
        }
    }

    //An entry's text, then its page numbers (one per number, bold or italic if any XE field there asks for it), then its
    //cross-references.
    private static List<IndexRun> EntryRuns(Node node, string entrySeparator, string pageSeparator, string crossSeparator)
    {
        List<IndexRun> runs = [new IndexRun(node.Text)];
        List<IndexRun> pages = [.. node.Pages
            .GroupBy(p => p.Number)
            .OrderBy(g => g.Min(p => p.Page))
            .Select(g => new IndexRun(g.Key, g.Any(p => p.Bold), g.Any(p => p.Italic)))];
        for (int i = 0; i < pages.Count; i++)
        {
            runs.Add(new IndexRun(i == 0 ? entrySeparator : pageSeparator));
            runs.Add(pages[i]);
        }
        bool first = true;
        foreach (string reference in node.CrossReferences.Distinct(StringComparer.Ordinal))
        {
            runs.Add(new IndexRun(first ? crossSeparator : pageSeparator));
            runs.Add(new IndexRun(reference));
            first = false;
        }
        return runs;
    }

    //Run-in (\r): the subentries follow the main entry on its line, "Fruit: Apple, 1; Banana, 2", a level further down in brackets.
    private static List<IndexRun> RunIn(Node node, string entrySeparator, string pageSeparator, string crossSeparator)
    {
        List<IndexRun> runs = EntryRuns(node, entrySeparator, pageSeparator, crossSeparator);
        List<Node> children = [.. node.Sorted()];
        for (int i = 0; i < children.Count; i++)
        {
            runs.Add(new IndexRun(i == 0 ? ": " : "; "));
            runs.AddRange(EntryRuns(children[i], entrySeparator, pageSeparator, crossSeparator));
            List<Node> grandchildren = [.. children[i].Sorted()];
            if (grandchildren.Count > 0)
            {
                runs.Add(new IndexRun(" ("));
                for (int j = 0; j < grandchildren.Count; j++)
                {
                    if (j > 0)
                    {
                        runs.Add(new IndexRun("; "));
                    }
                    runs.AddRange(RunIn(grandchildren[j], entrySeparator, pageSeparator, crossSeparator));
                }
                runs.Add(new IndexRun(")"));
            }
        }
        return runs;
    }

    //\p "a--m" (or "a-m"): the first and last letters, upper case; null without the switch or with an argument that is not two letters.
    private static (char First, char Last)? LetterRange(string? argument)
    {
        if (argument == null)
        {
            return null;
        }
        string[] ends = argument.Split(["--", "-"], StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);
        return ends.Length == 2 && ends[0].Length == 1 && ends[1].Length == 1
            ? (char.ToUpperInvariant(ends[0][0]), char.ToUpperInvariant(ends[1][0]))
            : null;
    }

    private static string GroupOf(string text)
    {
        if (text.Length == 0)
        {
            return string.Empty;
        }
        return char.IsLetter(text[0]) ? char.ToUpperInvariant(text[0]).ToString() : text[..1];
    }

    //"Fruit:Apple" is two levels; "\:" is a colon in the text.
    private static IEnumerable<string> Levels(string text)
    {
        StringBuilder level = new();
        for (int i = 0; i < text.Length; i++)
        {
            if (text[i] == '\\' && i + 1 < text.Length && text[i + 1] == ':')
            {
                level.Append(':');
                i++;
            }
            else if (text[i] == ':')
            {
                yield return level.ToString().Trim();
                level.Clear();
            }
            else
            {
                level.Append(text[i]);
            }
        }
        yield return level.ToString().Trim();
    }

    //A field code's arguments and switches. A quoted argument may hold \" for a quote and \\ for a backslash; other backslashes in it
    //(such as \: in XE text) are kept. A switch takes the next argument when it is one that has an argument.
    private static (List<string> Args, Dictionary<char, string?> Switches) Parse(string code, HashSet<char> withArgument)
    {
        List<(bool Switch, string Value)> tokens = [];
        int i = 0;
        //Skip the field's name.
        while (i < code.Length && char.IsWhiteSpace(code[i]))
        {
            i++;
        }
        while (i < code.Length && !char.IsWhiteSpace(code[i]))
        {
            i++;
        }
        while (i < code.Length)
        {
            char c = code[i];
            if (char.IsWhiteSpace(c))
            {
                i++;
            }
            else if (c == '\\' && i + 1 < code.Length && char.IsLetter(code[i + 1]))
            {
                tokens.Add((true, char.ToLowerInvariant(code[i + 1]).ToString()));
                i += 2;
            }
            else if (c == '"')
            {
                StringBuilder value = new();
                for (i++; i < code.Length && code[i] != '"'; i++)
                {
                    if (code[i] == '\\' && i + 1 < code.Length && (code[i + 1] == '"' || code[i + 1] == '\\'))
                    {
                        i++;
                    }
                    value.Append(code[i]);
                }
                i++;
                tokens.Add((false, value.ToString()));
            }
            else
            {
                int start = i;
                while (i < code.Length && !char.IsWhiteSpace(code[i]))
                {
                    i++;
                }
                tokens.Add((false, code[start..i]));
            }
        }

        List<string> args = [];
        Dictionary<char, string?> switches = [];
        for (int t = 0; t < tokens.Count; t++)
        {
            if (!tokens[t].Switch)
            {
                args.Add(tokens[t].Value);
                continue;
            }
            char name = tokens[t].Value[0];
            string? argument = null;
            if (withArgument.Contains(name) && t + 1 < tokens.Count && !tokens[t + 1].Switch)
            {
                argument = tokens[++t].Value;
            }
            switches[name] = argument;
        }
        return (args, switches);
    }

    /// <summary>
    /// Replaces the result of an INDEX field with <paramref name="lines"/>, one paragraph each. The first goes in the field's own paragraph,
    /// after the field's separator; the field's end goes in a paragraph of its own after the last, as Word writes it. Returns false when
    /// the result already reads the same, or when the field's shape is not one this can rewrite (<paramref name="problem"/> says why).
    /// </summary>
    public static bool Write(Run begin, Run end, IReadOnlyList<IndexLine> lines, MainDocumentPart main, out string? problem)
    {
        problem = null;
        Run? separate = SeparatorOf(begin, end);
        Paragraph? first = begin.Parent as Paragraph;
        Paragraph? last = end.Parent as Paragraph;
        if (separate == null || first == null || last == null || separate.Parent != first
            || (first != last && first.Parent != last.Parent))
        {
            problem = "the INDEX field's result is not in paragraphs this can rewrite (a field inside a table, hyperlink or text box?)";
            return false;
        }

        string wanted = string.Join("\n", lines.Select(l => l.Text));
        if (first != last && ResultText(first, separate, last, end) == wanted)
        {
            return false;
        }

        EnsureStyles(main, lines.Max(l => l.Level));

        //Clear the old result: after the separator in the first paragraph, every paragraph in between, and before the end in the last.
        foreach (OpenXmlElement element in separate.ElementsAfter().TakeWhile(e => e != end).ToList())
        {
            element.Remove();
        }
        if (first != last)
        {
            foreach (OpenXmlElement element in first.ElementsAfter().TakeWhile(e => e != last).ToList())
            {
                element.Remove();
            }
            foreach (OpenXmlElement element in end.ElementsBefore().Where(e => e is not ParagraphProperties).ToList())
            {
                element.Remove();
            }
        }
        else
        {
            //The field's end, and whatever follows it, move to a paragraph of their own; so does a section break the paragraph ends.
            last = new Paragraph();
            if (first.ParagraphProperties != null)
            {
                ParagraphProperties properties = (ParagraphProperties)first.ParagraphProperties.CloneNode(true);
                properties.RemoveAllChildren<ParagraphStyleId>();
                last.Append(properties);
                first.ParagraphProperties.RemoveAllChildren<SectionProperties>();
            }
            foreach (OpenXmlElement element in end.ElementsAfter().ToList())
            {
                element.Remove();
                last.Append(element);
            }
            end.Remove();
            if (last.ParagraphProperties != null)
            {
                last.ParagraphProperties.InsertAfterSelf(end);
            }
            else
            {
                last.PrependChild(end);
            }
            first.InsertAfterSelf(last);
        }

        //The first line in the field's own paragraph (styled as an entry when the field is all it holds), the rest before the last.
        OpenXmlElement after = separate;
        foreach (Run run in RunsOf(lines[0]))
        {
            after = after.InsertAfterSelf(run);
        }
        if (!first.Elements<Run>().TakeWhile(r => r != begin).Any(r => r.Elements<Text>().Any()))
        {
            SetStyle(first, StyleIdOf(lines[0].Level));
        }
        foreach (IndexLine line in lines.Skip(1))
        {
            Paragraph paragraph = new(new ParagraphProperties(new ParagraphStyleId { Val = StyleIdOf(line.Level) }));
            paragraph.Append(RunsOf(line));
            last.InsertBeforeSelf(paragraph);
        }
        return true;
    }

    private static Run[] RunsOf(IndexLine line)
    {
        return [.. line.Runs.Select(run =>
        {
            Run r = new();
            if (run.Bold || run.Italic)
            {
                RunProperties properties = new();
                if (run.Bold)
                {
                    properties.Append(new Bold());
                }
                if (run.Italic)
                {
                    properties.Append(new Italic());
                }
                r.Append(properties);
            }
            //A tab (such as an \e "\t" separator, for page numbers at a tab stop) is a w:tab element, not a character in the text.
            string[] parts = run.Text.Split('\t');
            for (int i = 0; i < parts.Length; i++)
            {
                if (i > 0)
                {
                    r.Append(new TabChar());
                }
                if (parts[i].Length > 0)
                {
                    r.Append(new Text(parts[i]) { Space = SpaceProcessingModeValues.Preserve });
                }
            }
            return r;
        })];
    }

    private static void SetStyle(Paragraph paragraph, string styleId)
    {
        ParagraphProperties properties = paragraph.ParagraphProperties ?? paragraph.PrependChild(new ParagraphProperties());
        properties.RemoveAllChildren<ParagraphStyleId>();
        properties.PrependChild(new ParagraphStyleId { Val = styleId });
    }

    private static string StyleIdOf(int level)
    {
        return level == 0 ? "IndexHeading" : "Index" + level.ToString(CultureInfo.InvariantCulture);
    }

    //The separator of the field whose begin is given, at the same nesting, before its end; null if there is none.
    private static Run? SeparatorOf(Run begin, Run end)
    {
        OpenXmlElement root = begin.Ancestors().Last();
        List<FieldChar> chars = [.. root.Descendants<FieldChar>()];
        FieldChar? start = begin.GetFirstChild<FieldChar>();
        FieldChar? finish = end.GetFirstChild<FieldChar>();
        int from = start == null ? -1 : chars.IndexOf(start);
        if (from < 0 || finish == null)
        {
            return null;
        }
        int depth = 0;
        for (int i = from; i < chars.Count && chars[i] != finish; i++)
        {
            FieldCharValues type = chars[i].FieldCharType!.Value;
            if (type == FieldCharValues.Begin)
            {
                depth++;
            }
            else if (type == FieldCharValues.End)
            {
                depth--;
            }
            else if (type == FieldCharValues.Separate && depth == 1)
            {
                return chars[i].Parent as Run;
            }
        }
        return null;
    }

    //The current result as text, a line per paragraph, to tell whether rewriting it would change anything.
    private static string ResultText(Paragraph first, Run separate, Paragraph last, Run end)
    {
        List<string> lines = [TextOf(separate.ElementsAfter())];
        foreach (Paragraph paragraph in first.ElementsAfter().TakeWhile(e => e != last).OfType<Paragraph>())
        {
            lines.Add(TextOf([paragraph]));
        }
        string tail = TextOf(end.ElementsBefore());
        return string.Join("\n", lines) + (tail.Length > 0 ? "\n" + tail : string.Empty);
    }

    //The text of elements as IndexLine.Text gives it: w:t text, and a tab for each w:tab.
    private static string TextOf(IEnumerable<OpenXmlElement> elements)
    {
        return string.Concat(elements.SelectMany(e => e.Descendants()).Select(e => e is Text t ? t.Text : e is TabChar ? "\t" : string.Empty));
    }

    //Word's built-in index styles, added when the document does not have them: "index 1" to "index n" indented by level, and
    //"index heading".
    private static void EnsureStyles(MainDocumentPart main, int levels)
    {
        StyleDefinitionsPart part = main.StyleDefinitionsPart ?? main.AddNewPart<StyleDefinitionsPart>();
        part.Styles ??= new Styles();
        Styles styles = part.Styles;
        HashSet<string> existing = [.. styles.Elements<Style>().Select(s => s.StyleId?.Value ?? string.Empty)];

        Style Define(string id, string name, string next, OpenXmlElement formatting)
        {
            return new Style(
                new StyleName { Val = name },
                new BasedOn { Val = "Normal" },
                new NextParagraphStyle { Val = next },
                new UIPriority { Val = 99 },
                new UnhideWhenUsed(),
                formatting)
            { Type = StyleValues.Paragraph, StyleId = id };
        }

        if (!existing.Contains("IndexHeading"))
        {
            //Set tight, as Word sets an index: no space after entries, a little before each letter heading.
            styles.Append(Define("IndexHeading", "index heading", "Index1",
                new StyleParagraphProperties(new SpacingBetweenLines { Before = "120", After = "0" })));
            styles.Elements<Style>().Last().Append(new StyleRunProperties(new Bold()));
        }
        for (int level = 1; level <= Math.Max(levels, 1); level++)
        {
            string id = StyleIdOf(level);
            if (!existing.Contains(id))
            {
                string indent = (220 * level).ToString(CultureInfo.InvariantCulture);
                styles.Append(Define(id, "index " + level.ToString(CultureInfo.InvariantCulture), "Normal",
                    new StyleParagraphProperties(new SpacingBetweenLines { After = "0" }, new Indentation { Left = indent, Hanging = "220" })));
            }
        }
    }

    private sealed class Node(string text)
    {
        private readonly Dictionary<string, Node> _children = new(StringComparer.Ordinal);

        public string Text { get; } = text;

        public List<(int Page, string Number, bool Bold, bool Italic)> Pages { get; } = [];

        public List<string> CrossReferences { get; } = [];

        public Node Child(string text)
        {
            if (!_children.TryGetValue(text, out Node? child))
            {
                child = new Node(text);
                _children[text] = child;
            }
            return child;
        }

        public IEnumerable<Node> Sorted()
        {
            return _children.Values.OrderBy(c => c.Text, EntryOrder).ThenBy(c => c.Text, StringComparer.Ordinal);
        }
    }
}
